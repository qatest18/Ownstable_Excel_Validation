"""Compare Business Report UI table rows against exported Excel."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

from config import CURRENCY_TOLERANCE
from utils.value_comparison import (
    ValueComparison,
    compare_values,
    is_missing,
    normalize_text,
    parse_decimal,
)

_OWNER_TITLE_RE = re.compile(
    r"^(?:mr|mrs|ms|miss|dr|prof)\.?\s+",
    re.IGNORECASE,
)
_OWNER_CT_RE = re.compile(r"\s+ct:\s*.+$", re.IGNORECASE)


@dataclass
class FieldMismatch:
    scenario: str
    row_key: str
    field: str
    ui_value: str
    excel_value: str
    reason: str = "values differ after normalization"
    export_format: str = "Excel"

    def message(self) -> str:
        return (
            f"{self.scenario} [{self.export_format}] | {self.row_key} | "
            f"{self.field} does not match ({self.reason}) — "
            f"UI: {self.ui_value} | {self.export_format}: {self.excel_value}"
        )


@dataclass
class ScenarioResult:
    scenario: str
    passed: bool = True
    ui_row_count: int = 0
    excel_row_count: int = 0
    excel_file: str = ""
    mismatches: list[FieldMismatch] = field(default_factory=list)
    missing_in_excel: list[str] = field(default_factory=list)
    missing_in_ui: list[str] = field(default_factory=list)
    checks: list[str] = field(default_factory=list)

    def add_mismatch(
        self,
        row_key: str,
        field: str,
        ui_val: str,
        excel_val: str,
        *,
        reason: str = "values differ after normalization",
        export_format: str = "Excel",
    ) -> None:
        self.mismatches.append(
            FieldMismatch(
                self.scenario,
                row_key,
                field,
                ui_val,
                excel_val,
                reason,
                export_format,
            )
        )
        self.passed = False


def _to_float(value: Any) -> float | None:
    try:
        amount = parse_decimal(value)
    except ValueError:
        return None
    return float(amount) if amount is not None else None


def _normalize_text(text: Any) -> str:
    return normalize_text(text)


def _normalize_owner_name(text: Any) -> str:
    """UI often shows 'Mr X' / 'Syndicate CT: Contact'; Excel may omit those."""
    value = _normalize_text(text)
    value = _OWNER_TITLE_RE.sub("", value)
    value = _OWNER_CT_RE.sub("", value)
    return _normalize_text(value)


def _format_money(value: Any) -> str:
    f = _to_float(value)
    if f is None:
        return _normalize_text(value)
    return f"${f:,.2f}"


def _format_cell(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float):
        # Prefer money-like formatting when fractional
        if abs(value - round(value)) > 1e-9:
            return _format_money(value)
        return str(int(round(value)))
    if isinstance(value, int):
        return str(value)
    return _normalize_text(value)


def _display_value(value: Any) -> str:
    return "<blank>" if value is None else str(value)


def _money_equal(a: str, b: str, tol: float = CURRENCY_TOLERANCE) -> bool:
    return compare_values(
        a,
        b,
        kind="amount",
        allow_zero_missing=True,
        tolerance=Decimal(str(tol)),
    ).equal


def _compare_values(field: str, ui_val: Any, excel_val: Any) -> ValueComparison:
    fl = field.lower()

    # Count-like fields (# Invoices, occurrences)
    if fl.startswith("#") or "count" in fl or "occurrences" in fl or fl.strip() in (
        "invoices",
        "# invoices",
    ):
        return compare_values(
            ui_val, excel_val, kind="number", allow_zero_missing=True
        )

    if _is_amount_field(fl):
        return compare_values(
            ui_val, excel_val, kind="amount", allow_zero_missing=True,
            tolerance=Decimal(str(CURRENCY_TOLERANCE)),
        )

    if fl in ("owner", "owner name"):
        return compare_values(
            _normalize_owner_name(ui_val), _normalize_owner_name(excel_val)
        )

    if "date" in fl:
        return compare_values(ui_val, excel_val, kind="date")

    return compare_values(ui_val, excel_val)


def _values_equal(field: str, ui_val: Any, excel_val: Any) -> bool:
    return _compare_values(field, ui_val, excel_val).equal


def _is_amount_field(field: str) -> bool:
    normalized = field.lower()
    money_hints = (
        "gst",
        "cost",
        "gross",
        "amount",
        "excl",
        "incl",
        "margin",
        "total",
        "incidentals",
        "discount",
    )
    fee_amount = "fee" in normalized and not any(
        word in normalized for word in ("name", "code", "group")
    )
    return any(hint in normalized for hint in money_hints) or fee_amount


def _find_header_row(ws) -> int | None:
    """Find first row that looks like a table header (2+ non-empty string cells)."""
    for row in range(1, min(ws.max_row, 30) + 1):
        values = [ws.cell(row, c).value for c in range(1, ws.max_column + 1)]
        texts = [str(v).strip() for v in values if v is not None and str(v).strip()]
        if len(texts) < 2:
            continue
        joined = " ".join(t.lower() for t in texts)
        # Prefer rows with known report headers
        if any(
            k in joined
            for k in (
                "horse",
                "owner",
                "service provider",
                "location",
                "procedure",
                "fee",
                "invoices",
                "gst",
                "gross",
            )
        ):
            return row
    return 1 if ws.max_row else None


def read_excel_rows(excel_path: Path) -> tuple[list[str], list[dict[str, str]]]:
    """Read first sheet rows as list of dicts keyed by lowercase header."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    header_row = _find_header_row(ws)
    if header_row is None:
        return [], []

    headers_raw = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    headers: list[str] = []
    col_indexes: list[int] = []
    for idx, h in enumerate(headers_raw, start=1):
        if h is None or not str(h).strip():
            continue
        headers.append(str(h).strip())
        col_indexes.append(idx)

    header_labels = {h.lower() for h in headers}
    rows: list[dict[str, str]] = []
    for row in range(header_row + 1, ws.max_row + 1):
        cells = [ws.cell(row, c).value for c in col_indexes]
        if all(v is None or str(v).strip() == "" for v in cells):
            continue
        first = str(cells[0]).strip().lower() if cells[0] is not None else ""
        if first in ("total", "grand total", "totals"):
            break
        # Skip repeated header bands inside hierarchical exports
        cell_labels = {
            str(v).strip().lower()
            for v in cells
            if v is not None and str(v).strip()
        }
        if cell_labels and cell_labels.issubset(header_labels):
            continue
        if first in header_labels:
            continue
        row_map = {
            headers[i].lower(): _format_cell(cells[i]) for i in range(len(headers))
        }
        rows.append(row_map)

    return headers, rows


def _pick_key_field(headers: list[str], preferred: str | None) -> str:
    if preferred:
        pref = preferred.lower()
        for h in headers:
            if h.lower() == pref:
                return h.lower()
        for h in headers:
            if pref in h.lower():
                return h.lower()

    # Heuristic fallbacks
    for candidate in (
        "horse",
        "owner",
        "service provider",
        "location",
        "procedure/fee code",
        "procedure group",
        "fee code",
    ):
        for h in headers:
            if h.lower() == candidate or candidate in h.lower():
                return h.lower()
    return headers[0].lower() if headers else "key"


def _aggregate_excel_by_keys(
    rows: list[dict[str, str]],
    *,
    group_keys: list[str],
    sum_fields: list[str],
) -> list[dict[str, str]]:
    """Roll up Excel detail rows (e.g. per location) to match aggregated UI rows."""
    buckets: dict[tuple[str, ...], dict[str, Any]] = {}
    for row in rows:
        key = tuple(_normalize_text(row.get(k, "")) for k in group_keys)
        if not any(key):
            continue
        bucket = buckets.setdefault(key, {"_counts": 0})
        bucket["_counts"] += 1
        for gk, gv in zip(group_keys, key):
            bucket[gk] = gv
        # Keep first non-empty text fields
        for field, value in row.items():
            if field in group_keys or field in sum_fields:
                continue
            if field not in bucket or not bucket[field]:
                bucket[field] = value
        for field in sum_fields:
            raw = row.get(field, "")
            invalid_fields = bucket.setdefault("_invalid_sum_fields", set())
            if field in invalid_fields:
                continue
            try:
                num = parse_decimal(raw)
            except ValueError:
                bucket[field] = normalize_text(raw)
                invalid_fields.add(field)
                continue
            if num is None:
                continue
            bucket[field] = float(bucket.get(field, 0.0)) + float(num)

    out: list[dict[str, str]] = []
    for bucket in buckets.values():
        row_out: dict[str, str] = {}
        for field, value in bucket.items():
            if field in ("_counts", "_invalid_sum_fields"):
                continue
            if field in sum_fields and isinstance(value, (int, float)):
                # Preserve count fields as ints when whole numbers
                if "occurrence" in field or field.startswith("#"):
                    row_out[field] = str(int(round(value)))
                else:
                    row_out[field] = _format_money(value)
            else:
                row_out[field] = str(value)
        out.append(row_out)
    return out


def _invoice_fee_amount_total(
    ui_row: dict[str, str],
    excel_rows: list[dict[str, str]],
    field: str,
) -> str | None:
    """Sum fee-export amount details belonging to one fee code/provider/name."""
    fee_code = _normalize_text(ui_row.get("procedure/fee code", "")).casefold()
    if not fee_code:
        return None

    def value_for(row: dict[str, str], fields: tuple[str, ...]) -> str:
        for key in fields:
            value = _normalize_text(row.get(key, ""))
            if value:
                return value
        return ""

    identities = (
        (("service provider", "provider"), ("service provider", "provider")),
        (("procedure/fee name", "fee name"), ("procedure/fee name", "fee name")),
    )
    ui_identity_values = [
        value_for(ui_row, ui_fields).casefold() for ui_fields, _ in identities
    ]

    matching_rows: list[dict[str, str]] = []
    for row in excel_rows:
        if _normalize_text(row.get("procedure/fee code", "")).casefold() != fee_code:
            continue

        matches_identity = True
        for index, (_, excel_fields) in enumerate(identities):
            expected = ui_identity_values[index]
            if not expected:
                continue
            actual = value_for(row, excel_fields).casefold()
            has_excel_identity = any(key in row for key in excel_fields)
            if has_excel_identity and actual != expected:
                matches_identity = False
                break
        if matches_identity:
            matching_rows.append(row)

    if not matching_rows:
        return None

    total = Decimal("0")
    for row in matching_rows:
        try:
            amount = parse_decimal(row.get(field, ""))
        except ValueError as exc:
            return f"invalid aggregate ({exc})"
        if amount is not None:
            total += amount
    return f"${total:,.2f}"


def compare_ui_to_excel(
    *,
    scenario: str,
    ui_headers: list[str],
    ui_rows: list[dict[str, str]],
    excel_path: Path,
    key_column: str | None = None,
) -> ScenarioResult:
    """Match UI rows to Excel rows by key column and compare overlapping fields."""
    result = ScenarioResult(scenario=scenario, excel_file=excel_path.name)
    excel_headers, excel_rows = read_excel_rows(excel_path)
    fee_source_rows = excel_rows

    ui_header_keys_pre = [h.lower() for h in ui_headers]
    excel_header_keys_pre = [h.lower() for h in excel_headers]
    # Fee export is often per-Location while UI is rolled up by fee code + provider
    if (
        "location" in excel_header_keys_pre
        and "location" not in ui_header_keys_pre
        and (
            "procedure/fee code" in ui_header_keys_pre
            or "procedure/fee code" in excel_header_keys_pre
        )
    ):
        sum_fields = [
            h
            for h in excel_header_keys_pre
            if any(
                x in h
                for x in (
                    "occurrence",
                    "excl",
                    "incl",
                    "gst",
                    "cost",
                    "gross",
                    "amount",
                )
            )
        ]
        excel_rows = _aggregate_excel_by_keys(
            excel_rows,
            group_keys=["procedure/fee code", "service provider"],
            sum_fields=sum_fields,
        )
        excel_headers = list(
            dict.fromkeys(
                list(excel_headers)
                + [k for r in excel_rows for k in r.keys()]
            )
        )

    result.ui_row_count = len(ui_rows)
    result.excel_row_count = len(excel_rows)

    if not ui_rows and not excel_rows:
        result.checks.append("Both UI and Excel have 0 data rows")
        return result

    ui_header_keys = [h.lower() for h in ui_headers]
    excel_header_keys = [h.lower() for h in excel_headers]
    compare_fields = [h for h in ui_header_keys if h in excel_header_keys]
    if not compare_fields:
        # fuzzy overlap by normalized names
        compare_fields = ui_header_keys[:]

    key_field = _pick_key_field(
        [h for h in ui_headers if h.lower() in compare_fields] or ui_headers,
        key_column,
    )

    def row_key(row: dict[str, str]) -> str:
        primary = _normalize_text(row.get(key_field, ""))
        if not primary:
            for hk, hv in row.items():
                if key_field in hk:
                    primary = _normalize_text(hv)
                    break
        # Fee / location detail rows can repeat codes across providers/locations
        if key_field in ("procedure/fee code", "fee code"):
            location_identity_fields = (
                "state",
                "location name",
                "fee group",
                "fee code",
                "fee name",
            )
            if all(field in row for field in location_identity_fields):
                return " | ".join(
                    _normalize_text(row.get(field, "")).casefold()
                    for field in location_identity_fields
                )
            provider = _normalize_text(
                row.get("service provider", "") or row.get("provider", "")
            )
            location = _normalize_text(
                row.get("location name", "") or row.get("location", "")
            )
            if primary and provider:
                return f"{primary} | {provider}"
            if primary and location:
                return f"{primary} | {location}"
            return primary
        # Owner report: normalize titles / CT: contact suffix
        if key_column == "owner" or (
            key_field == "owner" and "owner" in " ".join(ui_header_keys)
        ):
            email = _normalize_text(row.get("email address", "") or row.get("email", ""))
            if email:
                return email.lower()
            return _normalize_owner_name(primary)
        return primary

    # Location Excel includes state/location summary rows without a fee code —
    # compare detail rows only when keying by fee code.
    if key_field == "fee code":
        ui_rows = [r for r in ui_rows if _normalize_text(r.get("fee code", ""))]
        excel_rows = [
            r
            for r in excel_rows
            if _normalize_text(r.get("fee code", "") or r.get("fee code", ""))
        ]
        result.ui_row_count = len(ui_rows)
        result.excel_row_count = len(excel_rows)

    ui_by_key: dict[str, list[dict[str, str]]] = {}
    for row in ui_rows:
        k = row_key(row)
        if k:
            ui_by_key.setdefault(k, []).append(row)

    excel_by_key: dict[str, list[dict[str, str]]] = {}
    for row in excel_rows:
        k = row_key(row)
        if k:
            excel_by_key.setdefault(k, []).append(row)

    if key_column and key_column.lower() == "procedure/fee code":
        # This report intentionally rolls multiple Excel detail rows into one UI row.
        ui_by_key = {key: rows[-1:] for key, rows in ui_by_key.items()}
        excel_by_key = {key: rows[-1:] for key, rows in excel_by_key.items()}

    def row_mismatches(
        ui_row: dict[str, str], excel_row: dict[str, str]
    ) -> list[tuple[str, str, str, str]]:
        mismatches: list[tuple[str, str, str, str]] = []
        for field in compare_fields:
            ui_val = ui_row.get(field, "")
            excel_val = excel_row.get(field, "")
            if not excel_val and field not in excel_row:
                # try loose match on excel headers
                for ek, ev in excel_row.items():
                    if ek == field or field in ek or ek in field:
                        excel_val = ev
                        break
            if (
                key_column
                and key_column.lower() == "procedure/fee code"
                and _is_amount_field(field)
            ):
                aggregated_amount = _invoice_fee_amount_total(
                    ui_row, fee_source_rows, field
                )
                if aggregated_amount is not None:
                    excel_val = aggregated_amount
            # Hierarchical UI often leaves parent-only columns blank on child rows
            if not _normalize_text(ui_val) and field in (
                "procedure group",
                "procedure/fee name",
            ):
                continue
            comparison = _compare_values(field, ui_val, excel_val)
            if not comparison.equal:
                mismatches.append(
                    (
                        field,
                        _display_value(ui_val),
                        _display_value(excel_val),
                        comparison.reason,
                    )
                )
        return mismatches

    for key, ui_bucket in ui_by_key.items():
        excel_bucket = excel_by_key.get(key, [])
        for ui_row in ui_bucket:
            if not excel_bucket:
                result.missing_in_excel.append(key)
                result.passed = False
                continue
            candidates = [
                (index, row_mismatches(ui_row, excel_row))
                for index, excel_row in enumerate(excel_bucket)
            ]
            best_index, best_mismatches = min(
                candidates, key=lambda candidate: len(candidate[1])
            )
            excel_bucket.pop(best_index)
            for field, ui_val, excel_val, reason in best_mismatches:
                result.add_mismatch(
                    key, field, ui_val, excel_val, reason=reason
                )

    for key, excel_bucket in excel_by_key.items():
        result.missing_in_ui.extend([key] * len(excel_bucket))
        if excel_bucket:
            result.passed = False

    if result.passed:
        result.checks.append(
            f"All {len(ui_by_key)} row(s) match Excel on fields: {', '.join(compare_fields)}"
        )

    return result


def collect_mismatches(results: list[ScenarioResult]) -> list[FieldMismatch]:
    out: list[FieldMismatch] = []
    for r in results:
        out.extend(r.mismatches)
    return out


def format_invoice_report_text(
    results: list[ScenarioResult],
    *,
    part_name: str,
    report_title: str,
) -> str:
    lines: list[str] = []
    passed = sum(1 for r in results if r.passed)
    lines.append("=" * 72)
    lines.append(f"{part_name} — UI vs Excel — {report_title}")
    lines.append("=" * 72)
    lines.append(f"Result: {passed}/{len(results)} filter scenario(s) passed")
    lines.append("")

    mismatches = collect_mismatches(results)
    has_missing = any(r.missing_in_excel or r.missing_in_ui for r in results)
    if mismatches or has_missing:
        lines.append("MISMATCHES:")
        lines.append("-" * 72)
        n = 1
        for r in results:
            for m in r.mismatches:
                lines.append(f"  {n}. {m.message()}")
                n += 1
            for key in r.missing_in_excel:
                lines.append(
                    f"  {n}. {r.scenario} | {key} — in UI but NOT in Excel"
                )
                n += 1
            for key in r.missing_in_ui:
                lines.append(
                    f"  {n}. {r.scenario} | {key} — in Excel but NOT in UI"
                )
                n += 1
        lines.append("-" * 72)
        lines.append("")
    else:
        lines.append("No mismatches — UI matches Excel for every filter scenario.")
        lines.append("")

    lines.append("DETAIL BY FILTER SCENARIO:")
    lines.append("-" * 72)
    for r in results:
        status = "PASSED" if r.passed else "FAILED"
        lines.append(
            f"\n[{status}] {r.scenario}  "
            f"(UI rows: {r.ui_row_count}, Excel rows: {r.excel_row_count})"
        )
        if r.excel_file:
            lines.append(f"  Excel: {r.excel_file}")
        for m in r.mismatches:
            lines.append(f"  ✗ {m.message()}")
        for key in r.missing_in_excel:
            lines.append(f"  ✗ {key} in UI but missing from Excel")
        for key in r.missing_in_ui:
            lines.append(f"  ✗ {key} in Excel but missing from UI")
        for c in r.checks:
            lines.append(f"  ✓ {c}")

    lines.append("\n" + "=" * 72)
    return "\n".join(lines)
