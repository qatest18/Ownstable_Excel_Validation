"""Part B — compare Extract page UI rows with provider sheet in master Excel."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

from config import CURRENCY_TOLERANCE
from utils.excel_validator import resolve_provider_sheet
from utils.value_comparison import compare_values, normalize_text, parse_decimal


@dataclass
class RowMismatch:
    provider: str
    invoice_id: str
    field: str
    ui_value: str
    excel_value: str
    reason: str = "values differ after normalization"
    export_format: str = "Excel"

    def message(self) -> str:
        return (
            f"{self.provider} | Invoice {self.invoice_id} | {self.field} does not "
            f"match in {self.export_format} ({self.reason}) — "
            f"UI: {self.ui_value} | {self.export_format}: {self.excel_value}"
        )


@dataclass
class ProviderUIResult:
    provider: str
    passed: bool = True
    ui_row_count: int = 0
    excel_row_count: int = 0
    mismatches: list[RowMismatch] = field(default_factory=list)
    missing_in_excel: list[str] = field(default_factory=list)
    missing_in_ui: list[str] = field(default_factory=list)
    checks: list[str] = field(default_factory=list)
    provider_excel_file: str = ""  # Part C: per-SP downloaded Excel filename

    def add_mismatch(
        self,
        invoice_id: str,
        field_name: str,
        ui_val: str,
        excel_val: str,
        *,
        reason: str = "values differ after normalization",
        export_format: str = "Excel",
    ) -> None:
        self.mismatches.append(
            RowMismatch(
                self.provider,
                invoice_id,
                field_name,
                ui_val,
                excel_val,
                reason,
                export_format,
            )
        )
        self.passed = False


def _to_float(value: Any) -> float | None:
    try:
        number = parse_decimal(value)
    except ValueError:
        return None
    return float(number) if number is not None else None


def _format_date(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    d = _parse_to_date(str(value).strip())
    return d.isoformat() if d else str(value).strip()


def _parse_to_date(value: Any) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    if len(text) == 10 and text[4] == "-":
        try:
            return date.fromisoformat(text)
        except ValueError:
            pass
    for fmt in ("%d %b %Y", "%d-%b-%Y", "%d/%m/%Y", "%d %B %Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _dates_equal(ui_text: str, excel_text: str) -> bool:
    """Compare dates allowing 1-day tolerance for timezone/display differences."""
    return compare_values(
        ui_text, excel_text, kind="date", date_tolerance_days=1
    ).equal


def _format_money(value: Any) -> str:
    try:
        amount = parse_decimal(value)
    except ValueError:
        return normalize_text(value)
    if amount is None:
        return normalize_text(value)
    return f"${amount:,.2f}"


def _normalize_text(text: str) -> str:
    """Collapse whitespace for fair UI vs Excel text comparison."""
    return normalize_text(text)


def _text_equal(a: str, b: str) -> bool:
    return compare_values(a, b).equal


def _money_equal(a: str, b: str, tol: float = CURRENCY_TOLERANCE) -> bool:
    return compare_values(
        a,
        b,
        kind="amount",
        allow_zero_missing=True,
        tolerance=Decimal(str(tol)),
    ).equal


def _find_invoice_header(ws) -> int | None:
    for row in range(1, min(ws.max_row, 40) + 1):
        joined = " ".join(
            str(ws.cell(row, c).value).lower() if ws.cell(row, c).value else ""
            for c in range(1, ws.max_column + 1)
        )
        if "invoice id" in joined and "gross" in joined:
            return row
    return None


def _col_map(ws, header_row: int) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for idx, cell in enumerate(ws[header_row], start=1):
        if cell.value:
            mapping[str(cell.value).strip().lower()] = idx
    return mapping


def read_provider_rows_from_excel(excel_path: Path, provider_name: str) -> dict[str, dict[str, str]]:
    """Read invoice rows from provider tab in master Excel, keyed by invoice id."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    sheet_name = resolve_provider_sheet(wb, provider_name)
    if not sheet_name:
        return {}

    ws = wb[sheet_name]
    header_row = _find_invoice_header(ws)
    if header_row is None:
        return {}

    cols = _col_map(ws, header_row)
    id_col = cols.get("invoice id", 1)
    rows: dict[str, dict[str, str]] = {}

    for row in range(header_row + 1, ws.max_row + 1):
        inv_id = ws.cell(row, id_col).value
        if inv_id is None or str(inv_id).strip().lower() in ("grand total", "total"):
            break
        if not str(inv_id).strip().replace(",", "").isdigit():
            continue

        key = str(int(float(inv_id)))
        def cell_text(column: int) -> str:
            value = ws.cell(row, column).value
            return "" if value is None else str(value).strip()

        rows[key] = {
            "invoice_id": key,
            "horse": cell_text(cols.get("horse", 2)),
            "client": cell_text(cols.get("client", 3)),
            "date_of_service": _format_date(ws.cell(row, cols.get("date of service", 4)).value),
            "due_date": _format_date(ws.cell(row, cols.get("due date", 5)).value),
            "description": cell_text(cols.get("description", 6)),
            "gross_amount": _format_money(ws.cell(row, cols.get("gross amount", 7)).value),
            "payable": _format_money(ws.cell(row, cols.get("payable", 9)).value),
            "paid": cell_text(cols.get("paid", 10)).upper(),
        }
    return rows


# Fields present in UI — ownstable gross skipped (not shown in UI)
COMPARE_FIELDS = [
    ("horse", "Horse"),
    ("client", "Client"),
    ("date_of_service", "Date of Service"),
    ("due_date", "Due Date"),
    ("description", "Description"),
    ("gross_amount", "Gross Amount"),
    ("payable", "Payable"),
    ("paid", "Paid"),
]


def compare_provider_ui_to_excel(
    provider_name: str,
    ui_rows: list[dict[str, str]],
    excel_path: Path,
) -> ProviderUIResult:
    """Compare UI invoice rows with provider sheet (order-independent, match by invoice id)."""
    result = ProviderUIResult(provider=provider_name)
    excel_rows = read_provider_rows_from_excel(excel_path, provider_name)

    result.ui_row_count = len(ui_rows)
    result.excel_row_count = len(excel_rows)

    if not excel_rows:
        result.passed = False
        result.missing_in_excel.append("Provider sheet not found or has no invoice rows")
        return result

    ui_by_id = {r["invoice_id"]: r for r in ui_rows if r.get("invoice_id")}

    for inv_id, ui_row in ui_by_id.items():
        excel_row = excel_rows.get(inv_id)
        if not excel_row:
            result.missing_in_excel.append(inv_id)
            result.passed = False
            continue

        for field_key, field_label in COMPARE_FIELDS:
            ui_val = ui_row.get(field_key, "")
            excel_val = excel_row.get(field_key, "")

            if field_key in ("date_of_service", "due_date"):
                comparison = compare_values(
                    ui_val, excel_val, kind="date", date_tolerance_days=1
                )
            elif field_key in ("gross_amount", "payable"):
                comparison = compare_values(
                    ui_val,
                    excel_val,
                    kind="amount",
                    allow_zero_missing=True,
                    tolerance=Decimal(str(CURRENCY_TOLERANCE)),
                )
            else:
                comparison = compare_values(ui_val, excel_val)
            if not comparison.equal:
                result.add_mismatch(
                    inv_id,
                    field_label,
                    "<blank>" if ui_val is None else str(ui_val),
                    "<blank>" if excel_val is None else str(excel_val),
                    reason=comparison.reason,
                )

    for inv_id in excel_rows:
        if inv_id not in ui_by_id:
            result.missing_in_ui.append(inv_id)
            result.passed = False

    if result.passed:
        result.checks.append(
            f"All {len(ui_rows)} invoice row(s) match Excel "
            f"(horse, client, dates, description, gross, payable, paid)"
        )

    return result


# Alias for Part C (UI vs per-SP downloaded Excel — same row comparison logic)
compare_provider_ui_to_provider_excel = compare_provider_ui_to_excel


def collect_part_b_mismatches(results: list[ProviderUIResult]) -> list[RowMismatch]:
    out: list[RowMismatch] = []
    for r in results:
        out.extend(r.mismatches)
    return out


def format_part_b_report(results: list[ProviderUIResult], excel_file: str = "") -> str:
    lines: list[str] = []
    passed = sum(1 for r in results if r.passed)
    all_mismatches = collect_part_b_mismatches(results)

    lines.append("=" * 72)
    lines.append("PART B — UI vs EXCEL (Service Provider Statement - Extract)")
    lines.append("=" * 72)
    if excel_file:
        lines.append(f"Excel file: {excel_file}")
    lines.append(f"Result: {passed}/{len(results)} service providers passed")
    lines.append("")

    if all_mismatches or any(r.missing_in_excel or r.missing_in_ui for r in results):
        lines.append("MISMATCHES:")
        lines.append("-" * 72)
        n = 1
        for r in results:
            for m in r.mismatches:
                lines.append(f"  {n}. {m.message()}")
                n += 1
            for inv in r.missing_in_excel:
                lines.append(
                    f"  {n}. {r.provider} | Invoice {inv} — found in UI but NOT in Excel sheet"
                )
                n += 1
            for inv in r.missing_in_ui:
                lines.append(
                    f"  {n}. {r.provider} | Invoice {inv} — found in Excel but NOT in UI"
                )
                n += 1
        lines.append("-" * 72)
        lines.append("")
    else:
        lines.append("No mismatches — all UI data matches Excel for every service provider.")
        lines.append("")

    lines.append("DETAIL BY SERVICE PROVIDER:")
    lines.append("-" * 72)
    for r in results:
        status = "PASSED" if r.passed else "FAILED"
        lines.append(f"\n[{status}] {r.provider}  (UI rows: {r.ui_row_count}, Excel rows: {r.excel_row_count})")
        for m in r.mismatches:
            lines.append(f"  ✗ {m.message()}")
        for inv in r.missing_in_excel:
            lines.append(f"  ✗ Invoice {inv} in UI but missing from Excel")
        for inv in r.missing_in_ui:
            lines.append(f"  ✗ Invoice {inv} in Excel but missing from UI")
        for c in r.checks:
            lines.append(f"  ✓ {c}")

    lines.append("\n" + "=" * 72)
    return "\n".join(lines)
