"""Validate Service Provider Statement Extract Excel internal consistency."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from config import CURRENCY_TOLERANCE, ITEMS_TOLERANCE
from utils.value_comparison import compare_values, parse_decimal


@dataclass
class ProviderSummary:
    name: str
    invoices_count: int
    gross_total: float
    payable_total: float


@dataclass
class Mismatch:
    """A single field mismatch between a provider sheet and Summary."""

    provider: str
    field: str
    expected: str  # Summary value (formatted)
    actual: str  # Sheet/UI value (formatted)
    source: str  # e.g. "CPVP sheet", "CPVP - Items sheet", "UI"
    reason: str = "values differ beyond tolerance"

    def message(self) -> str:
        return (
            f"{self.provider}: {self.field} does not match Summary "
            f"({self.reason}) — "
            f"{self.source} has {self.actual}, Summary has {self.expected}"
        )


@dataclass
class ValidationResult:
    provider: str
    passed: bool = True
    checks: list[str] = field(default_factory=list)
    mismatches: list[Mismatch] = field(default_factory=list)

    def add_pass(self, message: str) -> None:
        self.checks.append(message)

    def add_mismatch(
        self,
        field: str,
        expected,
        actual,
        source: str,
        *,
        is_currency: bool = False,
        reason: str = "values differ beyond tolerance",
    ) -> None:
        if is_currency:
            exp_fmt = f"${float(expected):,.2f}"
            act_fmt = f"${float(actual):,.2f}"
        else:
            exp_fmt = str(expected)
            act_fmt = str(actual)

        self.mismatches.append(
            Mismatch(
                provider=self.provider,
                field=field,
                expected=exp_fmt,
                actual=act_fmt,
                source=source,
                reason=reason,
            )
        )
        self.passed = False

    @property
    def errors(self) -> list[str]:
        """Plain-text mismatch messages (for pytest / logs)."""
        return [m.message() for m in self.mismatches]


def _to_float(value: Any) -> float | None:
    amount = parse_decimal(value)
    return float(amount) if amount is not None else None


def _approx_equal(a: float | None, b: float | None, tol: float = CURRENCY_TOLERANCE) -> bool:
    return compare_values(
        a,
        b,
        kind="amount",
        allow_zero_missing=True,
        tolerance=Decimal(str(tol)),
    ).equal


def _find_header_row(ws: Worksheet, keywords: list[str], max_scan: int = 30) -> int | None:
    for row in range(1, max_scan + 1):
        row_values = [str(c.value).lower() if c.value is not None else "" for c in ws[row]]
        joined = " ".join(row_values)
        if all(k.lower() in joined for k in keywords):
            return row
    return None


def _col_index_from_header(ws: Worksheet, header_row: int, *names: str) -> int | None:
    headers = {
        str(cell.value).strip().lower(): idx
        for idx, cell in enumerate(ws[header_row], start=1)
        if cell.value is not None
    }
    for name in names:
        key = name.lower()
        if key in headers:
            return headers[key]
        for header, idx in headers.items():
            if key in header:
                return idx
    return None


def read_summary_sheet(wb: openpyxl.Workbook) -> list[ProviderSummary]:
    """Read Summary sheet provider rows."""
    if "Summary" not in wb.sheetnames:
        raise ValueError("Workbook missing 'Summary' sheet")

    ws = wb["Summary"]
    header_row = _find_header_row(ws, ["service provider", "invoices"])
    if header_row is None:
        header_row = 1

    name_col = _col_index_from_header(ws, header_row, "service provider name", "service provider")
    count_col = _col_index_from_header(ws, header_row, "invoices count", "invoice count")
    gross_col = _col_index_from_header(ws, header_row, "gross total")
    payable_col = _col_index_from_header(ws, header_row, "payable total")

    if not all([name_col, count_col, gross_col, payable_col]):
        raise ValueError(
            f"Could not locate Summary columns. Found: name={name_col}, count={count_col}, "
            f"gross={gross_col}, payable={payable_col}"
        )

    providers: list[ProviderSummary] = []
    for row in range(header_row + 1, ws.max_row + 1):
        name = ws.cell(row, name_col).value
        if not name or str(name).strip().lower() in ("grand total", "total"):
            continue
        count_value = ws.cell(row, count_col).value
        if isinstance(count_value, bool):
            raise ValueError(
                f"Invalid boolean invoice count for service provider {name!r}."
            )
        count_number = _to_float(count_value)
        providers.append(
            ProviderSummary(
                name=str(name).strip(),
                invoices_count=int(count_number) if count_number is not None else 0,
                gross_total=float(_to_float(ws.cell(row, gross_col).value) or 0),
                payable_total=float(_to_float(ws.cell(row, payable_col).value) or 0),
            )
        )
    return providers


def resolve_provider_sheet(wb: openpyxl.Workbook, provider_name: str) -> str | None:
    """Match provider name to workbook sheet (full name or abbreviation)."""
    names = wb.sheetnames
    if provider_name in names:
        return provider_name

    # Exact match ignoring case
    lower_map = {n.lower(): n for n in names}
    if provider_name.lower() in lower_map:
        return lower_map[provider_name.lower()]

    # Abbreviation / prefix match (e.g. CPVP for Centennial Park Veterinary Practice)
    initials = "".join(word[0] for word in provider_name.split() if word[0].isalpha()).upper()
    for sheet in names:
        if sheet.endswith(" - Items"):
            continue
        if sheet.lower() == initials.lower():
            return sheet
        if sheet.lower() in provider_name.lower() or provider_name.lower().startswith(sheet.lower()):
            return sheet

    # First word match
    first_word = provider_name.split()[0].lower()
    for sheet in names:
        if sheet.endswith(" - Items") or sheet == "Summary":
            continue
        if sheet.lower().startswith(first_word):
            return sheet

    return None


def resolve_items_sheet(wb: openpyxl.Workbook, provider_sheet: str) -> str | None:
    provider_key = _normalize_sheet_name(provider_sheet)
    initials = "".join(
        word[0]
        for word in provider_sheet.split()
        if word and word[0].isalpha()
    )
    provider_keys = {provider_key, _normalize_sheet_name(initials)}
    expected_names = {f"{key} - items" for key in provider_keys}

    for name in wb.sheetnames:
        normalized_name = _normalize_sheet_name(name)
        if normalized_name in expected_names:
            return name

    for key in provider_keys:
        expected = f"{key} - items"
        prefix = f"{key} - "
        for name in wb.sheetnames:
            normalized_name = _normalize_sheet_name(name)
            if (
                len(name) <= 31
                and normalized_name.startswith(prefix)
                and expected.startswith(normalized_name)
            ):
                return name
    return None


def _normalize_sheet_name(name: str) -> str:
    cleaned = name.strip().strip("'\"").strip()
    normalized = " ".join(cleaned.split()).casefold()
    return re.sub(r"\s*-\s*", " - ", normalized)


def _is_numeric_id(value: Any) -> bool:
    if isinstance(value, (int, float)):
        return True
    if value is None:
        return False
    text = str(value).strip().replace(",", "")
    return text.isdigit()


def _find_invoice_data_header(ws: Worksheet) -> int | None:
    """Locate the invoice table header row (contains Invoice Id + Gross Amount)."""
    for row in range(1, min(ws.max_row, 40) + 1):
        row_values = [str(c.value).lower() if c.value is not None else "" for c in ws[row]]
        joined = " ".join(row_values)
        if "invoice id" in joined and ("gross amount" in joined or "gross" in joined):
            return row
    return None


def _iter_invoice_data_rows(ws: Worksheet, header_row: int):
    """Yield invoice data rows between header and Grand Total footer."""
    for row in range(header_row + 1, ws.max_row + 1):
        first = ws.cell(row, 1).value
        if first and str(first).strip().lower() in ("total", "grand total", "totals"):
            break
        if not _is_numeric_id(first):
            continue
        yield row


def validate_provider_sheet(
    wb: openpyxl.Workbook, summary: ProviderSummary
) -> ValidationResult:
    """Validate a single provider's sheets against Summary row."""
    result = ValidationResult(provider=summary.name, passed=True)
    sheet_name = resolve_provider_sheet(wb, summary.name)

    if not sheet_name:
        result.add_mismatch(
            "Sheet",
            expected="a provider tab in the workbook",
            actual="no matching sheet found",
            source="workbook",
        )
        return result

    ws = wb[sheet_name]
    header_row = _find_invoice_data_header(ws)
    if header_row is None:
        result.add_mismatch(
            "Invoice data",
            expected="invoice table with headers",
            actual="header row not found",
            source=f"{sheet_name} sheet",
        )
        return result

    # Current export columns: Gross Amount | Payable | Paid
    # Older exports also had Ownstable Gross between Gross and Payable.
    gross_col = _col_index_from_header(ws, header_row, "gross amount", "gross") or 7
    ownstable_col = _col_index_from_header(ws, header_row, "ownstable gross")
    payable_col = _col_index_from_header(ws, header_row, "payable", "payable total") or 9
    horse_col = _col_index_from_header(ws, header_row, "horse", "horse name") or 2

    invoice_rows = 0
    gross_sum = 0.0
    ownstable_sum = 0.0
    payable_sum = 0.0
    horses: set[str] = set()
    has_ownstable_column = ownstable_col is not None

    for row in _iter_invoice_data_rows(ws, header_row):
        invoice_rows += 1
        gross = _to_float(ws.cell(row, gross_col).value)
        payable = _to_float(ws.cell(row, payable_col).value)
        horse = ws.cell(row, horse_col).value

        if has_ownstable_column:
            ownstable = _to_float(ws.cell(row, ownstable_col).value)
        elif gross is not None and payable is not None:
            ownstable = gross - payable
        else:
            ownstable = None

        if gross is not None:
            gross_sum += gross
        if ownstable is not None:
            ownstable_sum += ownstable
        if payable is not None:
            payable_sum += payable
        if horse:
            horses.add(str(horse).strip())

    expected_ownstable_from_summary = summary.gross_total - summary.payable_total

    # A: Summary vs provider sheet
    if invoice_rows == summary.invoices_count:
        result.add_pass(
            f"Invoices Count matches Summary ({invoice_rows}) — verified on {sheet_name} sheet"
        )
    else:
        result.add_mismatch(
            "Invoices Count",
            expected=summary.invoices_count,
            actual=invoice_rows,
            source=f"{sheet_name} sheet",
        )

    if _approx_equal(gross_sum, summary.gross_total):
        result.add_pass(
            f"Gross Total matches Summary (${gross_sum:,.2f}) — sum of Gross Amount on {sheet_name} sheet"
        )
    else:
        result.add_mismatch(
            "Gross Total",
            expected=summary.gross_total,
            actual=gross_sum,
            source=f"{sheet_name} sheet (Gross Amount)",
            is_currency=True,
        )

    if _approx_equal(payable_sum, summary.payable_total):
        result.add_pass(
            f"Payable Total matches Summary (${payable_sum:,.2f}) — sum of Payable on {sheet_name} sheet"
        )
    else:
        result.add_mismatch(
            "Payable Total",
            expected=summary.payable_total,
            actual=payable_sum,
            source=f"{sheet_name} sheet (Payable)",
            is_currency=True,
        )

    result.add_pass(f"Distinct horses on {sheet_name} sheet (Column B): {len(horses)}")

    ownstable_source = (
        f"{sheet_name} sheet (Ownstable Gross)"
        if has_ownstable_column
        else f"{sheet_name} sheet (Gross − Payable)"
    )
    if _approx_equal(ownstable_sum, expected_ownstable_from_summary):
        result.add_pass(
            f"Ownstable Gross matches Summary Gross − Payable "
            f"(${ownstable_sum:,.2f}) — verified via {ownstable_source}"
        )
    else:
        result.add_mismatch(
            "Ownstable Gross Total",
            expected=expected_ownstable_from_summary,
            actual=ownstable_sum,
            source=ownstable_source,
            is_currency=True,
        )

    # Items sheet validation
    items_sheet = resolve_items_sheet(wb, sheet_name)
    if items_sheet:
        items_ws = wb[items_sheet]
        items_header = _find_invoice_data_header(items_ws)
        if items_header is None:
            result.add_mismatch(
                "Invoice data",
                expected="items table with headers",
                actual="header row not found",
                source=f"{items_sheet} sheet",
            )
            return result

        gross_amount_col = _col_index_from_header(
            items_ws, items_header, "gross amount", "gross"
        )
        if gross_amount_col:
            items_gross_sum = 0.0
            for row in _iter_invoice_data_rows(items_ws, items_header):
                val = _to_float(items_ws.cell(row, gross_amount_col).value)
                if val is not None:
                    items_gross_sum += val

            if _approx_equal(items_gross_sum, summary.gross_total, ITEMS_TOLERANCE):
                result.add_pass(
                    f"Items Gross Amount matches Summary Gross Total "
                    f"(${items_gross_sum:,.2f}) — verified on {items_sheet} sheet"
                )
            else:
                result.add_mismatch(
                    "Gross Total (Items sheet)",
                    expected=summary.gross_total,
                    actual=items_gross_sum,
                    source=f"{items_sheet} sheet",
                    is_currency=True,
                )
        else:
            result.add_mismatch(
                "Gross Amount column",
                expected="a 'Gross Amount' column",
                actual="column not found",
                source=f"{items_sheet} sheet",
            )
    else:
        result.add_mismatch(
            "Items sheet",
            expected=f"'{sheet_name} - Items' tab",
            actual="tab not found in workbook",
            source="workbook",
        )

    return result


def validate_extract_workbook(excel_path: Path) -> list[ValidationResult]:
    """Run all Part A validations for every service provider in Summary."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    summaries = read_summary_sheet(wb)
    return [validate_provider_sheet(wb, summary) for summary in summaries]


def collect_all_mismatches(results: list[ValidationResult]) -> list[Mismatch]:
    """Flatten all mismatches across providers."""
    mismatches: list[Mismatch] = []
    for result in results:
        mismatches.extend(result.mismatches)
    return mismatches


def format_mismatch_report(results: list[ValidationResult]) -> str:
    """Build a human-readable mismatch report for console, pytest, and file output."""
    lines: list[str] = []
    passed = sum(1 for r in results if r.passed)
    total = len(results)
    all_mismatches = collect_all_mismatches(results)

    lines.append("=" * 72)
    lines.append("SERVICE PROVIDER STATEMENT — EXCEL VALIDATION REPORT")
    lines.append("=" * 72)
    lines.append(f"Result: {passed}/{total} service providers passed")
    lines.append("")

    if all_mismatches:
        lines.append("MISMATCHES (does not match Summary):")
        lines.append("-" * 72)
        for i, m in enumerate(all_mismatches, 1):
            lines.append(f"  {i}. {m.message()}")
        lines.append("-" * 72)
        lines.append("")
    else:
        lines.append("No mismatches — all service providers match Summary.")
        lines.append("")

    lines.append("DETAIL BY SERVICE PROVIDER:")
    lines.append("-" * 72)
    for result in results:
        status = "PASSED" if result.passed else "FAILED"
        lines.append(f"\n[{status}] {result.provider}")
        if result.mismatches:
            for m in result.mismatches:
                lines.append(f"  ✗ {m.field}: {m.source} = {m.actual} | Summary = {m.expected}")
        if result.checks:
            for check in result.checks:
                lines.append(f"  ✓ {check}")

    lines.append("")
    lines.append("=" * 72)
    return "\n".join(lines)


def print_validation_report(results: list[ValidationResult]) -> None:
    print(format_mismatch_report(results))
