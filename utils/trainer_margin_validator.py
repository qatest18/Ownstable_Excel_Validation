"""Validate Trainer Margin Statement Extract workbook totals."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from html import escape
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from config import CURRENCY_TOLERANCE
from utils.html_report import render_report_page
from utils.value_comparison import is_missing, normalize_text, parse_decimal

SUMMARY_CELLS = {
    "invoice_count": "B5",
    "invoice_item_count": "B6",
    "cost": "B8",
    "trainer_amount": "B9",
    "gst": "B10",
    "gross": "B11",
}


@dataclass
class TrainerMarginCheck:
    name: str
    expected: float
    actual: float
    passed: bool
    provider: str = ""
    currency: bool = False

    def message(self) -> str:
        expected = _format_value(self.expected, self.currency)
        actual = _format_value(self.actual, self.currency)
        scope = f"{self.provider}: " if self.provider else ""
        return (
            f"{scope}{self.name} - expected {expected}, actual {actual}: "
            f"{'PASS' if self.passed else 'FAIL'}"
        )


def _number(value: Any, *, location: str) -> float:
    try:
        number = parse_decimal(value)
    except ValueError as exc:
        raise ValueError(f"Invalid numeric value at {location}: {value!r}") from exc
    if number is None:
        return 0.0
    return float(number)


def _optional_number(value: Any) -> float | None:
    if is_missing(value):
        return None
    return _number(value, location="workbook data")


def _normalize(value: Any) -> str:
    return normalize_text(value).casefold()


def _is_total(value: Any) -> bool:
    return _normalize(value) in {"total", "grand total", "totals"}


def _format_value(value: float, currency: bool) -> str:
    return f"${value:,.2f}" if currency else f"{value:,.0f}"


def _check(
    name: str,
    expected: float,
    actual: float,
    *,
    provider: str = "",
    currency: bool = False,
) -> TrainerMarginCheck:
    passed = (
        abs(expected - actual) <= CURRENCY_TOLERANCE
        if currency
        else expected == actual
    )
    return TrainerMarginCheck(name, expected, actual, passed, provider, currency)


def _find_data_header(ws: Worksheet, kind: str) -> int:
    for row in range(1, min(ws.max_row, 40) + 1):
        values = [_normalize(cell.value) for cell in ws[row]]
        if kind == "invoices":
            if (
                any("invoice" in value for value in values)
                and any("trainer" in value for value in values)
                and any("gross" in value for value in values)
            ):
                return row
        elif (
            any("item" in value for value in values)
            and any("invoice" in value for value in values)
            and any("cost" in value for value in values)
            and (
                any("gross" in value for value in values)
                or any("trainer" in value for value in values)
            )
        ):
            return row
    raise ValueError(f"Could not locate the {kind} table header row")


def _column_by_header(ws: Worksheet, header_row: int, header: str) -> int:
    expected = _normalize(header)
    for column in range(1, ws.max_column + 1):
        if _normalize(ws.cell(header_row, column).value) == expected:
            return column
    raise ValueError(f"Could not find '{header}' column in {ws.title} sheet")


def _optional_column_by_header(
    ws: Worksheet, header_row: int, *headers: str
) -> int | None:
    expected = {_normalize(header) for header in headers}
    for column in range(1, ws.max_column + 1):
        if _normalize(ws.cell(header_row, column).value) in expected:
            return column
    return None


def _data_rows(ws: Worksheet, header_row: int):
    for row in range(header_row + 1, ws.max_row + 1):
        key = ws.cell(row, 1).value
        if _is_total(key):
            break
        if (
            key is not None
            and str(key).strip()
            and _normalize(key) not in {"invoice id", "invoice item id"}
        ):
            yield row


def _column_sum(ws: Worksheet, rows: list[int], column: int) -> float:
    return sum(
        value
        for row in rows
        if (value := _optional_number(ws.cell(row, column).value)) is not None
    )


def _distinct_count(ws: Worksheet, rows: list[int], column: int) -> int:
    values = {
        str(ws.cell(row, column).value).strip()
        for row in rows
        if ws.cell(row, column).value is not None
        and str(ws.cell(row, column).value).strip()
        and not _is_total(ws.cell(row, column).value)
    }
    return len(values)


def _summary_provider_amounts(ws: Worksheet) -> dict[str, dict[str, float]]:
    providers: dict[str, dict[str, float]] = {}
    prefixes = {
        "Trainer Amount - ": "trainer_amount",
        "Gross Amount - ": "gross",
    }
    for row in range(1, ws.max_row + 1):
        label = ws.cell(row, 1).value
        value = ws.cell(row, 2).value
        if not isinstance(label, str):
            continue
        for prefix, metric in prefixes.items():
            if label.startswith(prefix):
                provider = label[len(prefix):].strip()
                if provider:
                    providers.setdefault(provider, {})[metric] = _number(
                        value, location=f"Summary!B{row}"
                    )
                break
    return providers


def validate_trainer_margin_workbook(excel_path: Path) -> list[TrainerMarginCheck]:
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    try:
        return _validate_loaded_workbook(wb)
    finally:
        wb.close()


def _validate_loaded_workbook(wb: openpyxl.Workbook) -> list[TrainerMarginCheck]:
    required_sheets = {"Summary", "Invoices", "Invoice Items"}
    missing = required_sheets.difference(wb.sheetnames)
    if missing:
        raise ValueError(f"Workbook missing required sheet(s): {', '.join(sorted(missing))}")

    summary_ws = wb["Summary"]
    summary_values = {
        name: _number(summary_ws[cell].value, location=f"Summary!{cell}")
        for name, cell in SUMMARY_CELLS.items()
    }
    invoice_ws = wb["Invoices"]
    item_ws = wb["Invoice Items"]
    invoice_header_row = _find_data_header(invoice_ws, "invoices")
    item_header_row = _find_data_header(item_ws, "invoice items")
    invoice_rows = list(_data_rows(invoice_ws, invoice_header_row))
    item_rows = list(_data_rows(item_ws, item_header_row))
    if not invoice_rows or not item_rows:
        raise ValueError("Invoices and Invoice Items sheets must contain data rows")

    results = []
    summary_providers = _summary_provider_amounts(summary_ws)
    incomplete_providers = [
        name
        for name, values in summary_providers.items()
        if "trainer_amount" not in values or "gross" not in values
    ]
    if incomplete_providers:
        raise ValueError(
            "Summary is missing Trainer Amount or Gross Amount for: "
            + ", ".join(incomplete_providers)
        )
    complete_providers = list(summary_providers.items())
    if not complete_providers:
        raise ValueError(
            "Summary must contain at least two service provider with both Trainer "
            "Amount and Gross Amount values"
        )
    trainer_total = sum(
        values["trainer_amount"] for _, values in complete_providers
    )
    gross_total = sum(values["gross"] for _, values in complete_providers)
    item_cost_col = _optional_column_by_header(
        item_ws, item_header_row, "Total Cost", "Cost", "Amount"
    ) or 7
    item_trainer_col = _optional_column_by_header(
        item_ws, item_header_row, "Trainer Amount"
    )
    item_gst_col = _optional_column_by_header(
        item_ws, item_header_row, "Total GST", "GST", "GST Amount"
    )
    item_gross_col = _optional_column_by_header(
        item_ws, item_header_row, "Total Gross Amount", "Gross Amount", "Gross"
    ) or 9

    results.extend(
        [
            _check(
                "Summary Total Trainer Amount (B9) vs provider Trainer Amount rows",
                summary_values["trainer_amount"],
                trainer_total,
                currency=True,
            ),
            _check(
                "Summary Total Gross Amount (B11) vs provider Gross Amount rows",
                summary_values["gross"],
                gross_total,
                currency=True,
            ),
            _check(
                "Invoices distinct Invoice IDs (Column A) vs Summary Number of Invoices (B5)",
                summary_values["invoice_count"],
                _distinct_count(invoice_ws, invoice_rows, 1),
            ),
            _check(
                "Invoices Item Count (Column M) vs Summary Number of InvoiceItems (B6)",
                summary_values["invoice_item_count"],
                _column_sum(invoice_ws, invoice_rows, 13),
            ),
            _check(
                "Invoices Total Cost (Column N) vs Summary Total Cost Amount (B8)",
                summary_values["cost"],
                _column_sum(invoice_ws, invoice_rows, 14),
                currency=True,
            ),
            _check(
                "Invoices Trainer Amount (Column O) vs Summary Total Trainer Amount (B9)",
                summary_values["trainer_amount"],
                _column_sum(invoice_ws, invoice_rows, 15),
                currency=True,
            ),
            _check(
                "Invoices Total GST (Column P) vs Summary Total GST (B10)",
                summary_values["gst"],
                _column_sum(invoice_ws, invoice_rows, 16),
                currency=True,
            ),
            _check(
                "Invoices Total Gross Amount (Column Q) vs Summary Total Gross Amount (B11)",
                summary_values["gross"],
                _column_sum(invoice_ws, invoice_rows, 17),
                currency=True,
            ),
            _check(
                "Invoice Items distinct Invoice IDs (Column B) vs Summary Number of Invoices (B5)",
                summary_values["invoice_count"],
                _distinct_count(item_ws, item_rows, 2),
            ),
            _check(
                "Invoice Items distinct Invoice Item IDs (Column A) vs Summary Number of InvoiceItems (B6)",
                summary_values["invoice_item_count"],
                _distinct_count(item_ws, item_rows, 1),
            ),
            _check(
                "Invoice Items Total Cost (Column G) vs Summary Total Cost Amount (B8)",
                summary_values["cost"],
                _column_sum(item_ws, item_rows, item_cost_col),
                currency=True,
            ),
        ]
    )

    if item_trainer_col is not None:
        results.append(
            _check(
                f"Invoice Items Trainer Amount (Column {openpyxl.utils.get_column_letter(item_trainer_col)}) vs Summary Total Trainer Amount (B9)",
                summary_values["trainer_amount"],
                _column_sum(item_ws, item_rows, item_trainer_col),
                currency=True,
            )
        )
    if item_gst_col is not None:
        results.append(
            _check(
                f"Invoice Items Total GST (Column {openpyxl.utils.get_column_letter(item_gst_col)}) vs Summary Total GST (B10)",
                summary_values["gst"],
                _column_sum(item_ws, item_rows, item_gst_col),
                currency=True,
            )
        )
    results.append(
        _check(
            f"Invoice Items Total Gross Amount (Column {openpyxl.utils.get_column_letter(item_gross_col)}) vs Summary Total Gross Amount (B11)",
            summary_values["gross"],
            _column_sum(item_ws, item_rows, item_gross_col),
            currency=True,
        )
    )

    invoice_provider_col = _column_by_header(
        invoice_ws, _find_data_header(invoice_ws, "invoices"), "Service Provider"
    )
    item_provider_col = _column_by_header(
        item_ws, _find_data_header(item_ws, "invoice items"), "Service Provider"
    )
    for provider, summary_amounts in complete_providers:
        matching_invoice_rows = [
            row
            for row in invoice_rows
            if _normalize(invoice_ws.cell(row, invoice_provider_col).value)
            == _normalize(provider)
        ]
        matching_item_rows = [
            row
            for row in item_rows
            if _normalize(item_ws.cell(row, item_provider_col).value)
            == _normalize(provider)
        ]
        if "trainer_amount" in summary_amounts:
            results.append(
                _check(
                    "Service Provider Trainer Amount (Summary vs Invoices Column O)",
                    summary_amounts["trainer_amount"],
                    _column_sum(invoice_ws, matching_invoice_rows, 15),
                    provider=provider,
                    currency=True,
                )
            )
            if item_trainer_col is not None:
                results.append(
                    _check(
                        f"Service Provider Trainer Amount (Summary vs Invoice Items Column {openpyxl.utils.get_column_letter(item_trainer_col)})",
                        summary_amounts["trainer_amount"],
                        _column_sum(item_ws, matching_item_rows, item_trainer_col),
                        provider=provider,
                        currency=True,
                    )
                )
        if "gross" in summary_amounts:
            results.extend(
                [
                    _check(
                        "Service Provider Gross Amount (Summary vs Invoices Column Q)",
                        summary_amounts["gross"],
                        _column_sum(invoice_ws, matching_invoice_rows, 17),
                        provider=provider,
                        currency=True,
                    ),
                    _check(
                        f"Service Provider Gross Amount (Summary vs Invoice Items Column {openpyxl.utils.get_column_letter(item_gross_col)})",
                        summary_amounts["gross"],
                        _column_sum(item_ws, matching_item_rows, item_gross_col),
                        provider=provider,
                        currency=True,
                    ),
                ]
            )
    return results


def format_trainer_margin_report(
    results: list[TrainerMarginCheck], *, excel_file: str = ""
) -> str:
    passed = sum(result.passed for result in results)
    lines = [
        "=" * 78,
        "TRAINER MARGIN STATEMENT EXTRACT - EXCEL VALIDATION REPORT",
        "=" * 78,
        f"Excel file: {excel_file or '(not specified)'}",
        f"Result: {passed}/{len(results)} checks passed",
        "",
    ]
    lines.extend(
        f"{'PASS' if result.passed else 'FAIL'}  {result.message()}"
        for result in results
    )
    return "\n".join(lines)


def format_trainer_margin_html_report(
    results: list[TrainerMarginCheck], *, excel_file: str
) -> str:
    passed = sum(result.passed for result in results)
    total = len(results)
    generated = datetime.now().strftime("%d %b %Y, %I:%M %p")

    mismatch_rows = []
    for number, result in enumerate(
        (check for check in results if not check.passed), start=1
    ):
        mismatch_rows.append(
            f"<tr class='fail'><td>{number}</td>"
            f"<td>{escape(result.provider or 'Workbook totals')}</td>"
            f"<td>{escape(result.name)}</td>"
            f"<td class='expected'>{escape(_format_value(result.expected, result.currency))}</td>"
            f"<td class='actual'>{escape(_format_value(result.actual, result.currency))}</td></tr>"
        )
    if not mismatch_rows:
        mismatch_rows.append(
            "<tr><td colspan='5' class='ok'>"
            "No mismatches — all workbook totals match.</td></tr>"
        )

    grouped_checks: dict[str, list[TrainerMarginCheck]] = {}
    for result in results:
        scope = result.provider or "Workbook totals"
        grouped_checks.setdefault(scope, []).append(result)

    cards = []
    for scope, checks in grouped_checks.items():
        scope_passed = sum(check.passed for check in checks)
        status = "passed" if scope_passed == len(checks) else "failed"
        label = "PASSED" if status == "passed" else "FAILED"
        check_items = "".join(
            f"<li class='{'good' if check.passed else 'bad'}'>"
            f"{escape(check.message())}</li>"
            for check in checks
        )
        cards.append(
            f"<section class='card {status}'><header><h3>{escape(scope)}</h3>"
            f"<span class='badge {status}'>{label}</span></header>"
            f"<p class='counts'>{scope_passed}/{len(checks)} checks passed</p>"
            f"<ul>{check_items}</ul></section>"
        )

    sections = f"""
    <section class="panel">
      <h2>Mismatch Summary</h2>
      <p class="banner {'pass' if passed == total else 'fail'}">
        Result: {passed}/{total} checks passed
        {'— all workbook totals match' if passed == total else f'— {total - passed} check(s) failed'}
      </p>
      <p class="section-description">Workbook total differences between Summary, Invoices, and Invoice Items.</p>
      <p class="meta"><strong>Excel:</strong> {escape(excel_file)}</p>
      <div class="table-scroll"><table>
        <thead><tr><th>#</th><th>Validation Scope</th><th>Check</th>
          <th>Expected Value</th><th>Actual Value</th></tr></thead>
        <tbody>{''.join(mismatch_rows)}</tbody>
      </table></div>
    </section>
    <section class="panel">
      <h2>Detail by Service Provider</h2>
      <p class="section-description">Outcome and validation details, grouped by workbook scope.</p>
      {''.join(cards)}
    </section>
    """
    return render_report_page(
        title="Trainer Margin Statement Extract — Excel Validation",
        description="Read-only workbook consistency checks",
        generated=generated,
        stats=[
            ("Passed checks", str(passed), "pass"),
            ("Failed checks", str(total - passed), "fail"),
            ("Checks recorded", str(total), "info"),
        ],
        outcomes=[
            ("Passed", passed, "pass"),
            ("Failed", total - passed, "fail"),
        ],
        sections=sections,
    )


def save_trainer_margin_report(
    results: list[TrainerMarginCheck], output_dir: Path, *, excel_file: str
) -> dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    base_name = "trainer_margin_statement_extract_validation_report"
    txt_path = output_dir / f"{base_name}.txt"
    html_path = output_dir / f"{base_name}.html"
    txt_path.write_text(
        format_trainer_margin_report(results, excel_file=excel_file), encoding="utf-8"
    )
    html_path.write_text(
        format_trainer_margin_html_report(results, excel_file=excel_file),
        encoding="utf-8",
    )
    return {"txt": txt_path, "html": html_path}
