"""Validate Accounting Summary Extract workbook totals."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from html import escape
from pathlib import Path
import re
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from config import CURRENCY_TOLERANCE
from utils.html_report import render_report_page
from utils.value_comparison import is_missing, normalize_text, parse_decimal

SUMMARY_GROSS_CELL = "B5"
SUMMARY_FIELD_ALIASES = {
    "cost": ("total cost amount", "total cost", "cost amount"),
    "gst": ("total gst amount", "total gst", "gst amount", "gst"),
    "gross": ("total gross amount", "total gross", "gross amount"),
    "item_count": (
        "total invoice item count",
        "invoice item count",
        "total item count",
        "item count",
    ),
}
DETAIL_COLUMNS = {"cost": 14, "gst": 15, "gross": 16, "item_count": 3}


@dataclass(frozen=True)
class AccountingSummaryCheck:
    category: str
    field: str
    expected: Any
    actual: Any
    passed: bool
    detail: str = ""

    def message(self) -> str:
        status = "PASS" if self.passed else "FAIL"
        detail = f" ({self.detail})" if self.detail else ""
        return (
            f"{status}  {self.category} - {self.field}: expected "
            f"{_format_value(self.expected)}, actual {_format_value(self.actual)}"
            f"{detail}"
        )


@dataclass
class _CategoryTotals:
    name: str
    values: dict[str, Decimal | int | None]


def _normalize(value: Any) -> str:
    return " ".join(normalize_text(value).casefold().split())


def _compact(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", _normalize(value))


def _field_for_label(value: Any) -> str | None:
    label = _compact(value)
    for field, aliases in SUMMARY_FIELD_ALIASES.items():
        if label in {_compact(alias) for alias in aliases}:
            return field
    return None


def _number(value: Any, *, location: str) -> Decimal:
    try:
        parsed = parse_decimal(value)
    except ValueError as exc:
        raise ValueError(f"Invalid numeric value at {location}: {value!r}") from exc
    if parsed is None:
        raise ValueError(f"Missing numeric value at {location}")
    return parsed


def _format_value(value: Any) -> str:
    if value is None:
        return "(missing)"
    if isinstance(value, Decimal):
        return f"{value:,.2f}"
    return str(value)


def _header_mapping(ws: Worksheet) -> tuple[int, int, dict[str, int]] | None:
    for row in range(1, min(ws.max_row, 50) + 1):
        mapping: dict[str, int] = {}
        category_col: int | None = None
        for column in range(1, ws.max_column + 1):
            value = ws.cell(row, column).value
            field = _field_for_label(value)
            if field:
                mapping[field] = column
            elif "category" in _compact(value) or _compact(value) in {"name", "type"}:
                category_col = column
        if set(SUMMARY_FIELD_ALIASES).issubset(mapping):
            if category_col is None:
                category_col = next(
                    (
                        column
                        for column in range(1, ws.max_column + 1)
                        if column not in mapping.values()
                    ),
                    None,
                )
            if category_col is not None:
                return row, category_col, mapping
    return None


def _read_summary_value(
    ws: Worksheet, row: int, field_columns: dict[str, int], field: str
) -> Decimal | int | None:
    column = field_columns.get(field)
    if column is None:
        return None
    value = ws.cell(row, column).value
    if is_missing(value):
        return None
    try:
        parsed = _number(
            value, location=f"{ws.title}!{ws.cell(row, column).coordinate}"
        )
    except ValueError:
        return None
    return int(parsed) if field == "item_count" and parsed == parsed.to_integral_value() else parsed


def _parse_table_categories(ws: Worksheet) -> list[_CategoryTotals]:
    header = _header_mapping(ws)
    if header is None:
        return []
    header_row, category_col, field_columns = header
    categories = []
    for row in range(header_row + 1, ws.max_row + 1):
        raw_name = ws.cell(row, category_col).value
        if is_missing(raw_name):
            continue
        name = normalize_text(raw_name)
        if _compact(name) in {"total", "grandtotal", "overalltotal"}:
            continue
        values = {
            field: _read_summary_value(ws, row, field_columns, field)
            for field in SUMMARY_FIELD_ALIASES
        }
        categories.append(_CategoryTotals(name, values))
    return categories


def _parse_summary_sections(ws: Worksheet) -> list[_CategoryTotals]:
    categories: list[_CategoryTotals] = []
    active_category = ""
    row = 1
    while row <= ws.max_row:
        values = [ws.cell(row, column).value for column in range(1, ws.max_column + 1)]
        field_columns = {
            field: column
            for column, value in enumerate(values, start=1)
            if (field := _field_for_label(value)) is not None
        }
        if (
            set(SUMMARY_FIELD_ALIASES).issubset(field_columns)
            and _compact(values[0]) == "description"
        ):
            category_name = active_category
            total_row = None
            for candidate_row in range(row + 1, ws.max_row + 1):
                label = ws.cell(candidate_row, 1).value
                if _compact(label) in {"total", "grandtotal", "overalltotal"}:
                    total_row = candidate_row
                    break
                if (
                    not is_missing(label)
                    and isinstance(label, str)
                    and all(
                        is_missing(ws.cell(candidate_row, column).value)
                        for column in range(2, len(field_columns) + 2)
                    )
                ):
                    break

            totals: dict[str, Decimal | int | None] = {
                field: None for field in SUMMARY_FIELD_ALIASES
            }
            if total_row is not None:
                for field, column in field_columns.items():
                    raw_value = ws.cell(total_row, column).value
                    if is_missing(raw_value):
                        continue
                    try:
                        parsed = _number(
                            raw_value,
                            location=f"{ws.title}!{ws.cell(total_row, column).coordinate}",
                        )
                    except ValueError:
                        continue
                    totals[field] = (
                        int(parsed)
                        if field == "item_count"
                        and parsed == parsed.to_integral_value()
                        else parsed
                    )
            if category_name:
                categories.append(_CategoryTotals(category_name, totals))
            row = total_row + 1 if total_row is not None else row + 1
            active_category = ""
            continue

        if not is_missing(values[0]) and isinstance(values[0], str):
            candidate = normalize_text(values[0])
            if not any(_field_for_label(value) for value in values):
                active_category = candidate
        row += 1
    return categories


def _parse_section_categories(ws: Worksheet) -> list[_CategoryTotals]:
    categories: dict[str, _CategoryTotals] = {}
    active_category = ""
    for row in range(1, ws.max_row + 1):
        cells = [ws.cell(row, column).value for column in range(1, ws.max_column + 1)]
        populated = [(column, value) for column, value in enumerate(cells, start=1) if not is_missing(value)]
        field_location: tuple[int, str] | None = None
        for column, value in populated:
            field = _field_for_label(value)
            if field:
                field_location = (column, field)
                break

        if field_location is None:
            if populated and isinstance(populated[0][1], str):
                label = normalize_text(populated[0][1])
                if not any(_field_for_label(value) for _, value in populated):
                    active_category = label
            continue

        field_column, field = field_location
        category_name = active_category
        if field_column > 1:
            preceding = ws.cell(row, field_column - 1).value
            if isinstance(preceding, str) and not is_missing(preceding):
                category_name = normalize_text(preceding)
        elif isinstance(cells[0], str):
            label = normalize_text(cells[0])
            compact_label = _compact(label)
            for aliases in SUMMARY_FIELD_ALIASES.values():
                for alias in aliases:
                    suffix = _compact(alias)
                    if compact_label.endswith(suffix) and len(compact_label) > len(suffix):
                        category_name = label[: len(label) - len(alias)].strip(" :-")

        if not category_name:
            continue
        entry = categories.setdefault(
            category_name,
            _CategoryTotals(
                category_name,
                {name: None for name in SUMMARY_FIELD_ALIASES},
            ),
        )
        value_column = field_column + 1
        raw_value = ws.cell(row, value_column).value
        if is_missing(raw_value):
            entry.values[field] = None
        else:
            parsed = _number(
                raw_value,
                location=f"{ws.title}!{ws.cell(row, value_column).coordinate}",
            )
            entry.values[field] = (
                int(parsed)
                if field == "item_count" and parsed == parsed.to_integral_value()
                else parsed
            )
    return list(categories.values())


def _category_totals(ws: Worksheet) -> list[_CategoryTotals]:
    return (
        _parse_summary_sections(ws)
        or _parse_table_categories(ws)
        or _parse_section_categories(ws)
    )


def _sheet_key(value: Any) -> tuple[str, ...]:
    tokens = re.findall(r"[a-z0-9]+", _normalize(value).replace("&", " and "))
    normalized = []
    for token in tokens:
        if token in {"and", "fee", "fees"}:
            continue
        if token in {"employer", "employment"}:
            token = "employ"
        elif len(token) > 3 and token.endswith("s"):
            token = token[:-1]
        normalized.append(token)
    return tuple(normalized)


def _worksheet_matches(wb: openpyxl.Workbook, category: str) -> list[Worksheet]:
    target = _sheet_key(category)
    return [
        ws
        for ws in wb.worksheets
        if _sheet_key(ws.title) == target and ws.title != "Summary"
    ]


def _detail_header_row(ws: Worksheet) -> int:
    for row in range(1, min(ws.max_row, 50) + 1):
        if (
            "invoiceitemid" in _compact(ws.cell(row, 3).value)
            and _field_for_label(ws.cell(row, 14).value) == "cost"
            and _field_for_label(ws.cell(row, 15).value) == "gst"
            and _field_for_label(ws.cell(row, 16).value) == "gross"
        ):
            return row
    raise ValueError(f"Could not locate the detail table header in {ws.title}")


def _detail_sum(ws: Worksheet, column: int, header_row: int) -> Decimal:
    total = Decimal(0)
    for row in range(header_row + 1, ws.max_row + 1):
        value = ws.cell(row, column).value
        if is_missing(value):
            continue
        total += _number(value, location=f"{ws.title}!{ws.cell(row, column).coordinate}")
    return total


def _item_count(ws: Worksheet, header_row: int) -> int:
    return sum(
        1
        for row in range(header_row + 1, ws.max_row + 1)
        if not is_missing(ws.cell(row, 3).value)
    )


def _compare(field: str, expected: Any, actual: Any) -> bool:
    if expected is None:
        return False
    if field == "item_count":
        return isinstance(actual, int) and expected == actual
    tolerance = Decimal(str(CURRENCY_TOLERANCE))
    try:
        return abs(Decimal(str(expected)) - Decimal(str(actual))) <= tolerance
    except (InvalidOperation, TypeError, ValueError):
        return False


def validate_accounting_summary_workbook(excel_path: Path) -> list[AccountingSummaryCheck]:
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=False)
    try:
        return _validate_loaded_workbook(wb)
    finally:
        wb.close()


def _validate_loaded_workbook(wb: openpyxl.Workbook) -> list[AccountingSummaryCheck]:
    if "Summary" not in wb.sheetnames:
        raise ValueError("Workbook is missing the Summary sheet")
    summary = wb["Summary"]
    categories = _category_totals(summary)
    results: list[AccountingSummaryCheck] = []
    if not categories:
        return [
            AccountingSummaryCheck(
                "Summary",
                "Category summary structure",
                "Category totals for cost, GST, gross, and item count",
                "No recognized category totals found",
                False,
            )
        ]

    gross_values = [category.values["gross"] for category in categories]
    summary_gross = sum(
        (value for value in gross_values if isinstance(value, Decimal)),
        Decimal(0),
    )
    missing_gross = any(value is None for value in gross_values)
    gross_cell = SUMMARY_GROSS_CELL
    if is_missing(summary[gross_cell].value):
        for row in range(1, summary.max_row + 1):
            if _compact(summary.cell(row, 1).value) == _compact("Total Gross Amount"):
                gross_cell = summary.cell(row, 2).coordinate
                break
    try:
        overall_gross = _number(
            summary[gross_cell].value, location=f"Summary!{gross_cell}"
        )
        results.append(
            AccountingSummaryCheck(
                "Summary",
                "Overall Total Gross Amount",
                overall_gross,
                summary_gross,
                not missing_gross
                and abs(summary_gross - overall_gross) <= Decimal(str(CURRENCY_TOLERANCE)),
                f"compared with Summary!{gross_cell}; sum of category gross totals: "
                + " + ".join(_format_value(value) for value in gross_values),
            )
        )
    except ValueError as exc:
        results.append(
            AccountingSummaryCheck(
                "Summary", "Overall Total Gross Amount", summary[SUMMARY_GROSS_CELL].value,
                summary_gross, False, str(exc),
            )
        )

    for category in categories:
        matches = _worksheet_matches(wb, category.name)
        values = category.values
        zero_summary = all(
            value is not None and value == 0 for value in values.values()
        )
        if not matches and zero_summary:
            for field, value in values.items():
                results.append(
                    AccountingSummaryCheck(
                        category.name,
                        _field_title(field),
                        value,
                        "Worksheet absent (zero-value exception)",
                        True,
                        "expected pass: all summary values are zero",
                    )
                )
            continue
        if len(matches) != 1:
            actual = (
                "Worksheet missing"
                if not matches
                else f"Ambiguous worksheets: {', '.join(ws.title for ws in matches)}"
            )
            for field, value in values.items():
                results.append(
                    AccountingSummaryCheck(
                        category.name, _field_title(field), value, actual, False
                    )
                )
            continue

        detail = matches[0]
        try:
            header_row = _detail_header_row(detail)
        except ValueError as exc:
            for field in SUMMARY_FIELD_ALIASES:
                results.append(
                    AccountingSummaryCheck(
                        category.name,
                        _field_title(field),
                        values[field],
                        str(exc),
                        False,
                    )
                )
            continue
        for field in SUMMARY_FIELD_ALIASES:
            expected = values[field]
            try:
                actual = (
                    _item_count(detail, header_row)
                    if field == "item_count"
                    else _detail_sum(detail, DETAIL_COLUMNS[field], header_row)
                )
                passed = _compare(field, expected, actual)
                detail_message = ""
            except ValueError as exc:
                actual = f"Invalid/missing worksheet value: {exc}"
                passed = False
                detail_message = ""
            results.append(
                AccountingSummaryCheck(
                    category.name,
                    _field_title(field),
                    expected,
                    actual,
                    passed,
                    detail_message,
                )
            )
    return results


def _field_title(field: str) -> str:
    return {
        "cost": "Total Cost Amount",
        "gst": "Total GST Amount",
        "gross": "Total Gross Amount",
        "item_count": "Total Invoice Item Count",
    }[field]


def format_accounting_summary_report(
    results: list[AccountingSummaryCheck], *, excel_file: str
) -> str:
    passed = sum(result.passed for result in results)
    failed = len(results) - passed
    categories = sorted({result.category for result in results if result.category != "Summary"})
    lines = [
        "=" * 78,
        "ACCOUNTING SUMMARY EXTRACT - EXCEL VALIDATION REPORT",
        "=" * 78,
        f"Excel file: {excel_file}",
        f"Categories: {len(categories)}",
        f"Validations: {len(results)}",
        f"Passed: {passed}",
        f"Failed: {failed}",
        "",
        *(result.message() for result in results),
    ]
    return "\n".join(lines)


def save_accounting_summary_report(
    results: list[AccountingSummaryCheck], output_dir: Path, *, excel_file: str
) -> dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    base_name = "accounting_summary_extract_validation_report"
    txt_path = output_dir / f"{base_name}.txt"
    html_path = output_dir / f"{base_name}.html"
    txt_path.write_text(
        format_accounting_summary_report(results, excel_file=excel_file),
        encoding="utf-8",
    )
    html_path.write_text(
        format_accounting_summary_html_report(results, excel_file=excel_file),
        encoding="utf-8",
    )
    return {"txt": txt_path, "html": html_path}


def format_accounting_summary_html_report(
    results: list[AccountingSummaryCheck], *, excel_file: str
) -> str:
    passed = sum(result.passed for result in results)
    failed = len(results) - passed
    categories = sorted({result.category for result in results if result.category != "Summary"})
    groups: dict[str, list[AccountingSummaryCheck]] = {}
    for result in results:
        groups.setdefault(result.category, []).append(result)
    cards = []
    for category, checks in groups.items():
        group_passed = sum(check.passed for check in checks)
        status = "passed" if group_passed == len(checks) else "failed"
        rows = "".join(
            "<tr class='{}'><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>".format(
                "pass" if check.passed else "fail",
                escape(check.field),
                escape(_format_value(check.expected)),
                escape(_format_value(check.actual)),
                "PASS" if check.passed else "FAIL",
                escape(check.detail),
            )
            for check in checks
        )
        cards.append(
            f"<section class='card {status}'><header><h3>{escape(category)}</h3>"
            f"<span class='badge {status}'>{'PASSED' if status == 'passed' else 'FAILED'}</span>"
            f"</header><div class='table-scroll'><table><thead><tr>"
            "<th>Field</th><th>Expected</th><th>Actual</th><th>Status</th><th>Notes</th>"
            f"</tr></thead><tbody>{rows}</tbody></table></div></section>"
        )
    sections = (
        "<section class='panel'><h2>Category-wise Results</h2>"
        f"<p class='meta'><strong>Excel file:</strong> {escape(excel_file)}</p>"
        f"{''.join(cards)}</section>"
    )
    return render_report_page(
        title="Accounting Summary Extract — Excel Validation",
        description="Summary and category worksheet reconciliation",
        generated=datetime.now().strftime("%d %b %Y, %I:%M %p"),
        stats=[
            ("Total categories", str(len(categories)), "info"),
            ("Total validations", str(len(results)), "info"),
            ("Passed validations", str(passed), "pass"),
            ("Failed validations", str(failed), "fail"),
        ],
        outcomes=[("Passed", passed, "pass"), ("Failed", failed, "fail")],
        sections=sections,
    )
