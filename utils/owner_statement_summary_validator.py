"""Validate owner statement Summary Excel exports against Live UI totals."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from pages.owner_statement_page import HorseStatement
from utils.value_comparison import compare_values, parse_decimal

CURRENCY_TOLERANCE = Decimal("0.02")
REQUIRED_COLUMNS = {
    "trainer organisation": "trainer_organisation",
    "horse name": "horse",
    "daily fees": "daily_fees",
    "incidentals": "incidentals",
    "total cost": "total_cost",
    "gst": "gst",
    "gross amount": "gross_amount",
}
TOTAL_LABELS = {"total", "grand total", "totals"}


@dataclass(frozen=True)
class SummaryExcelHorse:
    trainer_organisation: str
    horse: str
    daily_fees: Decimal
    incidentals: Decimal
    total_cost: Decimal
    gst: Decimal
    gross_amount: Decimal


@dataclass
class ValidationCheck:
    name: str
    passed: bool
    expected: str
    actual: str
    horse: str = ""
    detail: str = ""


@dataclass
class SummaryValidation:
    checks: list[ValidationCheck] = field(default_factory=list)

    @property
    def passed(self) -> bool:
        return bool(self.checks) and all(check.passed for check in self.checks)


def _normalize_key(value: str) -> str:
    return " ".join(value.split()).casefold()


def _to_decimal(value: object, *, location: str) -> Decimal:
    try:
        result = parse_decimal(value)
    except ValueError as exc:
        raise ValueError(f"Invalid numeric value at {location}.") from exc
    if result is None:
        return Decimal("0.00")
    return result.quantize(Decimal("0.01"))


def read_summary_excel(path: Path) -> list[SummaryExcelHorse]:
    if not path.is_file() or path.stat().st_size == 0:
        raise ValueError("Summary Excel export is missing or empty.")
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("Summary export is not an Excel workbook.")

    try:
        workbook = load_workbook(path, data_only=True, read_only=True)
    except (BadZipFile, InvalidFileException, OSError) as exc:
        raise ValueError("Summary Excel export is unreadable or corrupted.") from exc

    try:
        if not workbook.worksheets:
            raise ValueError("Summary Excel workbook contains no worksheets.")
        worksheet = workbook.worksheets[0]
        header_row, columns = _find_header(worksheet)
        rows: list[SummaryExcelHorse] = []
        seen: set[str] = set()

        for row_number in range(header_row + 1, worksheet.max_row + 1):
            values = {
                name: worksheet.cell(row_number, column).value
                for name, column in columns.items()
            }
            if all(value is None or str(value).strip() == "" for value in values.values()):
                continue

            horse_value = values["horse"]
            if horse_value is None or not str(horse_value).strip():
                raise ValueError(f"Missing horse identifier at row {row_number}.")
            horse = " ".join(str(horse_value).split())
            if _normalize_key(horse) in TOTAL_LABELS:
                continue

            key = _normalize_key(horse)
            if key in seen:
                raise ValueError("Summary Excel contains duplicate horse identifiers.")
            seen.add(key)

            organisation_value = values["trainer_organisation"]
            if organisation_value is None or not str(organisation_value).strip():
                raise ValueError(
                    f"Missing trainer organisation at row {row_number}."
                )
            organisation = " ".join(str(organisation_value).split())
            rows.append(
                SummaryExcelHorse(
                    trainer_organisation=organisation,
                    horse=horse,
                    daily_fees=_to_decimal(
                        values["daily_fees"],
                        location=f"row {row_number}, Daily Fees",
                    ),
                    incidentals=_to_decimal(
                        values["incidentals"],
                        location=f"row {row_number}, Incidentals",
                    ),
                    total_cost=_to_decimal(
                        values["total_cost"],
                        location=f"row {row_number}, Total Cost",
                    ),
                    gst=_to_decimal(
                        values["gst"], location=f"row {row_number}, GST"
                    ),
                    gross_amount=_to_decimal(
                        values["gross_amount"],
                        location=f"row {row_number}, Gross Amount",
                    ),
                )
            )
        if not rows:
            raise ValueError("Summary Excel contains no horse data rows.")
        return rows
    finally:
        workbook.close()


def _find_header(worksheet) -> tuple[int, dict[str, int]]:
    expected = set(REQUIRED_COLUMNS)
    for row_number in range(1, min(worksheet.max_row, 30) + 1):
        row = {
            re.sub(r"\s+", " ", str(worksheet.cell(row_number, col).value or ""))
            .strip()
            .casefold(): col
            for col in range(1, worksheet.max_column + 1)
        }
        if expected.issubset(row):
            return row_number, {
                field: row[column_name]
                for column_name, field in REQUIRED_COLUMNS.items()
            }
    raise ValueError(
        "Summary Excel is missing one or more required report columns."
    )


def validate_summary_against_ui(
    ui_horses: list[HorseStatement], excel_horses: list[SummaryExcelHorse]
) -> SummaryValidation:
    report = SummaryValidation()
    ui_by_key: dict[str, HorseStatement] = {}
    for horse in ui_horses:
        key = _normalize_key(horse.horse)
        if key in ui_by_key:
            _check(
                report,
                "Unique UI horse identifier",
                "no duplicate horse names",
                horse.horse,
                horse=horse.horse,
                force_fail=True,
                detail="Horse names must uniquely identify each horse for comparison.",
            )
        else:
            ui_by_key[key] = horse

    excel_by_key = {_normalize_key(horse.horse): horse for horse in excel_horses}
    relevant_ui_keys = {
        key
        for key, horse in ui_by_key.items()
        if horse.has_relevant_data
    }
    for key in sorted(relevant_ui_keys - excel_by_key.keys()):
        _check(
            report,
            "Horse exists in Summary Excel",
            "present",
            "missing",
            horse=ui_by_key[key].horse,
            force_fail=True,
        )
    for key in sorted(excel_by_key.keys() - ui_by_key.keys()):
        _check(report, "Horse exists in Live UI", "present", "missing",
               horse=excel_by_key[key].horse, force_fail=True)
    for key in sorted(excel_by_key.keys() & ui_by_key.keys()):
        if key in relevant_ui_keys:
            continue
        exported = excel_by_key[key]
        for label, amount in (
            ("Daily Fees", exported.daily_fees),
            ("Incidentals", exported.incidentals),
            ("Total Cost", exported.total_cost),
            ("GST", exported.gst),
            ("Gross Amount", exported.gross_amount),
        ):
            _check(
                report,
                f"{label} for no-charge horse is zero",
                Decimal("0.00"),
                amount,
                horse=exported.horse,
            )

    row_count_valid = len(relevant_ui_keys) <= len(excel_horses) <= len(ui_by_key)
    report.checks.append(
        ValidationCheck(
            name="Summary Excel horse row count",
            passed=row_count_valid,
            expected=f"{len(relevant_ui_keys)} to {len(ui_by_key)}",
            actual=str(len(excel_horses)),
            detail=(
                ""
                if row_count_valid
                else "No-charge UI horses may be omitted from the export."
            ),
        )
    )

    ui_totals = {
        "Daily Fees": Decimal("0.00"),
        "Incidentals": Decimal("0.00"),
        "Total Cost": Decimal("0.00"),
        "GST": Decimal("0.00"),
        "Gross Amount": Decimal("0.00"),
    }
    excel_totals = dict(ui_totals)
    field_pairs = (
        ("Daily Fees", "daily_fees", "daily_fees"),
        ("Incidentals", "incidentals", "incidentals"),
        ("Total Cost", "subtotal", "total_cost"),
        ("GST", "gst", "gst"),
        ("Gross Amount", "total", "gross_amount"),
    )

    for key in sorted(relevant_ui_keys & excel_by_key.keys()):
        ui = ui_by_key[key]
        excel = excel_by_key[key]
        ui_amounts = {
            "daily_fees": ui.daily_fees,
            "incidentals": ui.incidentals,
            "subtotal": ui.subtotal,
            "gst": ui.gst,
            "total": ui.total,
        }
        excel_amounts = {
            "daily_fees": excel.daily_fees,
            "incidentals": excel.incidentals,
            "total_cost": excel.total_cost,
            "gst": excel.gst,
            "gross_amount": excel.gross_amount,
        }
        for label, ui_field, excel_field in field_pairs:
            ui_value = ui_amounts[ui_field]
            excel_value = excel_amounts[excel_field]
            _check(
                report,
                f"{label} matches Summary Excel",
                excel_value,
                ui_value,
                horse=ui.horse,
            )
            ui_totals[label] += ui_value
            excel_totals[label] += excel_value

        _check(
            report,
            "UI Total Cost = Daily Fees + Incidentals",
            ui.daily_fees + ui.incidentals,
            ui.subtotal,
            horse=ui.horse,
        )
        _check(
            report,
            "UI Gross Amount = Total Cost + GST",
            ui.subtotal + ui.gst,
            ui.total,
            horse=ui.horse,
        )
        _check(
            report,
            "Excel Total Cost = Daily Fees + Incidentals",
            excel.daily_fees + excel.incidentals,
            excel.total_cost,
            horse=excel.horse,
        )
        _check(
            report,
            "Excel Gross Amount = Total Cost + GST",
            excel.total_cost + excel.gst,
            excel.gross_amount,
            horse=excel.horse,
        )

    for label in ui_totals:
        _check(
            report,
            f"All-horse {label} aggregate",
            excel_totals[label],
            ui_totals[label],
            detail="UI all-horse total compared with the sum of Summary Excel horse rows.",
        )
    return report


def _check(
    report: SummaryValidation,
    name: str,
    expected: object,
    actual: object,
    *,
    horse: str = "",
    detail: str = "",
    force_fail: bool = False,
) -> None:
    numeric = isinstance(expected, (Decimal, int, float)) and not isinstance(
        expected, bool
    ) and isinstance(actual, (Decimal, int, float)) and not isinstance(actual, bool)
    kind = (
        "number"
        if isinstance(expected, int)
        and not isinstance(expected, bool)
        and isinstance(actual, int)
        and not isinstance(actual, bool)
        else "amount"
    )
    comparison = compare_values(
        expected,
        actual,
        kind=kind if numeric else "text",
        allow_zero_missing=numeric,
        tolerance=CURRENCY_TOLERANCE,
    )
    detail_text = detail
    if not comparison.equal:
        detail_text = (
            f"{detail}; {comparison.reason}" if detail else comparison.reason
        )
    report.checks.append(
        ValidationCheck(
            name=name,
            passed=comparison.equal and not force_fail,
            expected=str(expected),
            actual=str(actual),
            horse=horse,
            detail=detail_text,
        )
    )
