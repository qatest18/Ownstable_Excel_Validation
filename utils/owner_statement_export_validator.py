"""Validate owner statement PDF and Excel exports against Live UI totals."""

from __future__ import annotations

import re
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from pypdf import PdfReader
from pypdf.errors import PdfReadError

from pages.owner_statement_page import HorseStatement
from utils.owner_statement_summary_validator import (
    CURRENCY_TOLERANCE,
    SummaryValidation,
    ValidationCheck,
)
from utils.value_comparison import (
    amount_multisets_match,
    compare_values,
    parse_decimal,
)

CURRENCY_PATTERN = re.compile(
    r"(?<![\w.])(?:\$\s*)?(\(?-?\d[\d,]*\.\d{2}\)?)(?![\w.])"
)


def validate_summary_pdf(
    path: Path, ui_horses: list[HorseStatement]
) -> SummaryValidation:
    report = SummaryValidation()
    pages = _read_pdf(path)
    if len(pages) < 2:
        raise ValueError("Summary PDF is missing its separate totals page.")

    details = "\n".join(pages)
    horse_details = _summary_pdf_horse_text(pages, ui_horses)
    expected_names = sum(horse.has_relevant_data for horse in ui_horses)
    actual_names = sum(
        _contains_name(details, horse.horse) for horse in ui_horses
    )
    missing_relevant_names = [
        horse.horse
        for horse in ui_horses
        if horse.has_relevant_data and not _contains_name(details, horse.horse)
    ]
    report.checks.append(
        ValidationCheck(
            name="Summary PDF horse names",
            passed=not missing_relevant_names and actual_names <= len(ui_horses),
            expected=f"{expected_names} to {len(ui_horses)}",
            actual=str(actual_names),
            detail=(
                ""
                if not missing_relevant_names and actual_names <= len(ui_horses)
                else (
                    "Missing relevant UI horses: "
                    + ", ".join(missing_relevant_names)
                    if missing_relevant_names
                    else "Unexpected duplicate or unrecognized horse names."
                )
            ),
        )
    )
    expected_detail_amounts = Counter(
        _money(value)
        for horse in ui_horses
        for value in (horse.subtotal, horse.gst, horse.total)
    )
    _check_amount_collections(
        report,
        "Summary PDF per-horse financial values",
        expected_detail_amounts,
        _currency_values(horse_details),
    )

    expected_totals = Counter(
        _money(sum((getattr(horse, field) for horse in ui_horses), Decimal("0.00")))
        for field in ("subtotal", "gst", "total")
    )
    _check_amount_collections(
        report,
        "Summary PDF all-horse totals",
        expected_totals,
        _summary_pdf_totals(pages),
    )
    return report


def _summary_pdf_horse_text(
    pages: list[str], ui_horses: list[HorseStatement]
) -> str:
    horse_names = tuple(horse.horse for horse in ui_horses)
    totals_label = re.compile(r"\bSub-Total\b", re.IGNORECASE)
    collected_lines: list[str] = []

    for page in pages:
        in_horse_rows = False
        for line in page.splitlines():
            if any(_contains_name(line, name) for name in horse_names):
                in_horse_rows = True
            totals_start = totals_label.search(line)
            if totals_start:
                horse_values = line[: totals_start.start()]
                if in_horse_rows and horse_values.strip():
                    collected_lines.append(horse_values)
                break
            if in_horse_rows:
                collected_lines.append(line)

    return "\n".join(collected_lines)


def _summary_pdf_totals(pages: list[str]) -> Counter[Decimal]:
    label_pattern = re.compile(
        r"\b(?:Sub-Total|GST|Total AUD)\b", re.IGNORECASE
    )
    for page in reversed(pages):
        labels = list(label_pattern.finditer(page))
        total_labels = [
            match
            for match in labels
            if match.group().casefold() == "total aud"
        ]
        if not total_labels:
            continue

        total_label = total_labels[-1]
        subtotal_labels = [
            match
            for match in labels
            if match.group().casefold() == "sub-total"
            and match.start() < total_label.start()
        ]
        if subtotal_labels:
            block_start = subtotal_labels[-1].start()
        else:
            gst_labels = [
                match
                for match in labels
                if match.group().casefold() == "gst"
                and match.start() < total_label.start()
            ]
            block_start = gst_labels[-1].start() if gst_labels else total_label.start()

        block = page[block_start:]
        block_labels = list(label_pattern.finditer(block))
        totals: Counter[Decimal] = Counter()
        for index, label in enumerate(block_labels):
            end = (
                block_labels[index + 1].start()
                if index + 1 < len(block_labels)
                else len(block)
            )
            values = _currency_values(block[label.end() : end])
            if values:
                totals[list(values.elements())[0]] += 1
        return totals

    return Counter()


def validate_detailed_pdf(
    path: Path, ui_horses: list[HorseStatement]
) -> SummaryValidation:
    report = SummaryValidation()
    pages = _read_pdf(path)
    summary_page = pages[0]
    for horse in ui_horses:
        matching_pages = [
            page for page in pages[1:] if _contains_name(page, horse.horse)
        ]
        if not horse.has_relevant_data and not matching_pages:
            report.checks.append(
                ValidationCheck(
                    name="Detailed PDF validation",
                    passed=True,
                    expected="NOT APPLICABLE (no relevant UI data)",
                    actual="no horse section",
                    horse=horse.horse,
                )
            )
            continue
        _check(
            report,
            "Horse appears in Detailed PDF",
            "present",
            "present" if matching_pages else "missing",
            horse=horse.horse,
        )
        for label, amount in (
            ("Sub-Total", horse.subtotal),
            ("GST", horse.gst),
            ("Total AUD", horse.total),
        ):
            exported_amount = _find_labeled_amount(matching_pages, label)
            _check_amount(
                report,
                f"Detailed PDF {label}",
                amount,
                exported_amount,
                horse=horse.horse,
                export_format="PDF",
            )

    expected_summary_amounts = Counter(
        _money(value)
        for horse in ui_horses
        for value in (horse.subtotal, horse.gst, horse.total)
    )
    expected_summary_amounts.update(
        _money(
            sum((getattr(horse, field) for horse in ui_horses), Decimal("0.00"))
        )
        for field in ("subtotal", "gst", "total")
    )
    _check_amount_collections(
        report,
        "Detailed PDF summary table and grand totals",
        expected_summary_amounts,
        _currency_values(summary_page),
        detail="The first-page summary lists each horse and the three all-horse totals.",
    )
    return report


def validate_per_horse_pdfs(
    paths: tuple[Path, ...], ui_horses: list[HorseStatement]
) -> SummaryValidation:
    report = SummaryValidation()
    pdf_paths = tuple(path for path in paths if path.suffix.lower() == ".pdf")
    ui_by_key = {_normalize(horse.horse): horse for horse in ui_horses}
    pdf_counts: Counter[str] = Counter()

    for path in pdf_paths:
        pages = _read_pdf(path)
        text = "\n".join(pages)
        matches = [
            horse for horse in ui_horses if _contains_name(text, horse.horse)
        ]
        _check(
            report,
            "Exactly one matching horse per PDF",
            1,
            len(matches),
            detail=path.name,
        )
        if len(matches) != 1:
            continue
        horse = matches[0]
        key = _normalize(horse.horse)
        pdf_counts[key] += 1
        if not horse.has_relevant_data:
            continue
        for label, amount in (
            ("Sub-Total", horse.subtotal),
            ("GST", horse.gst),
            ("Total AUD", horse.total),
        ):
            exported_amount = _find_labeled_amount(pages, label)
            _check_amount(
                report,
                f"Per Horse PDF {label}",
                amount,
                exported_amount,
                horse=horse.horse,
                export_format="PDF",
            )

    for key, horse in ui_by_key.items():
        count = pdf_counts[key]
        if not horse.has_relevant_data:
            report.checks.append(
                ValidationCheck(
                    name="Per Horse PDF validation",
                    passed=count == 0,
                    expected="NOT APPLICABLE (no relevant UI data)",
                    actual="no PDF" if count == 0 else f"{count} PDF(s)",
                    horse=horse.horse,
                    detail=(
                        ""
                        if count == 0
                        else "A PDF exists although the UI has no relevant data."
                    ),
                )
            )
            continue
        _check(
            report,
            "Horse has exactly one Per Horse PDF",
            1,
            count,
            horse=horse.horse,
            force_fail=count != 1,
        )
    return report


def validate_detailed_excel(
    path: Path, ui_horses: list[HorseStatement]
) -> SummaryValidation:
    report = SummaryValidation()
    workbook = _read_workbook(path, "Detailed Excel")
    try:
        worksheet = workbook.worksheets[0]
        header_row, columns = _find_columns(
            worksheet,
            {
                "horse name",
                "service date",
                "invoice #",
                "categories",
                "description",
                "cost amount",
                "gst",
                "gross amount",
            },
            "Detailed Excel",
        )
        detail_totals: dict[str, dict[str, Decimal]] = defaultdict(
            lambda: {
                "cost": Decimal("0.00"),
                "gst": Decimal("0.00"),
                "gross": Decimal("0.00"),
            }
        )
        subtotal_rows: dict[str, dict[str, Decimal]] = {}
        horse_names: dict[str, str] = {}
        ui_by_key = {_normalize(horse.horse): horse for horse in ui_horses}
        detail_count = 0

        for row_number, row in enumerate(
            worksheet.iter_rows(min_row=header_row + 1, values_only=True),
            start=header_row + 1,
        ):
            values = {
                name: row[column - 1] if column <= len(row) else None
                for name, column in columns.items()
            }
            if all(value is None or not str(value).strip() for value in values.values()):
                continue
            horse_value = values["horse name"]
            if horse_value is None or not str(horse_value).strip():
                _check(
                    report,
                    "Detailed Excel horse identifier",
                    "present",
                    "missing",
                    force_fail=True,
                    detail=f"row {row_number}",
                )
                continue
            horse = " ".join(str(horse_value).split())
            key = _normalize(horse)
            horse_names[key] = horse
            amounts = {
                field: _to_decimal(values[column], row_number, column)
                for field, column in (
                    ("cost", "cost amount"),
                    ("gst", "gst"),
                    ("gross", "gross amount"),
                )
            }
            description = str(values["description"] or "").casefold()
            ui_horse = ui_by_key.get(key)
            if (
                ui_horse is not None
                and not ui_horse.has_relevant_data
                and "no invoices or charges have been issued" in description
                and all(amount == 0 for amount in amounts.values())
            ):
                continue
            if values["service date"] is None or not str(
                values["service date"]
            ).strip():
                if key in subtotal_rows:
                    _check(
                        report,
                        "Unique Detailed Excel horse total row",
                        "one",
                        "duplicate",
                        horse=horse,
                        force_fail=True,
                    )
                subtotal_rows[key] = amounts
                continue

            detail_count += 1
            for column in ("invoice #", "categories", "description"):
                if values[column] is None or not str(values[column]).strip():
                    _check(
                        report,
                        f"Detailed Excel {column} value",
                        "present",
                        "missing",
                        horse=horse,
                        force_fail=True,
                        detail=f"row {row_number}",
                    )
            _check(
                report,
                "Detailed Excel line Gross Amount = Cost Amount + GST",
                amounts["cost"] + amounts["gst"],
                amounts["gross"],
                horse=horse,
                detail=f"row {row_number}",
            )
            for field in ("cost", "gst", "gross"):
                detail_totals[key][field] += amounts[field]

        expected_horses_with_details = sum(
            horse.has_relevant_data for horse in ui_horses
        )
        report.checks.append(
            ValidationCheck(
                name="Detailed Excel detail row count",
                passed=detail_count > 0 or expected_horses_with_details == 0,
                expected=(
                    "more than zero"
                    if expected_horses_with_details
                    else "zero or more (all UI horses have no relevant data)"
                ),
                actual=str(detail_count),
            )
        )
        relevant_horses = [
            horse for horse in ui_horses if horse.has_relevant_data
        ]
        known_horse_keys = ui_by_key.keys()
        row_count_valid = (
            len(relevant_horses) <= len(subtotal_rows) <= len(ui_by_key)
            and len(relevant_horses) <= len(horse_names) <= len(ui_by_key)
            and not (subtotal_rows.keys() - known_horse_keys)
            and not (horse_names.keys() - known_horse_keys)
        )
        report.checks.append(
            ValidationCheck(
                name="Detailed Excel horse and total row counts",
                passed=row_count_valid,
                expected=(
                    f"{len(relevant_horses)} to {len(ui_by_key)} identified horses "
                    "and total rows"
                ),
                actual=f"{len(horse_names)} horses, {len(subtotal_rows)} total rows",
                detail=(
                    ""
                    if row_count_valid
                    else "Relevant horses must be present; no-charge horses may be omitted."
                ),
            )
        )
        for key, ui in ui_by_key.items():
            total_row = subtotal_rows.get(key)
            detail_sum = detail_totals.get(key)
            if (
                not ui.has_relevant_data
                and total_row is None
                and detail_sum is None
            ):
                report.checks.append(
                    ValidationCheck(
                        name="Detailed Excel validation",
                        passed=True,
                        expected="NOT APPLICABLE (no relevant UI data)",
                        actual="no horse rows",
                        horse=ui.horse,
                    )
                )
                continue
            if total_row is None:
                _check(
                    report,
                    "Detailed Excel horse total row",
                    "present" if ui.has_relevant_data else "zero or absent",
                    "missing",
                    horse=ui.horse,
                    force_fail=ui.has_relevant_data or detail_sum is not None,
                )
                if ui.has_relevant_data:
                    continue
                total_row = {
                    "cost": Decimal("0.00"),
                    "gst": Decimal("0.00"),
                    "gross": Decimal("0.00"),
                }
            if detail_sum is None:
                if ui.has_relevant_data:
                    report.checks.append(
                        ValidationCheck(
                            name="Detailed Excel horse detail rows",
                            passed=False,
                            expected="more than zero",
                            actual="0",
                            horse=ui.horse,
                        )
                    )
                    continue
                detail_sum = {
                    "cost": Decimal("0.00"),
                    "gst": Decimal("0.00"),
                    "gross": Decimal("0.00"),
                }
            for field, ui_value in (
                ("cost", ui.subtotal),
                ("gst", ui.gst),
                ("gross", ui.total),
            ):
                _check(
                    report,
                    f"Detailed Excel horse total row {field}",
                    ui_value,
                    total_row[field],
                    horse=ui.horse,
                )
                _check(
                    report,
                    f"Detailed Excel detail sum {field}",
                    ui_value,
                    detail_sum[field],
                    horse=ui.horse,
                )
                _check(
                    report,
                    f"Detailed Excel detail sum matches horse total row ({field})",
                    total_row[field],
                    detail_sum[field],
                    horse=ui.horse,
                )
            _check(
                report,
                "Detailed Excel total cost = daily fees + incidentals",
                ui.daily_fees + ui.incidentals,
                ui.subtotal,
                horse=ui.horse,
            )
    finally:
        workbook.close()
    return report


def validate_pivot_excel(
    path: Path, ui_horses: list[HorseStatement]
) -> SummaryValidation:
    report = SummaryValidation()
    workbook = _read_workbook(path, "Pivot Excel")
    try:
        worksheet = next(
            (
                sheet
                for sheet in workbook.worksheets
                if _normalize(sheet.title) == "pivot summary"
            ),
            None,
        )
        if worksheet is None:
            raise ValueError("Pivot Excel is missing the Pivot Summary worksheet.")
        header_row, columns = _find_columns(
            worksheet,
            {
                "row labels",
                "sum of cost amount",
                "sum of gst",
                "sum of gross amount",
            },
            "Pivot Summary",
        )
        horse_totals: dict[str, dict[str, Decimal]] = {}
        grand_total: dict[str, Decimal] | None = None
        for row_number, row in enumerate(
            worksheet.iter_rows(min_row=header_row + 1, values_only=True),
            start=header_row + 1,
        ):
            label_column = columns["row labels"]
            label_value = row[label_column - 1] if label_column <= len(row) else None
            if label_value is None or not str(label_value).strip():
                continue
            label = " ".join(str(label_value).split())
            normalized = _normalize(label)
            if normalized == "grand total":
                grand_total = {
                    field: _to_decimal(
                        row[column - 1] if column <= len(row) else None,
                        row_number, field
                    )
                    for field, column in (
                        ("cost", columns["sum of cost amount"]),
                        ("gst", columns["sum of gst"]),
                        ("gross", columns["sum of gross amount"]),
                    )
                }
                continue
            if not normalized.endswith(" total"):
                continue
            horse = label[: -len(" total")].strip()
            key = _normalize(horse)
            if key in horse_totals:
                _check(
                    report,
                    "Unique Pivot Excel horse total",
                    "one",
                    "duplicate",
                    horse=horse,
                    force_fail=True,
                )
                continue
            horse_totals[key] = {
                field: _to_decimal(
                    row[column - 1] if column <= len(row) else None,
                    row_number, field
                )
                for field, column in (
                    ("cost", columns["sum of cost amount"]),
                    ("gst", columns["sum of gst"]),
                    ("gross", columns["sum of gross amount"]),
                )
            }

        ui_by_key = {_normalize(horse.horse): horse for horse in ui_horses}
        expected_pivot_horses = sum(
            horse.has_relevant_data for horse in ui_by_key.values()
        )
        pivot_count_valid = (
            expected_pivot_horses
            <= len(horse_totals)
            <= len(ui_by_key)
            and not (horse_totals.keys() - ui_by_key.keys())
        )
        report.checks.append(
            ValidationCheck(
                name="Pivot Excel horse total count",
                passed=pivot_count_valid,
                expected=f"{expected_pivot_horses} to {len(ui_by_key)}",
                actual=str(len(horse_totals)),
                detail=(
                    ""
                    if pivot_count_valid
                    else "Relevant horses must be present; no-charge horses may be omitted."
                ),
            )
        )
        for key, ui in ui_by_key.items():
            values = horse_totals.get(key)
            if values is None:
                if not ui.has_relevant_data:
                    report.checks.append(
                        ValidationCheck(
                            name="Pivot Excel validation",
                            passed=True,
                            expected="NOT APPLICABLE (no relevant UI data)",
                            actual="no horse total row",
                            horse=ui.horse,
                        )
                    )
                    continue
                _check(
                    report,
                    "Horse has a Pivot Excel total",
                    "present",
                    "missing",
                    horse=ui.horse,
                    force_fail=True,
                )
                continue
            for field, ui_value in (
                ("cost", ui.subtotal),
                ("gst", ui.gst),
                ("gross", ui.total),
            ):
                _check(
                    report,
                    f"Pivot Excel horse {field}",
                    ui_value,
                    values[field],
                    horse=ui.horse,
                )

        if grand_total is None:
            _check(
                report,
                "Pivot Excel grand total row",
                "present",
                "missing",
                force_fail=True,
            )
        else:
            for field, ui_value in (
                ("cost", sum((horse.subtotal for horse in ui_horses), Decimal("0.00"))),
                ("gst", sum((horse.gst for horse in ui_horses), Decimal("0.00"))),
                ("gross", sum((horse.total for horse in ui_horses), Decimal("0.00"))),
            ):
                _check(
                    report,
                    f"Pivot Excel all-horse {field}",
                    ui_value,
                    grand_total[field],
                )
    finally:
        workbook.close()
    return report


def _read_pdf(path: Path) -> list[str]:
    if not path.is_file() or path.stat().st_size == 0:
        raise ValueError("PDF export is missing or empty.")
    if path.suffix.lower() != ".pdf":
        raise ValueError("Downloaded export is not a PDF.")
    try:
        reader = PdfReader(str(path))
        if reader.is_encrypted:
            raise ValueError("PDF export is encrypted and cannot be validated.")
        pages = [page.extract_text() or "" for page in reader.pages]
    except (OSError, PdfReadError) as exc:
        raise ValueError("PDF export is unreadable or corrupted.") from exc
    if not pages or not any(page.strip() for page in pages):
        raise ValueError("PDF export contains no readable text.")
    return pages


def _read_workbook(path: Path, label: str):
    if not path.is_file() or path.stat().st_size == 0:
        raise ValueError(f"{label} export is missing or empty.")
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError(f"{label} export is not an Excel workbook.")
    try:
        workbook = load_workbook(path, data_only=True, read_only=True)
    except (BadZipFile, InvalidFileException, OSError) as exc:
        raise ValueError(f"{label} export is unreadable or corrupted.") from exc
    if not workbook.worksheets:
        workbook.close()
        raise ValueError(f"{label} workbook contains no worksheets.")
    return workbook


def _find_columns(
    worksheet, required: set[str], label: str
) -> tuple[int, dict[str, int]]:
    for row_number, row in enumerate(
        worksheet.iter_rows(
            min_row=1, max_row=min(worksheet.max_row, 30), values_only=True
        ),
        start=1,
    ):
        columns = {
            re.sub(r"\s+", " ", str(value or ""))
            .strip()
            .casefold(): col
            for col, value in enumerate(row, start=1)
            if value is not None
        }
        if required.issubset(columns):
            return row_number, {name: columns[name] for name in required}
    raise ValueError(f"{label} is missing one or more required report columns.")


def _to_decimal(value: object, row: int, field: str) -> Decimal:
    try:
        amount = parse_decimal(value)
    except ValueError as exc:
        raise ValueError(f"Invalid numeric value at row {row}, {field}.") from exc
    if amount is None:
        return Decimal("0.00")
    return amount.quantize(Decimal("0.01"))


def _find_labeled_amount(pages: list[str], label: str) -> Decimal | None:
    label_pattern = re.compile(rf"\b{re.escape(label)}\b", re.IGNORECASE)
    financial_labels = re.compile(
        r"\b(?:Sub-Total|GST|Total AUD)\b", re.IGNORECASE
    )
    for page in reversed(pages):
        lines = page.splitlines()
        for index in range(len(lines) - 1, -1, -1):
            if not label_pattern.search(lines[index]):
                continue
            for candidate in lines[index : index + 3]:
                values = _currency_values(candidate)
                if values:
                    return list(values.elements())[-1]
                if candidate != lines[index] and financial_labels.search(candidate):
                    break
    return None


def _check_amount(
    report: SummaryValidation,
    name: str,
    expected: Decimal,
    actual: Decimal | None,
    *,
    horse: str = "",
    export_format: str,
) -> None:
    comparison = compare_values(
        expected,
        actual,
        kind="amount",
        allow_zero_missing=True,
        tolerance=CURRENCY_TOLERANCE,
    )
    report.checks.append(
        ValidationCheck(
            name=f"{name} [{export_format}]",
            passed=comparison.equal,
            expected=str(expected),
            actual="(missing)" if actual is None else str(actual),
            horse=horse,
            detail="" if comparison.equal else comparison.reason,
        )
    )


def _check_amount_collections(
    report: SummaryValidation,
    name: str,
    expected: Counter[Decimal],
    actual: Counter[Decimal],
    *,
    detail: str = "",
) -> None:
    comparison = amount_multisets_match(
        list(expected.elements()),
        list(actual.elements()),
        tolerance=CURRENCY_TOLERANCE,
    )
    report.checks.append(
        ValidationCheck(
            name=f"{name} [PDF]",
            passed=comparison.equal,
            expected=_format_counter(expected),
            actual=_format_counter(actual),
            detail=(
                f"{detail}; {comparison.reason}"
                if detail and not comparison.equal
                else comparison.reason if not comparison.equal else detail
            ),
        )
    )


def _currency_values(text: str) -> Counter[Decimal]:
    amounts: Counter[Decimal] = Counter()
    for match in CURRENCY_PATTERN.findall(text):
        value = match.replace(",", "")
        negative = value.startswith("(") and value.endswith(")")
        if negative:
            value = value[1:-1]
        amount = Decimal(value).quantize(Decimal("0.01"))
        amounts[-amount if negative else amount] += 1
    return amounts


def _contains_name(text: str, horse: str) -> bool:
    normalized_text = _normalize(text)
    normalized_name = _normalize(horse)
    if not normalized_name:
        return False
    return bool(
        re.search(
            rf"(?<!\w){re.escape(normalized_name)}(?!\w)",
            normalized_text,
            flags=re.IGNORECASE,
        )
    )


def _normalize(value: str) -> str:
    return " ".join(value.split()).casefold()


def _money(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.01"))


def _format_counter(values: Counter[Decimal]) -> str:
    return ", ".join(
        f"{amount:.2f} x {count}" for amount, count in sorted(values.items())
    ) or "(none)"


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
    if detail and not comparison.equal:
        detail = f"{detail}; {comparison.reason}"
    elif not comparison.equal:
        detail = comparison.reason
    report.checks.append(
        ValidationCheck(
            name=name,
            passed=comparison.equal and not force_fail,
            expected=str(expected),
            actual=str(actual),
            horse=horse,
            detail=detail,
        )
    )
