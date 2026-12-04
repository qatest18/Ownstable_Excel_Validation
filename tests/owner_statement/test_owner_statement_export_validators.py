"""Offline tests for owner statement export validation and ZIP handling."""

from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile

import pytest
from openpyxl import Workbook

from pages.owner_statement_page import HorseStatement, OwnerStatementPage
import utils.owner_statement_export_validator as owner_export_validator
from utils.owner_statement_export_validator import (
    validate_detailed_excel,
    validate_detailed_pdf,
    validate_per_horse_pdfs,
    validate_pivot_excel,
    validate_summary_pdf,
)
from utils.owner_statement_summary_validator import (
    read_summary_excel,
    validate_summary_against_ui,
)


@pytest.fixture
def one_horse() -> HorseStatement:
    return HorseStatement(
        horse="Test Horse",
        daily_fees=Decimal("100.00"),
        incidentals=Decimal("5.00"),
        subtotal=Decimal("105.00"),
        gst=Decimal("10.00"),
        total=Decimal("115.00"),
    )


def test_detailed_excel_checks_line_and_horse_totals(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "detailed.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Trainer Organisation",
            "Horse Name",
            "Service Date",
            "Invoice #",
            "Categories",
            "Description",
            "Cost Amount",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append(
        ["Stable", "Test Horse", "2026-10-01", "INV-1", "Daily Fees",
         "Monthly fees", 105, 10, 115]
    )
    worksheet.append(
        ["Stable", "Test Horse", None, None, None, "Sub-Total", 105, 10, 115]
    )
    workbook.save(path)

    report = validate_detailed_excel(path, [one_horse])

    assert report.passed


def test_detailed_excel_fails_on_line_arithmetic_mismatch(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "detailed.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Trainer Organisation",
            "Horse Name",
            "Service Date",
            "Invoice #",
            "Categories",
            "Description",
            "Cost Amount",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append(
        ["Stable", "Test Horse", "2026-10-01", "INV-1", "Daily Fees",
         "Monthly fees", 105, 10, 116]
    )
    worksheet.append(
        ["Stable", "Test Horse", None, None, None, "Sub-Total", 105, 10, 115]
    )
    workbook.save(path)

    report = validate_detailed_excel(path, [one_horse])

    assert not report.passed
    assert any(
        check.name == "Detailed Excel line Gross Amount = Cost Amount + GST"
        and not check.passed
        for check in report.checks
    )


def test_detailed_excel_accepts_missing_zero_amount_cells(
    tmp_path: Path,
) -> None:
    path = tmp_path / "detailed-zero.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Trainer Organisation",
            "Horse Name",
            "Service Date",
            "Invoice #",
            "Categories",
            "Description",
            "Cost Amount",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append(
        ["Stable", "No Fees", "2026-10-01", "INV-0", "Daily Fees",
         "No charge", None, "-", "N/A"]
    )
    worksheet.append(
        ["Stable", "No Fees", None, None, None, "Sub-Total", None, None, None]
    )
    workbook.save(path)
    ui_horse = HorseStatement(
        "No Fees",
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
    )

    report = validate_detailed_excel(path, [ui_horse])

    assert report.passed


def test_detailed_excel_allows_no_charge_horse_to_be_omitted(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "detailed.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Trainer Organisation",
            "Horse Name",
            "Service Date",
            "Invoice #",
            "Categories",
            "Description",
            "Cost Amount",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append(
        [
            "Stable",
            "Duloc",
            None,
            None,
            None,
            "No invoices or charges have been issued for this horse during this period.",
            0,
            0,
            0,
        ]
    )
    worksheet.append(
        ["Stable", "Duloc", None, None, None, "Duloc Total", 0, 0, 0]
    )
    worksheet.append(
        ["Stable", one_horse.horse, "2026-10-01", "INV-1", "Daily Fees",
         "Monthly fees", 105, 10, 115]
    )
    worksheet.append(
        ["Stable", one_horse.horse, None, None, None, "Sub-Total", 105, 10, 115]
    )
    workbook.save(path)
    no_charge_horse = HorseStatement(
        "Duloc",
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        has_relevant_data=False,
    )

    report = validate_detailed_excel(path, [no_charge_horse, one_horse])

    assert report.passed
    assert any(
        check.horse == "Duloc"
        and check.name == "Detailed Excel horse total row cost"
        and check.passed
        for check in report.checks
    )


def test_detailed_excel_fails_if_no_charge_horse_has_nonzero_export_data(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "detailed.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Trainer Organisation",
            "Horse Name",
            "Service Date",
            "Invoice #",
            "Categories",
            "Description",
            "Cost Amount",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append(
        ["Stable", "Duloc", "2026-10-01", "INV-0", "Daily Fees",
         "Unexpected charge", 50, 5, 55]
    )
    worksheet.append(
        ["Stable", "Duloc", None, None, None, "Sub-Total", 50, 5, 55]
    )
    worksheet.append(
        ["Stable", one_horse.horse, "2026-10-01", "INV-1", "Daily Fees",
         "Monthly fees", 105, 10, 115]
    )
    worksheet.append(
        ["Stable", one_horse.horse, None, None, None, "Sub-Total", 105, 10, 115]
    )
    workbook.save(path)
    no_charge_horse = HorseStatement(
        "Duloc", *(Decimal("0"),) * 5, has_relevant_data=False
    )

    report = validate_detailed_excel(path, [no_charge_horse, one_horse])

    assert not report.passed
    assert any(
        check.horse == "Duloc"
        and not check.passed
        and check.name == "Detailed Excel horse total row cost"
        for check in report.checks
    )


def test_summary_pdf_accepts_missing_zero_amounts_for_no_charge_horse(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, one_horse: HorseStatement
) -> None:
    no_charge_horse = HorseStatement(
        "Duloc", *(Decimal("0"),) * 5, has_relevant_data=False
    )
    path = tmp_path / "summary.pdf"
    path.touch()
    monkeypatch.setattr(
        owner_export_validator,
        "_read_pdf",
        lambda _path: [
            "Test Horse $105.00 $10.00 $115.00",
            "Sub-Total $105.00 GST $10.00 Total AUD $115.00",
        ],
    )

    report = validate_summary_pdf(path, [no_charge_horse, one_horse])

    assert report.passed


@pytest.mark.parametrize("totals_inline", [False, True])
def test_summary_pdf_separates_horses_from_totals_across_all_pages(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    one_horse: HorseStatement,
    totals_inline: bool,
) -> None:
    second_horse = HorseStatement(
        "Toccata",
        Decimal("50.00"),
        Decimal("0.00"),
        Decimal("50.00"),
        Decimal("5.00"),
        Decimal("55.00"),
    )
    path = tmp_path / "summary.pdf"
    path.touch()
    totals_page = "Toccata $50.00 $5.00 $55.00"
    if totals_inline:
        totals_page += " Sub-Total $155.00 GST $15.00 Total AUD $170.00"
    else:
        totals_page += (
            "\nSub-Total $155.00\nGST $15.00\nTotal AUD $170.00"
        )
    monkeypatch.setattr(
        owner_export_validator,
        "_read_pdf",
        lambda _path: [
            "Test Horse $105.00 $10.00 $115.00",
            totals_page,
        ],
    )

    report = validate_summary_pdf(path, [one_horse, second_horse])

    assert report.passed
    horse_amounts = next(
        check
        for check in report.checks
        if check.name == "Summary PDF per-horse financial values [PDF]"
    )
    assert "55.00 x 1" in horse_amounts.expected
    assert "170.00" not in horse_amounts.actual
    totals = next(
        check
        for check in report.checks
        if check.name == "Summary PDF all-horse totals [PDF]"
    )
    assert totals.actual == "15.00 x 1, 155.00 x 1, 170.00 x 1"


def test_summary_excel_allows_no_charge_horse_to_be_omitted(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "summary.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Trainer Organisation",
            "Horse Name",
            "Daily Fees",
            "Incidentals",
            "Total Cost",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append(["Stable", one_horse.horse, 100, 5, 105, 10, 115])
    workbook.save(path)
    no_charge_horse = HorseStatement(
        "Duloc", *(Decimal("0"),) * 5, has_relevant_data=False
    )

    report = validate_summary_against_ui(
        [no_charge_horse, one_horse], read_summary_excel(path)
    )

    assert report.passed


def test_summary_excel_fails_nonzero_amount_for_no_charge_horse(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "summary.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Trainer Organisation",
            "Horse Name",
            "Daily Fees",
            "Incidentals",
            "Total Cost",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append(["Stable", "Duloc", 50, 0, 50, 5, 55])
    worksheet.append(["Stable", one_horse.horse, 100, 5, 105, 10, 115])
    workbook.save(path)
    no_charge_horse = HorseStatement(
        "Duloc", *(Decimal("0"),) * 5, has_relevant_data=False
    )

    report = validate_summary_against_ui(
        [no_charge_horse, one_horse], read_summary_excel(path)
    )

    assert not report.passed
    assert any(
        check.horse == "Duloc"
        and check.name == "Daily Fees for no-charge horse is zero"
        and not check.passed
        for check in report.checks
    )


def test_detailed_pdf_accepts_missing_no_charge_section_and_validates_other_horse(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, one_horse: HorseStatement
) -> None:
    no_charge_horse = HorseStatement(
        "Duloc", *(Decimal("0"),) * 5, has_relevant_data=False
    )
    path = tmp_path / "detailed.pdf"
    path.touch()
    monkeypatch.setattr(
        owner_export_validator,
        "_read_pdf",
        lambda _path: [
            (
                "Test Horse $105.00 $10.00 $115.00 "
                "$105.00 $10.00 $115.00"
            ),
            (
                "Test Horse\nSub-Total $105.00\nGST $10.00\n"
                "Total AUD $115.00"
            ),
        ],
    )

    report = validate_detailed_pdf(path, [no_charge_horse, one_horse])

    assert report.passed
    assert any(
        check.horse == "Duloc"
        and check.expected == "NOT APPLICABLE (no relevant UI data)"
        for check in report.checks
    )


def test_pivot_excel_checks_horse_and_grand_totals(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "pivot.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Pivot Summary"
    worksheet.append(["Pivot summary"])
    worksheet.append([None])
    worksheet.append(
        [
            "Row Labels",
            "Invoice #",
            "Categories",
            "Description",
            "Sum of Cost Amount",
            "Sum of GST",
            "Sum of Gross Amount",
        ]
    )
    worksheet.append(["Test Horse Total", None, None, None, 105, 10, 115])
    worksheet.append(["Grand Total", None, None, None, 105, 10, 115])
    workbook.save(path)

    report = validate_pivot_excel(path, [one_horse])

    assert report.passed


def test_pivot_excel_allows_no_charge_horse_to_be_omitted(
    tmp_path: Path, one_horse: HorseStatement
) -> None:
    path = tmp_path / "pivot.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Pivot Summary"
    worksheet.append(["Pivot summary"])
    worksheet.append([None])
    worksheet.append(
        [
            "Row Labels",
            "Invoice #",
            "Categories",
            "Description",
            "Sum of Cost Amount",
            "Sum of GST",
            "Sum of Gross Amount",
        ]
    )
    worksheet.append(["Test Horse Total", None, None, None, 105, 10, 115])
    worksheet.append(["Grand Total", None, None, None, 105, 10, 115])
    workbook.save(path)
    no_charge_horse = HorseStatement(
        "Duloc", *(Decimal("0"),) * 5, has_relevant_data=False
    )

    report = validate_pivot_excel(path, [no_charge_horse, one_horse])

    assert report.passed
    assert any(
        check.horse == "Duloc"
        and check.expected == "NOT APPLICABLE (no relevant UI data)"
        for check in report.checks
    )


def test_per_horse_zip_extracts_all_pdf_payloads(tmp_path: Path) -> None:
    archive_path = tmp_path / "horses.zip"
    with ZipFile(archive_path, "w") as archive:
        archive.writestr("reports/horse_one.pdf", b"%PDF-1.4 horse one")
        archive.writestr("reports/horse_two.pdf", b"%PDF-1.4 horse two")

    paths = OwnerStatementPage._extract_zip_payload(archive_path, tmp_path)

    assert len(paths) == 2
    assert all(path.is_file() and path.stat().st_size > 0 for path in paths)


def test_download_destinations_are_unique_and_keep_original_extension(
    tmp_path: Path,
) -> None:
    first = OwnerStatementPage._unique_download_path(
        tmp_path, "OwnerStatement-Detailed.xlsx"
    )
    second = OwnerStatementPage._unique_download_path(
        tmp_path, "OwnerStatement-Detailed.xlsx"
    )

    assert first != second
    assert first.parent == tmp_path
    assert first.suffix == ".xlsx"
    assert first.name.startswith("OwnerStatement-Detailed_")


def test_per_horse_pdf_skips_horse_without_ui_data_and_validates_other_horses(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, one_horse: HorseStatement
) -> None:
    no_data_horse = HorseStatement(
        "Duloc",
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        Decimal("0"),
        has_relevant_data=False,
    )
    pdf_path = tmp_path / "test-horse.pdf"
    pdf_path.touch()
    monkeypatch.setattr(
        owner_export_validator,
        "_read_pdf",
        lambda path: [
            "Test Horse",
            "Sub-Total $105.00",
            "GST $10.00",
            "Total AUD $115.00",
        ],
    )

    report = validate_per_horse_pdfs((pdf_path,), [no_data_horse, one_horse])

    assert report.passed
    no_data_check = next(check for check in report.checks if check.horse == "Duloc")
    assert no_data_check.expected == "NOT APPLICABLE (no relevant UI data)"
    assert no_data_check.actual == "no PDF"
    assert any(check.horse == "Test Horse" and check.passed for check in report.checks)


def test_per_horse_pdf_fails_when_ui_data_has_no_pdf(
    one_horse: HorseStatement,
) -> None:
    report = validate_per_horse_pdfs((), [one_horse])

    assert not report.passed
    assert any(
        check.name == "Horse has exactly one Per Horse PDF"
        and check.horse == one_horse.horse
        and not check.passed
        for check in report.checks
    )


def test_per_horse_pdf_passes_matching_ui_data(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, one_horse: HorseStatement
) -> None:
    pdf_path = tmp_path / "test-horse.pdf"
    pdf_path.touch()
    monkeypatch.setattr(
        owner_export_validator,
        "_read_pdf",
        lambda path: [
            "Test Horse",
            "Sub-Total $105.00",
            "GST $10.00",
            "Total AUD $115.00",
        ],
    )

    report = validate_per_horse_pdfs((pdf_path,), [one_horse])

    assert report.passed


def test_per_horse_pdf_accepts_missing_zero_amount_labels(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    zero_horse = HorseStatement(
        "Zero Horse", *(Decimal("0"),) * 5
    )
    pdf_path = tmp_path / "zero-horse.pdf"
    pdf_path.touch()
    monkeypatch.setattr(
        owner_export_validator,
        "_read_pdf",
        lambda path: [
            "Zero Horse",
            "Sub-Total -",
            "GST N/A",
            "Total AUD",
        ],
    )

    report = validate_per_horse_pdfs((pdf_path,), [zero_horse])

    assert report.passed
    assert len(
        [check for check in report.checks if check.name.endswith("[PDF]")]
    ) == 3


def test_per_horse_pdf_fails_when_exported_data_mismatches_ui(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, one_horse: HorseStatement
) -> None:
    pdf_path = tmp_path / "test-horse.pdf"
    pdf_path.touch()
    monkeypatch.setattr(
        owner_export_validator,
        "_read_pdf",
        lambda path: [
            "Test Horse",
            "Sub-Total $105.00",
            "GST $12.00",
            "Total AUD $117.00",
        ],
    )

    report = validate_per_horse_pdfs((pdf_path,), [one_horse])

    assert not report.passed
    assert any(
        check.horse == "Test Horse"
        and check.name == "Per Horse PDF GST [PDF]"
        and not check.passed
        for check in report.checks
    )


def test_zip_extraction_rejects_unsafe_paths(tmp_path: Path) -> None:
    archive_path = tmp_path / "unsafe.zip"
    with ZipFile(archive_path, "w") as archive:
        archive.writestr("../escaped.pdf", b"%PDF-1.4")

    with pytest.raises(ValueError, match="unsafe file path"):
        OwnerStatementPage._extract_zip_payload(archive_path, tmp_path)


def test_zip_extraction_rejects_duplicate_report_paths(tmp_path: Path) -> None:
    archive_path = tmp_path / "duplicate.zip"
    with ZipFile(archive_path, "w") as archive:
        archive.writestr("horse.pdf", b"%PDF-1.4 first")
        with pytest.warns(UserWarning, match="Duplicate name"):
            archive.writestr("horse.pdf", b"%PDF-1.4 second")

    with pytest.raises(ValueError, match="duplicate report paths"):
        OwnerStatementPage._extract_zip_payload(archive_path, tmp_path)


@pytest.mark.parametrize("suffix", [".xlsx", ".pdf"])
def test_corrupt_export_is_rejected(tmp_path: Path, suffix: str) -> None:
    path = tmp_path / f"corrupt{suffix}"
    path.write_bytes(b"not a valid export")

    if suffix == ".xlsx":
        with pytest.raises(ValueError, match="unreadable or corrupted"):
            validate_detailed_excel(path, [])
    else:
        from utils.owner_statement_export_validator import _read_pdf

        with pytest.raises(ValueError, match="unreadable or corrupted"):
            _read_pdf(path)
