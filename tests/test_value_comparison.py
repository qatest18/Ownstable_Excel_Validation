"""Regression tests for shared UI/export value normalization."""

from datetime import date
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook

from pages.owner_statement_page import HorseStatement
from utils.excel_validator import _approx_equal
from utils.invoice_ui_excel_comparator import (
    ScenarioResult,
    _compare_values,
    _values_equal,
    compare_ui_to_excel as compare_invoice_ui_to_excel,
)
from utils.part_b_comparator import (
    _dates_equal,
    _money_equal,
    _text_equal,
    compare_provider_ui_to_excel,
)
from utils.owner_statement_summary_validator import (
    read_summary_excel,
    validate_summary_against_ui,
)
from utils.excel_validator import ProviderSummary
from utils.ui_comparator import compare_ui_to_excel as compare_provider_totals
from utils.value_comparison import (
    amount_multisets_match,
    compare_values,
    is_missing,
    parse_decimal,
    zero_matches_missing,
)

MISSING_VALUES = [
    None,
    "null",
    "undefined",
    "",
    "   ",
    "-",
    "N/A",
    "NA",
    "N.A.",
    "Not Available",
    "Not Applicable",
]
ZERO_VALUES = [
    0,
    0.0,
    Decimal("0.00"),
    "0",
    "0.00",
    "$0",
    "$0.00",
    "$ 0.00",
    "(0.00)",
]


@pytest.mark.parametrize(("left", "right"), [
    (left, right) for left in MISSING_VALUES for right in MISSING_VALUES
])
def test_approved_missing_representations_are_equivalent(left, right) -> None:
    assert is_missing(left)
    assert is_missing(right)
    assert compare_values(left, right).equal


@pytest.mark.parametrize(("zero", "missing"), [
    (zero, missing) for zero in ZERO_VALUES for missing in MISSING_VALUES
])
def test_zero_and_missing_are_equivalent_for_amounts(zero, missing) -> None:
    assert compare_values(
        zero, missing, kind="amount", allow_zero_missing=True
    ).equal
    assert compare_values(
        missing, zero, kind="amount", allow_zero_missing=True
    ).equal


@pytest.mark.parametrize("missing", MISSING_VALUES)
def test_default_numeric_comparison_matches_zero_to_missing(missing) -> None:
    assert zero_matches_missing(0, missing)
    assert zero_matches_missing(missing, "0")
    assert compare_values("0", missing, kind="amount").equal
    assert compare_values(missing, 0, kind="number").equal


def test_global_zero_missing_comparison_does_not_hide_nonzero_values() -> None:
    assert not zero_matches_missing("1.00", "")
    assert not compare_values("1.00", "", kind="amount").equal


@pytest.mark.parametrize(("left", "right"), [
    (left, right) for left in ZERO_VALUES for right in ZERO_VALUES
])
def test_formatted_zero_amounts_are_equivalent(left, right) -> None:
    assert compare_values(left, right, kind="amount").equal


@pytest.mark.parametrize(
    ("left", "right"),
    [
        ("$1,234.50", Decimal("1234.50")),
        ("(25.00)", Decimal("-25.00")),
        ("10.01", "10.02"),
    ],
)
def test_matching_nonzero_currency_values_use_decimal_tolerance(left, right) -> None:
    assert compare_values(
        left, right, kind="amount", tolerance=Decimal("0.02")
    ).equal


@pytest.mark.parametrize(
    ("left", "right"),
    [
        ("100.00", "0.00"),
        ("100.00", ""),
        ("", "100.00"),
        ("-1.00", "1.00"),
        ("$1.00", "N/A"),
    ],
)
def test_nonzero_amount_mismatches_fail(left, right) -> None:
    assert not compare_values(
        left, right, kind="amount", allow_zero_missing=True
    ).equal


def test_boolean_false_is_not_missing_or_zero() -> None:
    assert not is_missing(False)
    assert not compare_values(
        False, None, kind="amount", allow_zero_missing=True
    ).equal
    assert not compare_values(False, "", kind="text").equal
    assert _values_equal("Paid", "False", "False")
    assert not _values_equal("Paid", "False", "")
    assert _text_equal(False, "False")
    assert not _text_equal(False, "")


def test_dates_normalize_formats_but_do_not_match_missing_values() -> None:
    assert compare_values(
        date(2026, 10, 1), "01 Oct 2026", kind="date"
    ).equal
    assert _dates_equal("01-Oct-2026", "2026-10-02")
    assert not _dates_equal("01-Oct-2026", "N/A")
    assert not _dates_equal("01-Oct-2026", "03-Oct-2026")


def test_project_comparators_share_zero_missing_amount_rules() -> None:
    assert _values_equal("Daily Fees", "$0.00", "N/A")
    assert _values_equal("Total Cost", "", "$0")
    assert _money_equal("-", "$0.00")
    assert _money_equal("Not Applicable", "0.00")
    assert _approx_equal(None, 0)
    assert _approx_equal(Decimal("0.00"), None)
    assert not _values_equal("Gross Amount", "100.00", "0")
    assert not _money_equal("100.00", "")
    assert not _approx_equal(100, None)


def test_invoice_mismatch_reports_record_field_export_and_reason() -> None:
    comparison = _compare_values("Gross Amount", "100.00", "90.00")
    assert not comparison.equal
    result = ScenarioResult("Managed + Owner")
    result.add_mismatch(
        "Invoice 42",
        "gross amount",
        "100.00",
        "90.00",
        reason=comparison.reason,
    )
    message = result.mismatches[0].message()
    assert "Invoice 42" in message
    assert "gross amount" in message
    assert "[Excel]" in message
    assert "UI: 100.00" in message
    assert "Excel: 90.00" in message
    assert "differ" in message


def test_pdf_amount_collections_ignore_only_zero_missing_variants() -> None:
    assert amount_multisets_match(
        [Decimal("0.00"), Decimal("100.00")], [Decimal("100.01")]
    ).equal
    assert not amount_multisets_match(
        [Decimal("100.00")], [Decimal("101.00")]
    ).equal
    assert not amount_multisets_match(
        [Decimal("100.00")], [Decimal("100.00"), Decimal("2.00")]
    ).equal


def test_invoice_export_comparison_handles_zero_missing_dates_and_false(
    tmp_path: Path,
) -> None:
    path = tmp_path / "invoice.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        ["Invoice ID", "Date of Service", "Gross Amount", "Paid", "Description"]
    )
    worksheet.append(
        [1, datetime(2026, 10, 1), None, False, "N/A"]
    )
    workbook.save(path)
    ui_rows = [
        {
            "invoice id": "1",
            "date of service": "01 Oct 2026",
            "gross amount": "-",
            "paid": False,
            "description": "null",
        }
    ]

    result = compare_invoice_ui_to_excel(
        scenario="Managed",
        ui_headers=[
            "Invoice ID",
            "Date of Service",
            "Gross Amount",
            "Paid",
            "Description",
        ],
        ui_rows=ui_rows,
        excel_path=path,
        key_column="Invoice ID",
    )

    assert result.passed
    assert not result.mismatches


def test_invoice_comparison_reports_every_nonzero_record_mismatch(
    tmp_path: Path,
) -> None:
    path = tmp_path / "invoices.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(["Invoice ID", "Gross Amount", "Description"])
    worksheet.append([1, 25, "First"])
    worksheet.append([2, 50, "Second"])
    workbook.save(path)

    result = compare_invoice_ui_to_excel(
        scenario="Managed",
        ui_headers=["Invoice ID", "Gross Amount", "Description"],
        ui_rows=[
            {"invoice id": "1", "gross amount": "$0.00", "description": "First"},
            {"invoice id": "2", "gross amount": "", "description": "Second"},
        ],
        excel_path=path,
        key_column="Invoice ID",
    )

    assert not result.passed
    assert len(result.mismatches) == 2
    assert {m.row_key for m in result.mismatches} == {"1", "2"}
    assert all("Excel" in m.message() for m in result.mismatches)
    assert {m.field for m in result.mismatches} == {"gross amount"}
    assert any("differ beyond tolerance" in m.message() for m in result.mismatches)
    assert any("one value is missing" in m.message() for m in result.mismatches)


def test_part_b_record_comparison_accepts_zero_and_missing(
    monkeypatch, tmp_path: Path
) -> None:
    excel_rows = {
        "42": {
            "invoice_id": "42",
            "horse": "Test Horse",
            "client": "Test Client",
            "date_of_service": "2026-10-01",
            "due_date": "2026-11-01",
            "description": "Training",
            "gross_amount": "N/A",
            "payable": "$0.00",
            "paid": "FALSE",
        }
    }
    monkeypatch.setattr(
        "utils.part_b_comparator.read_provider_rows_from_excel",
        lambda _path, _provider: excel_rows,
    )

    result = compare_provider_ui_to_excel(
        "Provider",
        [
            {
                "invoice_id": "42",
                "horse": "Test Horse",
                "client": "Test Client",
                "date_of_service": "01 Oct 2026",
                "due_date": "01 Nov 2026",
                "description": "Training",
                "gross_amount": "-",
                "payable": "N/A",
                "paid": "FALSE",
            }
        ],
        tmp_path / "unused.xlsx",
    )

    assert result.passed
    assert not result.mismatches


def test_part_b_reports_nonzero_mismatch_with_record_and_reason(
    monkeypatch, tmp_path: Path
) -> None:
    excel_rows = {
        "42": {
            "invoice_id": "42",
            "horse": "Test Horse",
            "client": "Test Client",
            "date_of_service": "2026-10-01",
            "due_date": "2026-11-01",
            "description": "Training",
            "gross_amount": "$125.00",
            "payable": "$0.00",
            "paid": "FALSE",
        }
    }
    monkeypatch.setattr(
        "utils.part_b_comparator.read_provider_rows_from_excel",
        lambda _path, _provider: excel_rows,
    )
    result = compare_provider_ui_to_excel(
        "Provider",
        [
            {
                "invoice_id": "42",
                "horse": "Test Horse",
                "client": "Test Client",
                "date_of_service": "2026-10-01",
                "due_date": "2026-11-01",
                "description": "Training",
                "gross_amount": "0.00",
                "payable": "0",
                "paid": "FALSE",
            }
        ],
        tmp_path / "unused.xlsx",
    )

    assert not result.passed
    mismatch = result.mismatches[0]
    assert mismatch.invoice_id == "42"
    assert mismatch.field == "Gross Amount"
    assert "Excel" in mismatch.message()
    assert "differ" in mismatch.message()


def test_provider_totals_comparison_allows_only_zero_missing(
    monkeypatch, tmp_path: Path
) -> None:
    summary = ProviderSummary(
        name="Provider",
        invoices_count=0,
        gross_total=0.0,
        payable_total=0.0,
    )
    monkeypatch.setattr(
        "utils.ui_comparator.get_summary_for_provider",
        lambda _path, _name: summary,
    )
    result = compare_provider_totals(
        "Provider",
        tmp_path / "unused.xlsx",
        {
            "invoices_count": None,
            "provider_invoice_amount": "-",
            "ownstable_invoice_amount": "$0",
            "net_amount": "N/A",
        },
    )

    assert result.passed
    assert not result.mismatches


@pytest.mark.parametrize("value", MISSING_VALUES)
def test_missing_numeric_cells_parse_as_zero(value) -> None:
    assert parse_decimal(value) is None


def _write_owner_summary(path: Path, second_daily_fees: object = 100) -> None:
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
    worksheet.append(
        [
            "Stable",
            "No Training Fees",
            "-",
            None,
            "N/A",
            "Not Applicable",
            "$0.00",
        ]
    )
    worksheet.append(
        [
            "Stable",
            "Training Fees",
            second_daily_fees,
            "N/A",
            second_daily_fees,
            10,
            Decimal(str(second_daily_fees)) + Decimal("10"),
        ]
    )
    workbook.save(path)


def test_owner_summary_missing_and_zero_amounts_pass_and_validate_all_fields(
    tmp_path: Path,
) -> None:
    path = tmp_path / "owner-summary.xlsx"
    _write_owner_summary(path)
    ui_horses = [
        HorseStatement(
            "No Training Fees",
            Decimal("0"),
            Decimal("0"),
            Decimal("0"),
            Decimal("0"),
            Decimal("0"),
        ),
        HorseStatement(
            "Training Fees",
            Decimal("100"),
            Decimal("0"),
            Decimal("100"),
            Decimal("10"),
            Decimal("110"),
        ),
    ]

    excel_horses = read_summary_excel(path)
    report = validate_summary_against_ui(ui_horses, excel_horses)

    assert report.passed
    assert len(
        [
            check
            for check in report.checks
            if check.horse == "No Training Fees"
            and check.name.endswith("matches Summary Excel")
        ]
    ) == 5


def test_owner_summary_nonzero_mismatch_fails_without_stopping_later_checks(
    tmp_path: Path,
) -> None:
    path = tmp_path / "owner-summary-mismatch.xlsx"
    _write_owner_summary(path, second_daily_fees=125)
    ui_horses = [
        HorseStatement(
            "No Training Fees",
            Decimal("0"),
            Decimal("0"),
            Decimal("0"),
            Decimal("0"),
            Decimal("0"),
        ),
        HorseStatement(
            "Training Fees",
            Decimal("100"),
            Decimal("0"),
            Decimal("100"),
            Decimal("10"),
            Decimal("110"),
        ),
    ]

    report = validate_summary_against_ui(ui_horses, read_summary_excel(path))
    failures = [check for check in report.checks if not check.passed]

    assert not report.passed
    assert any(
        check.horse == "Training Fees"
        and check.name == "Daily Fees matches Summary Excel"
        for check in failures
    )
    assert any(
        check.horse == "Training Fees"
        and check.name == "GST matches Summary Excel"
        for check in report.checks
    )
