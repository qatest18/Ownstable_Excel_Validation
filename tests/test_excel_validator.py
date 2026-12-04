from openpyxl import Workbook

from utils.excel_validator import (
    ProviderSummary,
    resolve_items_sheet,
    validate_provider_sheet,
)


def test_resolve_items_sheet_matches_provider_name_with_whitespace_and_quotes() -> None:
    workbook = Workbook()
    workbook.active.title = "Provider"
    expected_sheet = " 'Provider - Items' "
    workbook.create_sheet(expected_sheet)

    assert (
        resolve_items_sheet(workbook, "Provider")
        == expected_sheet
    )


def test_resolve_items_sheet_normalizes_spacing_around_hyphen() -> None:
    workbook = Workbook()
    workbook.active.title = "Provider"
    expected_sheet = "Provider-Items"
    workbook.create_sheet(expected_sheet)

    assert resolve_items_sheet(workbook, "Provider") == expected_sheet


def test_resolve_items_sheet_matches_excel_truncated_31_character_tab() -> None:
    workbook = Workbook()
    workbook.active.title = "Peter Beck Equine Dentistry"
    full_name = "Peter Beck Equine Dentistry - Items"
    truncated_name = full_name[:31]
    workbook.create_sheet(truncated_name)

    assert (
        resolve_items_sheet(workbook, "Peter Beck Equine Dentistry")
        == truncated_name
    )


def test_resolve_items_sheet_matches_provider_initials() -> None:
    workbook = Workbook()
    workbook.active.title = "Peter Beck Equine Dentistry"
    workbook.create_sheet("PBED - Items")

    assert (
        resolve_items_sheet(workbook, "Peter Beck Equine Dentistry")
        == "PBED - Items"
    )


def test_resolve_items_sheet_does_not_match_another_provider() -> None:
    workbook = Workbook()
    workbook.active.title = "Peter Beck Equine Dentistry"
    workbook.create_sheet("Peter Beck Services - Items")

    assert resolve_items_sheet(workbook, "Peter Beck Equine Dentistry") is None


def test_provider_validation_accepts_abbreviated_items_tab() -> None:
    workbook = Workbook()
    provider_sheet = workbook.active
    provider_sheet.title = "Peter Beck Equine Dentistry"
    provider_sheet.append(["Invoice Id", "Horse", "Gross Amount", "Payable", "Paid"])
    provider_sheet.append([101, "Horse One", 82.5, 82.5, "Yes"])

    items_sheet = workbook.create_sheet("PBED - Items")
    items_sheet.append(["Invoice Id", "Horse", "Gross Amount"])
    items_sheet.append([101, "Horse One", 82.5])

    summary = ProviderSummary(
        name="Peter Beck Equine Dentistry",
        invoices_count=1,
        gross_total=82.5,
        payable_total=82.5,
    )

    result = validate_provider_sheet(workbook, summary)

    assert result.passed, result.errors
