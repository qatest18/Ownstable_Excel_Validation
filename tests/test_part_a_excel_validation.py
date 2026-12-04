"""Part A — Excel internal validation (Summary vs provider sheets)."""

from __future__ import annotations

import pytest

import config
from utils.excel_validator import (
    collect_all_mismatches,
    format_mismatch_report,
    print_validation_report,
    validate_extract_workbook,
)
from utils.report_generator import save_validation_reports


@pytest.mark.part_a
@pytest.mark.e2e
def test_part_a_excel_validation(logged_in_page, downloads_dir):
    """
    Part A flow:
      1. Business Reports → Service Provider Statement - Extract → Download Excel
      2. Verify Summary Invoices Count, Gross Total, Payable Total vs each provider sheet
    """
    from pages.business_reports_page import BusinessReportsPage

    excel_path = BusinessReportsPage(logged_in_page).download_extract_excel(downloads_dir)
    assert excel_path.exists(), f"Download failed: {excel_path}"
    print(f"\nDownloaded extract report: {excel_path}")

    results = validate_extract_workbook(excel_path)
    report_paths = save_validation_reports(
        results,
        downloads_dir,
        excel_file=excel_path.name,
        base_name="part_a_validation_report",
    )
    print_validation_report(results)
    print(f"\nReports saved:")
    print(f"  TXT:  {report_paths['txt']}")
    print(f"  HTML: {report_paths['html']}")

    mismatches = collect_all_mismatches(results)
    assert not mismatches, (
        f"{len(mismatches)} mismatch(es) found — see report:\n"
        + format_mismatch_report(results)
    )


@pytest.mark.part_a
def test_part_a_excel_validation_from_fixture():
    """Offline Part A — validate a local fixture Excel if present."""
    fixture = config.FIXTURES_DIR / "extract-report.xlsx"
    if not fixture.exists() or fixture.stat().st_size < 1000:
        pytest.skip("No valid fixture Excel at fixtures/extract-report.xlsx")

    results = validate_extract_workbook(fixture)
    print_validation_report(results)
    assert not collect_all_mismatches(results), format_mismatch_report(results)
