"""Accounting Summary Extract — workbook validation."""

from __future__ import annotations

import pytest

from pages.accounting_summary_page import AccountingSummaryPage
from utils.accounting_summary_validator import (
    format_accounting_summary_report,
    save_accounting_summary_report,
    validate_accounting_summary_workbook,
)


@pytest.mark.e2e
def test_accounting_summary_extract_validation(logged_in_page, downloads_dir):
    report_page = AccountingSummaryPage(logged_in_page)
    report_page.open_extract_page()
    excel_path = report_page.download_excel(downloads_dir)
    assert excel_path.is_file(), f"Accounting Summary download failed: {excel_path}"

    results = validate_accounting_summary_workbook(excel_path)
    report_paths = save_accounting_summary_report(
        results, downloads_dir, excel_file=excel_path.name
    )
    report = format_accounting_summary_report(results, excel_file=excel_path.name)
    print(f"\n{report}")
    print(f"Reports saved: {report_paths}")

    failures = [result for result in results if not result.passed]
    assert not failures, (
        f"{len(failures)} Accounting Summary validation(s) failed. "
        f"See {report_paths['txt']} and {report_paths['html']}:\n{report}"
    )
