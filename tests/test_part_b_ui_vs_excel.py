"""Part B — UI vs Excel row comparison (separate from Part A)."""

from __future__ import annotations

import openpyxl
import pytest

import config
from pages.service_provider_extract_page import ServiceProviderExtractPage
from utils.excel_validator import read_summary_sheet
from utils.part_b_comparator import (
    collect_part_b_mismatches,
    compare_provider_ui_to_excel,
    format_part_b_report,
)
from utils.part_b_report import save_part_b_reports


@pytest.mark.part_b
@pytest.mark.e2e
def test_part_b_ui_matches_excel_per_provider(logged_in_page, downloads_dir):
    """
    Part B flow:
      1. Open Service Provider Statement - Extract (correct xpath)
      2. Download Excel with NO service provider selected
      3. For each SP in Summary sheet: select in UI dropdown, compare UI rows vs Excel sheet
      4. Browser stays open until all SPs processed
    """
    page = logged_in_page
    extract_page = ServiceProviderExtractPage(page)

    extract_page.open_extract_page()
    excel_path = extract_page.download_all_providers_excel(downloads_dir)

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    providers = read_summary_sheet(wb)

    results = []
    for summary in providers:
        extract_page.select_service_provider(summary.name)
        ui_rows = extract_page.read_invoice_rows_from_ui()
        result = compare_provider_ui_to_excel(summary.name, ui_rows, excel_path)
        results.append(result)

    report_paths = save_part_b_reports(results, downloads_dir, excel_file=excel_path.name)
    print(format_part_b_report(results, excel_file=excel_path.name))
    print(f"Reports: {report_paths}")

    mismatches = collect_part_b_mismatches(results)
    missing = sum(len(r.missing_in_excel) + len(r.missing_in_ui) for r in results)
    assert not mismatches and missing == 0, format_part_b_report(results, excel_file=excel_path.name)
