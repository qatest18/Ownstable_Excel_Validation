"""Part C — UI vs per-service-provider downloaded Excel."""

from __future__ import annotations

import openpyxl
import pytest

import config
from pages.service_provider_extract_page import ServiceProviderExtractPage
from utils.excel_validator import read_summary_sheet
from utils.part_b_comparator import collect_part_b_mismatches, compare_provider_ui_to_provider_excel
from utils.part_c_report import format_part_c_report, save_part_c_reports


@pytest.mark.part_c
@pytest.mark.e2e
def test_part_c_ui_matches_provider_downloaded_excel(logged_in_page, downloads_dir):
    """
    Part C flow:
      1. Download master Excel (no SP selected) — get Summary provider list
      2. For each SP: select in UI, download that SP's Excel, compare UI vs that file
    """
    page = logged_in_page
    extract_page = ServiceProviderExtractPage(page)

    extract_page.open_extract_page()
    master_excel = extract_page.download_all_providers_excel(downloads_dir)

    providers = read_summary_sheet(openpyxl.load_workbook(master_excel, data_only=True))
    results = []

    for summary in providers:
        extract_page.select_service_provider(summary.name)
        ui_rows = extract_page.read_invoice_rows_from_ui()
        sp_excel = extract_page.download_provider_excel(downloads_dir, summary.name)
        result = compare_provider_ui_to_provider_excel(summary.name, ui_rows, sp_excel)
        result.provider_excel_file = sp_excel.name
        results.append(result)

    report_paths = save_part_c_reports(
        results, downloads_dir, master_excel_file=master_excel.name
    )
    print(format_part_c_report(results, master_excel_file=master_excel.name))
    print(f"Reports: {report_paths}")

    mismatches = collect_part_b_mismatches(results)
    missing = sum(len(r.missing_in_excel) + len(r.missing_in_ui) for r in results)
    assert not mismatches and missing == 0, format_part_c_report(
        results, master_excel_file=master_excel.name
    )
