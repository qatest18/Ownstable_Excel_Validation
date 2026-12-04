#!/usr/bin/env python3
"""
Part C: Download master Excel (no SP filter), then for each SP in Summary:
  - Select SP in UI dropdown
  - Download separate Excel for that SP
  - Compare UI rows with that per-SP downloaded Excel
Browser stays open until all SPs are processed.
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import openpyxl
from playwright.sync_api import sync_playwright

import config
from pages.login_page import LoginPage
from pages.service_provider_extract_page import ServiceProviderExtractPage
from utils.excel_validator import read_summary_sheet
from utils.part_b_comparator import compare_provider_ui_to_provider_excel
from utils.part_c_report import format_part_c_report, save_part_c_reports
from utils.browser_window import maximize_browser_window


def main() -> int:
    with sync_playwright() as p:
        browser = p.chromium.launch(
            channel="chrome",
            headless=False,
            slow_mo=100,
            args=["--start-maximized"],
        )
        context = browser.new_context(
            accept_downloads=True, no_viewport=True
        )
        page = context.new_page()
        maximize_browser_window(page)

        LoginPage(page, config.BASE_URL).login(config.EMAIL, config.PASSWORD)
        print("Login successful.")

        extract_page = ServiceProviderExtractPage(page)
        extract_page.open_extract_page()
        print("On Service Provider Statement - Extract page.")

        # Step 1: Download master Excel (all SPs, no filter)
        master_excel = extract_page.download_all_providers_excel(config.DOWNLOADS_DIR)
        print(f"Downloaded master Excel: {master_excel.name}")

        wb = openpyxl.load_workbook(master_excel, data_only=True)
        providers = read_summary_sheet(wb)
        print(f"Service providers in Summary sheet: {len(providers)}")

        results = []

        # Step 2: For each SP — select, download individual Excel, compare UI vs that file
        for i, summary in enumerate(providers, 1):
            name = summary.name
            print(f"\n[{i}/{len(providers)}] Processing: {name}")

            extract_page.select_service_provider(name)
            ui_rows = extract_page.read_invoice_rows_from_ui()
            print(f"  UI invoice rows: {len(ui_rows)}")

            sp_excel = extract_page.download_provider_excel(config.DOWNLOADS_DIR, name)
            print(f"  Downloaded SP Excel: {sp_excel.name}")

            result = compare_provider_ui_to_provider_excel(name, ui_rows, sp_excel)
            result.provider_excel_file = sp_excel.name
            results.append(result)

            if result.passed:
                print(f"  PASSED — {len(ui_rows)} UI rows match downloaded Excel")
            else:
                print(
                    f"  FAILED — {len(result.mismatches)} mismatch(es), "
                    f"{len(result.missing_in_excel)} missing in Excel, "
                    f"{len(result.missing_in_ui)} missing in UI"
                )

        report_paths = save_part_c_reports(
            results, config.DOWNLOADS_DIR, master_excel_file=master_excel.name
        )
        print("\n" + format_part_c_report(results, master_excel_file=master_excel.name))
        print("\nReports saved:")
        print(f"  TXT:  {report_paths['txt']}")
        print(f"  HTML: {report_paths['html']}")
        print(f"  Per-SP Excel files: downloads/part_c/")

        browser.close()

        failed = [r for r in results if not r.passed]
        return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
