#!/usr/bin/env python3
"""
Part B: Download master Excel (no SP filter), then for each SP in Summary sheet
select in UI dropdown one-by-one and compare UI table rows with Excel provider sheet.
Browser stays open until all SPs are processed.
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from playwright.sync_api import sync_playwright

import config
from pages.login_page import LoginPage
from pages.service_provider_extract_page import ServiceProviderExtractPage
from utils.excel_validator import read_summary_sheet
from utils.part_b_comparator import compare_provider_ui_to_excel, format_part_b_report
from utils.part_b_report import save_part_b_reports
import openpyxl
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

        # 1. Login
        LoginPage(page, config.BASE_URL).login(config.EMAIL, config.PASSWORD)
        print("Login successful.")

        extract_page = ServiceProviderExtractPage(page)

        # 2. Open Extract page (correct xpath — NOT Provider Statement)
        extract_page.open_extract_page()
        print("On Service Provider Statement - Extract page.")

        # 3. Download Excel with NO service provider selected
        excel_path = extract_page.download_all_providers_excel(config.DOWNLOADS_DIR)
        print(f"Downloaded master Excel (all SPs): {excel_path.name}")

        # 4. Read service providers from Summary sheet only
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        providers = read_summary_sheet(wb)
        print(f"Service providers in Summary sheet: {len(providers)}")

        results = []

        # 5. Loop each SP — select in UI, compare, do NOT close browser until done
        for i, summary in enumerate(providers, 1):
            name = summary.name
            print(f"\n[{i}/{len(providers)}] Processing: {name}")

            extract_page.select_service_provider(name)
            ui_rows = extract_page.read_invoice_rows_from_ui()
            print(f"  UI invoice rows: {len(ui_rows)}")

            result = compare_provider_ui_to_excel(name, ui_rows, excel_path)
            results.append(result)

            if result.passed:
                print(f"  PASSED — {len(ui_rows)} rows match Excel")
            else:
                print(f"  FAILED — {len(result.mismatches)} field mismatch(es), "
                      f"{len(result.missing_in_excel)} missing in Excel, "
                      f"{len(result.missing_in_ui)} missing in UI")

        # 6. Save reports
        report_paths = save_part_b_reports(
            results, config.DOWNLOADS_DIR, excel_file=excel_path.name
        )
        report_text = format_part_b_report(results, excel_file=excel_path.name)
        print("\n" + report_text)
        print(f"\nReports saved:")
        print(f"  TXT:  {report_paths['txt']}")
        print(f"  HTML: {report_paths['html']}")

        # Close browser only after all SPs done
        browser.close()

        failed = [r for r in results if not r.passed]
        return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
