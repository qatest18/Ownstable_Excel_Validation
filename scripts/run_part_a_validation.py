#!/usr/bin/env python3
"""Part A: login, download extract Excel, validate Summary vs all provider sheets."""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from playwright.sync_api import sync_playwright

import config
from pages.business_reports_page import BusinessReportsPage
from pages.login_page import LoginPage
from utils.excel_validator import collect_all_mismatches, print_validation_report, validate_extract_workbook
from utils.report_generator import save_validation_reports
from utils.browser_window import maximize_browser_window


def main() -> int:
    with sync_playwright() as p:
        browser = p.chromium.launch(
            channel="chrome", headless=False, args=["--start-maximized"]
        )
        context = browser.new_context(
            accept_downloads=True, no_viewport=True
        )
        page = context.new_page()
        maximize_browser_window(page)

        LoginPage(page, config.BASE_URL).login(config.EMAIL, config.PASSWORD)
        print("Login successful.")

        excel_path = BusinessReportsPage(page).download_extract_excel(config.DOWNLOADS_DIR)
        print(f"Downloaded: {excel_path}")

        results = validate_extract_workbook(excel_path)
        report_paths = save_validation_reports(
            results,
            config.DOWNLOADS_DIR,
            excel_file=excel_path.name,
            base_name="part_a_validation_report",
        )
        print_validation_report(results)
        print("\nReports saved:")
        print(f"  TXT:  {report_paths['txt']}")
        print(f"  HTML: {report_paths['html']}")

        browser.close()
        return 1 if collect_all_mismatches(results) else 0


if __name__ == "__main__":
    raise SystemExit(main())
