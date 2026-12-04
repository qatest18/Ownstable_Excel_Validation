#!/usr/bin/env python3
"""Download and validate the Accounting Summary Extract workbook."""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from playwright.sync_api import sync_playwright

import config
from pages.accounting_summary_page import AccountingSummaryPage
from pages.login_page import LoginPage
from utils.accounting_summary_validator import (
    format_accounting_summary_report,
    save_accounting_summary_report,
    validate_accounting_summary_workbook,
)
from utils.browser_window import maximize_browser_window


def main() -> int:
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            channel="chrome", headless=False, args=["--start-maximized"]
        )
        context = browser.new_context(accept_downloads=True, no_viewport=True)
        page = context.new_page()
        maximize_browser_window(page)
        try:
            LoginPage(page, config.BASE_URL).login(config.EMAIL, config.PASSWORD)
            report_page = AccountingSummaryPage(page)
            report_page.open_extract_page()
            excel_path = report_page.download_excel(config.DOWNLOADS_DIR)
            results = validate_accounting_summary_workbook(excel_path)
            paths = save_accounting_summary_report(
                results, config.DOWNLOADS_DIR, excel_file=excel_path.name
            )
            print(
                format_accounting_summary_report(
                    results, excel_file=excel_path.name
                )
            )
            print(f"Reports saved: {paths}")
            return 0 if all(result.passed for result in results) else 1
        finally:
            browser.close()


if __name__ == "__main__":
    raise SystemExit(main())
