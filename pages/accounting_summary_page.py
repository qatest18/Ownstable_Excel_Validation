"""Navigation and download helpers for Accounting Summary Extract."""

from __future__ import annotations

from pathlib import Path

from playwright.sync_api import Page, expect

from pages.business_reports_page import BusinessReportsPage


class AccountingSummaryPage:
    EXTRACT_LINK = "//a//..//span[normalize-space()='Accounting Summary Extract']"
    DOWNLOAD_EXCEL_BUTTON = "//button[@aria-label='Download Excel']"

    def __init__(self, page: Page) -> None:
        self.page = page

    def open_extract_page(self) -> None:
        BusinessReportsPage(self.page).open_business_reports()
        link = self.page.locator(self.EXTRACT_LINK).first
        expect(link).to_be_visible(timeout=30_000)
        link.click()
        self.page.wait_for_load_state("domcontentloaded")

    def download_excel(self, downloads_dir: Path) -> Path:
        downloads_dir.mkdir(parents=True, exist_ok=True)
        button = self.page.locator(self.DOWNLOAD_EXCEL_BUTTON)
        expect(button).to_be_visible(timeout=30_000)
        expect(button).to_be_enabled(timeout=60_000)
        with self.page.expect_download(timeout=120_000) as download_info:
            button.click()

        download = download_info.value
        target = downloads_dir / download.suggested_filename
        download.save_as(target)
        return target
