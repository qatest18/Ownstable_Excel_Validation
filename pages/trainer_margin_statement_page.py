"""Navigation and download helpers for Trainer Margin Statement Extract."""

from __future__ import annotations

from pathlib import Path

from playwright.sync_api import Page, expect

from utils.locators import (
    get_by_role_insensitive,
    get_by_text_insensitive,
    xpath_contains_text,
    xpath_equals_text,
)


class TrainerMarginStatementPage:
    BUSINESS_REPORTS = (
        f"(//span[{xpath_contains_text('text()', 'Business Reports')}])[1]"
    )
    EXTRACT_LINK = (
        "//a//..//span["
        f"{xpath_equals_text('normalize-space()', 'Trainer Margin Statement Extract')}"
        "]"
    )
    DOWNLOAD_EXCEL_BUTTON = 'button:has-text("Download Excel")'

    def __init__(self, page: Page) -> None:
        self.page = page

    def open_extract_page(self) -> None:
        menu = self.page.locator(self.BUSINESS_REPORTS)
        expect(menu).to_be_visible(timeout=30_000)
        menu.click()
        self.page.wait_for_url("**/reports**", timeout=30_000)

        statements = self.page.locator('button:has-text("Statements")')
        if statements.count() and statements.first.is_visible():
            statements.first.click()

        link = self.page.locator(self.EXTRACT_LINK).first
        expect(link).to_be_visible(timeout=30_000)
        link.click()
        self.page.wait_for_url(
            "**/reports/trainer-margin-statement-extract**", timeout=30_000
        )
        self.page.wait_for_load_state("domcontentloaded")
        expect(
            get_by_role_insensitive(
                self.page,
                "heading",
                name="Trainer Margin Statement Extract",
            ).first
        ).to_be_visible(timeout=30_000)
        expect(
            get_by_text_insensitive(self.page, "Payment Status", exact=True)
        ).to_be_visible(timeout=30_000)

    def select_all_payment_status(self) -> None:
        all_status = get_by_role_insensitive(
            self.page, "radio", name="All", exact=True
        )
        expect(all_status).to_be_visible(timeout=30_000)
        all_status.check()
        expect(all_status).to_be_checked(timeout=5_000)

    def download_all_providers_excel(self, downloads_dir: Path) -> Path:
        self.select_all_payment_status()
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
