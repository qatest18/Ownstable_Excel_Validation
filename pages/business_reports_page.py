"""Page objects for Business Reports navigation and downloads."""

from __future__ import annotations

from pathlib import Path

from playwright.sync_api import Page, expect

from utils.locators import (
    get_by_text_insensitive,
    xpath_contains_text,
)


class BusinessReportsPage:
    BUSINESS_REPORTS = (
        f"(//span[{xpath_contains_text('text()', 'Business Reports')}])[1]"
    )
    # Reports UI was redesigned — prefer href; text no longer includes "Download Extract →"
    EXTRACT_DOWNLOAD_LINK = "a[href*='service-provider-statement-extract']"
    DOWNLOAD_EXCEL_BUTTON = 'button:has-text("Download Excel")'

    def __init__(self, page: Page) -> None:
        self.page = page

    def open_business_reports(self) -> None:
        """Click sidebar Business Reports → lands on /reports listing page."""
        menu = self.page.locator(self.BUSINESS_REPORTS)
        expect(menu).to_be_visible(timeout=30_000)
        menu.click()
        self.page.wait_for_url("**/reports**", timeout=30_000)

    def open_extract_download(self) -> None:
        """Open Service Provider Statement Extract from the reports listing."""
        # Statement extract lives under Statements; open that category if present
        statements = self.page.locator('button:has-text("Statements")')
        if statements.count() and statements.first.is_visible():
            statements.first.click()
            self.page.wait_for_timeout(500)

        link = self.page.locator(self.EXTRACT_DOWNLOAD_LINK).first
        expect(link).to_be_visible(timeout=30_000)
        link.scroll_into_view_if_needed()
        link.click()
        self.page.wait_for_url("**/service-provider-statement-extract**", timeout=30_000)
        self.page.wait_for_load_state("domcontentloaded")

    def download_extract_excel(self, downloads_dir: Path) -> Path:
        """
        Part A flow:
          1. Business Reports (sidebar)
          2. Service Provider Statement Extract
          3. Download Excel (all service providers)
        """
        self.open_business_reports()
        self.open_extract_download()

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


class ProviderStatementPage:
    """Provider Statement UI for individual service provider comparison."""

    BUSINESS_REPORTS = (
        f"(//span[{xpath_contains_text('text()', 'Business Reports')}])[1]"
    )
    PROVIDER_STATEMENT_LINK = (
        "//a["
        f"{xpath_contains_text('.', 'Provider Statement')}"
        "]/child::span["
        f"{xpath_contains_text('.', 'View Report')}"
        "]"
    )
    SERVICE_PROVIDER_FILTER = (
        'select, [role="combobox"], input[placeholder*="Service Provider" i]'
    )
    DOWNLOAD_EXCEL_BUTTON = 'button:has-text("Download Excel")'

    def __init__(self, page: Page) -> None:
        self.page = page

    def open_provider_statement(self) -> None:
        menu = self.page.locator(self.BUSINESS_REPORTS)
        expect(menu).to_be_visible(timeout=30_000)
        menu.click()
        link = self.page.locator(self.PROVIDER_STATEMENT_LINK)
        expect(link).to_be_visible(timeout=30_000)
        link.click()
        self.page.wait_for_load_state("domcontentloaded")

    def filter_by_service_provider(self, provider_name: str) -> None:
        """Select service provider from filter dropdown/combobox."""
        # Try native select first
        selects = self.page.locator("select")
        if selects.count() > 0:
            selects.first.select_option(label=provider_name)
            self.page.wait_for_load_state("networkidle")
            return

        # React-style combobox
        combo = self.page.locator('[role="combobox"]').first
        if combo.count() > 0:
            combo.click()
            self.page.get_by_role("option", name=provider_name, exact=False).click()
            self.page.wait_for_load_state("networkidle")
            return

        # Fallback: click filter area and pick option text
        filter_input = self.page.locator(
            'input[placeholder*="Service Provider" i], '
            'input[placeholder*="provider" i]'
        ).first
        if filter_input.count() > 0:
            filter_input.click()
            filter_input.fill(provider_name)
            get_by_text_insensitive(
                self.page, provider_name, exact=True
            ).first.click()
            self.page.wait_for_load_state("networkidle")
            return

        raise RuntimeError(f"Could not find service provider filter for: {provider_name}")

    def read_ui_totals(self) -> dict[str, float | int]:
        """
        Extract summary totals from Provider Statement UI.
        Returns invoice count and monetary totals shown on the page.
        """
        body_text = self.page.locator("body").inner_text()
        return _parse_ui_totals_from_text(body_text)

    def download_provider_excel(self, downloads_dir: Path, provider_name: str) -> Path:
        self.open_provider_statement()
        self.filter_by_service_provider(provider_name)

        downloads_dir.mkdir(parents=True, exist_ok=True)
        with self.page.expect_download(timeout=120_000) as download_info:
            button = self.page.locator(self.DOWNLOAD_EXCEL_BUTTON)
            expect(button).to_be_visible(timeout=30_000)
            button.click()

        download = download_info.value
        safe_name = provider_name.replace(" ", "_").replace("(", "").replace(")", "")
        target = downloads_dir / f"provider_{safe_name}_{download.suggested_filename}"
        download.save_as(target)
        return target


def _parse_ui_totals_from_text(text: str) -> dict[str, float | int]:
    """Parse invoice count and totals from visible page text."""
    import re

    def find_amount(patterns: list[str]) -> float | None:
        for pattern in patterns:
            match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
            if match:
                return _to_float(match.group(1))
        return None

    def find_int(patterns: list[str]) -> int | None:
        for pattern in patterns:
            match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
            if match:
                return int(match.group(1).replace(",", ""))
        return None

    invoices = find_int(
        [
            r"Invoices?\s*(?:Count)?[:\s]+(\d+)",
            r"(\d+)\s+Invoices?",
        ]
    )
    provider_invoice = find_amount(
        [
            r"Provider Invoice Amount[:\s]+\$?([\d,]+\.?\d*)",
            r"S\s*inv\s*amt[:\s]+\$?([\d,]+\.?\d*)",
            r"Gross Total[:\s]+\$?([\d,]+\.?\d*)",
        ]
    )
    ownstable_invoice = find_amount(
        [
            r"Ownstable Invoice Amount[:\s]+\$?([\d,]+\.?\d*)",
            r"X\s*inv\s*amt[:\s]+\$?([\d,]+\.?\d*)",
        ]
    )
    net_amount = find_amount(
        [
            r"Net Amount[:\s]+\$?([\d,]+\.?\d*)",
            r"S\s*-\s*X[:\s]+\$?([\d,]+\.?\d*)",
            r"Payable Total[:\s]+\$?([\d,]+\.?\d*)",
        ]
    )

    return {
        "invoices_count": invoices,
        "provider_invoice_amount": provider_invoice,
        "ownstable_invoice_amount": ownstable_invoice,
        "net_amount": net_amount,
    }


def _to_float(value: str) -> float:
    return float(value.replace(",", "").replace("$", "").strip())
