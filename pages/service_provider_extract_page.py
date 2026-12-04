"""Part B page object — Service Provider Statement - Extract UI."""

from __future__ import annotations

from pathlib import Path

from playwright.sync_api import Page, expect

from utils.locators import xpath_contains_text


class ServiceProviderExtractPage:
    """Navigate and interact with Service Provider Statement - Extract report."""

    BUSINESS_REPORTS = (
        f"(//span[{xpath_contains_text('text()', 'Business Reports')}])[1]"
    )
    # Reports UI was redesigned — prefer href; text no longer includes "Download Extract →"
    EXTRACT_DOWNLOAD_LINK = "a[href*='service-provider-statement-extract']"
    DOWNLOAD_EXCEL_BUTTON = 'button:has-text("Download Excel")'
    SERVICE_PROVIDER_DROPDOWN = (
        f"//label[{xpath_contains_text('.', 'Service Provider')}]"
        "/following::input[1]"
    )
    INVOICE_TABLE = "table >> nth=0"

    def __init__(self, page: Page) -> None:
        self.page = page

    def open_extract_page(self) -> None:
        """Business Reports → Service Provider Statement Extract."""
        menu = self.page.locator(self.BUSINESS_REPORTS)
        expect(menu).to_be_visible(timeout=30_000)
        menu.click()
        self.page.wait_for_url("**/reports**", timeout=30_000)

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

    def download_all_providers_excel(self, downloads_dir: Path) -> Path:
        """Download Excel with NO service provider selected (all providers)."""
        downloads_dir.mkdir(parents=True, exist_ok=True)
        button = self.page.locator(self.DOWNLOAD_EXCEL_BUTTON)
        expect(button).to_be_visible(timeout=30_000)
        expect(button).to_be_enabled(timeout=60_000)

        with self.page.expect_download(timeout=120_000) as download_info:
            button.click()

        target = downloads_dir / download_info.value.suggested_filename
        download_info.value.save_as(target)
        return target

    def select_service_provider(self, provider_name: str) -> None:
        """Select a service provider from the dropdown (stays on same page)."""
        dropdown = self.page.locator(self.SERVICE_PROVIDER_DROPDOWN)
        expect(dropdown).to_be_visible(timeout=30_000)
        dropdown.click()
        self.page.wait_for_timeout(500)

        option_xpath = (
            f"//div[@role='option']//span["
            f"{xpath_contains_text('text()', provider_name)}]"
        )
        option = self.page.locator(option_xpath).first
        expect(option).to_be_visible(timeout=15_000)
        option.click()

        # Wait for invoice table to refresh
        self.page.wait_for_load_state("networkidle")
        self.page.wait_for_timeout(1500)
        expect(self.page.locator(self.INVOICE_TABLE)).to_be_visible(timeout=30_000)

    def read_invoice_rows_from_ui(self) -> list[dict[str, str]]:
        """
        Read invoice rows from the main invoice table on the Extract page.
        Returns list of dicts with normalized field keys.
        """
        table = self.page.locator(self.INVOICE_TABLE)
        expect(table).to_be_visible(timeout=30_000)

        headers = [
            h.strip().lower()
            for h in table.locator("thead th").all_inner_texts()
        ]
        if not headers:
            return []

        rows: list[dict[str, str]] = []
        body_rows = table.locator("tbody tr")
        count = body_rows.count()

        for i in range(count):
            cells = [c.strip() for c in body_rows.nth(i).locator("td").all_inner_texts()]
            if not cells or len(cells) < len(headers):
                continue

            # Skip total/summary rows
            first = cells[0].lower()
            if first in ("total", "grand total", "totals") or not cells[1].strip():
                continue
            if not cells[1].replace(",", "").isdigit():
                continue

            row_map = dict(zip(headers, cells))
            rows.append(
                {
                    "invoice_id": row_map.get("invoice", "").strip(),
                    "horse": row_map.get("horse", "").strip(),
                    "client": row_map.get("client", "").strip(),
                    "description": row_map.get("description", "").strip(),
                    "date_of_service": row_map.get("date of service", "").strip(),
                    "gross_amount": row_map.get("gross", "").strip(),
                    "due_date": row_map.get("due", "").strip(),
                    "paid": row_map.get("paid", "").strip().upper(),
                    "payable": row_map.get("payable", "").strip(),
                }
            )

        return rows

    def download_provider_excel(self, downloads_dir: Path, provider_name: str) -> Path:
        """Download Excel for the currently selected service provider."""
        downloads_dir.mkdir(parents=True, exist_ok=True)
        sp_dir = downloads_dir / "part_c"
        sp_dir.mkdir(parents=True, exist_ok=True)

        expect(self.page.locator(self.DOWNLOAD_EXCEL_BUTTON)).to_be_visible(timeout=30_000)
        expect(self.page.locator(self.DOWNLOAD_EXCEL_BUTTON)).to_be_enabled(timeout=60_000)
        with self.page.expect_download(timeout=120_000) as download_info:
            self.page.locator(self.DOWNLOAD_EXCEL_BUTTON).click()

        safe = (
            provider_name.replace(" ", "_")
            .replace("(", "")
            .replace(")", "")
            .replace("/", "-")
        )
        target = sp_dir / f"{safe}_{download_info.value.suggested_filename}"
        download_info.value.save_as(target)
        return target
