"""Shared page object for Business Report UI vs Excel export validations."""

from __future__ import annotations

import re
from pathlib import Path
from uuid import uuid4

from playwright.sync_api import Page, expect

from utils.locators import (
    get_by_text_insensitive,
    xpath_contains_text,
    xpath_equals_text,
)


class InvoiceReportPage:
    """Navigate Business Reports, apply filters, read UI table, export Excel."""

    LOCATION_STATE_CODES = frozenset(
        {"ACT", "NSW", "NT", "QLD", "SA", "TAS", "VIC", "WA"}
    )
    BUSINESS_REPORTS = (
        f"(//span[{xpath_contains_text('text()', 'Business Reports')}])[1]"
    )
    FILTERS_BUTTON = f"//button[{xpath_equals_text('@aria-label', 'Filters')}]"
    EXPORT_BUTTON = f"//button[{xpath_equals_text('.', 'Export')}]"
    DOWNLOAD_EXCEL_BUTTON = 'button:has-text("Download Excel")'
    INVOICE_TYPE_DROPDOWN = (
        f"//p[{xpath_equals_text('normalize-space()', 'Invoice Type')}]"
        "//..//button"
    )
    TABLE = "table >> nth=0"

    MODE_MANAGED = "Managed"
    MODE_INVOICING_ONLY = "Invoicing Only"
    TYPE_OWNER = "Owner Invoices"
    TYPE_SERVICE_PROVIDER = "Service Provider Invoices"

    def __init__(self, page: Page, base_url: str) -> None:
        self.page = page
        self.base_url = base_url.rstrip("/")

    def open_business_reports(self) -> None:
        menu = self.page.locator(self.BUSINESS_REPORTS)
        expect(menu).to_be_visible(timeout=30_000)
        menu.click()
        try:
            self.page.wait_for_url("**/reports**", timeout=30_000)
        except Exception:
            # Already on a /reports/... page, or SPA delayed — navigate directly
            if "/reports" not in self.page.url:
                self.page.goto(
                    f"{self.base_url}/reports",
                    wait_until="load",
                    timeout=120_000,
                )
                self.page.wait_for_url("**/reports**", timeout=30_000)

    def open_report(self, *, slug: str, nav_span: str | None = None) -> None:
        """Open a report via listing link, falling back to direct URL."""
        self.open_business_reports()
        self.page.wait_for_timeout(1000)

        # Prefer category rail clicks when present (Invoices / Statements)
        for category in ("Invoices", "Frequently Used"):
            cat = self.page.locator(f'button:has-text("{category}")')
            if cat.count() and cat.first.is_visible():
                try:
                    cat.first.click()
                    self.page.wait_for_timeout(400)
                except Exception:
                    pass

        link = self.page.locator(f"a[href*='{slug}']")
        clicked = False
        if link.count():
            try:
                link.first.scroll_into_view_if_needed()
                link.first.click(timeout=10_000)
                clicked = True
            except Exception:
                clicked = False

        if not clicked and nav_span:
            span_link = self.page.locator(
                f"//a[.//span[{xpath_equals_text('normalize-space()', nav_span)}]] | "
                f"//a[{xpath_contains_text('.', nav_span)}]"
            )
            if span_link.count():
                try:
                    span_link.first.scroll_into_view_if_needed()
                    span_link.first.click(timeout=10_000)
                    clicked = True
                except Exception:
                    clicked = False

        if not clicked:
            self.page.goto(
                f"{self.base_url}/reports/{slug}",
                wait_until="load",
                timeout=120_000,
            )

        self.page.wait_for_url(f"**/{slug}**", timeout=60_000)
        self.page.wait_for_load_state("domcontentloaded")
        # Wait until report chrome is ready (some reports spin for a while)
        for selector in (
            self.EXPORT_BUTTON,
            self.DOWNLOAD_EXCEL_BUTTON,
            self.FILTERS_BUTTON,
            self.TABLE,
        ):
            loc = self.page.locator(selector)
            try:
                expect(loc.first).to_be_visible(timeout=90_000)
                break
            except Exception:
                continue
        try:
            self.page.wait_for_load_state("networkidle", timeout=60_000)
        except Exception:
            pass
        self.page.wait_for_timeout(1500)

    def _filters_panel_open(self) -> bool:
        mode = self.page.locator(
            f"//button[{xpath_equals_text('normalize-space()', 'Managed')}]"
        )
        inv = self.page.locator(
            f"//p[{xpath_equals_text('normalize-space()', 'Invoice Type')}]"
        )
        return bool(
            (mode.count() and mode.first.is_visible())
            or (inv.count() and inv.first.is_visible())
        )

    def open_filters_panel(self) -> None:
        btn = self.page.locator(self.FILTERS_BUTTON)
        if not btn.count():
            return
        if self._filters_panel_open():
            return
        btn.first.click()
        self.page.wait_for_timeout(800)
        # If still closed, click once more
        if not self._filters_panel_open():
            btn.first.click()
            self.page.wait_for_timeout(800)

    def close_filters_panel(self) -> None:
        if not self._filters_panel_open():
            return
        # Prefer Escape; fall back to toggling Filters
        self.page.keyboard.press("Escape")
        self.page.wait_for_timeout(400)
        if self._filters_panel_open():
            filt = self.page.locator(self.FILTERS_BUTTON)
            if filt.count():
                filt.first.click()
                self.page.wait_for_timeout(400)

    def _click_mode(self, mode_label: str) -> None:
        btn = self.page.locator(
            f"//button[{xpath_equals_text('normalize-space()', mode_label)}]"
        ).first
        expect(btn).to_be_visible(timeout=15_000)
        pressed = btn.get_attribute("aria-pressed")
        if pressed == "true":
            return
        # Retry click — filter popover can remount while data reloads
        for attempt in range(4):
            try:
                btn.click(timeout=10_000)
                self.page.wait_for_timeout(1000)
                return
            except Exception:
                self.page.wait_for_timeout(500)
                if attempt == 3:
                    btn.click(force=True, timeout=10_000)
                    self.page.wait_for_timeout(1000)

    def _select_invoice_type(self, invoice_type: str) -> None:
        # Prefer dropdown (popover filters); fall back to on-page toggle buttons
        dropdown = self.page.locator(self.INVOICE_TYPE_DROPDOWN)
        if dropdown.count() and dropdown.first.is_visible():
            current = dropdown.first.inner_text().strip()
            if invoice_type.casefold() in current.casefold():
                return
            dropdown.first.click()
            self.page.wait_for_timeout(400)
            option = self.page.locator(
                f"//div[@role='option']//span["
                f"{xpath_equals_text('normalize-space()', invoice_type)}]"
            ).first
            expect(option).to_be_visible(timeout=10_000)
            option.click()
            self.page.wait_for_timeout(1200)
            return

        # Extract-style page: Invoice Type shown as buttons / radios
        type_btn = self.page.locator(
            f"//button[{xpath_equals_text('normalize-space()', invoice_type)}]"
            f" | //label[{xpath_equals_text('normalize-space()', invoice_type)}]"
            f" | //span[{xpath_equals_text('normalize-space()', invoice_type)}]"
            "/ancestor::button[1]"
        )
        if type_btn.count():
            candidate = type_btn.first
            pressed = candidate.get_attribute("aria-pressed")
            if pressed == "true":
                return
            candidate.click()
            self.page.wait_for_timeout(1200)
            return

        raise RuntimeError(f"Could not select Invoice Type: {invoice_type}")

    def apply_filters(
        self,
        *,
        platform_mode: str | None = None,
        invoice_type: str | None = None,
        use_filters_panel: bool = True,
    ) -> None:
        """
        Apply Platform Mode (Managed / Invoicing Only) and Invoice Type.

        use_filters_panel=True  → open Filters popover (most reports)
        use_filters_panel=False → controls are on the page (Extract report)
        """
        if use_filters_panel:
            self.open_filters_panel()

        if platform_mode:
            self._click_mode(platform_mode)
            if use_filters_panel:
                self.close_filters_panel()
                self.open_filters_panel()

        if invoice_type:
            # Dropdown may sit behind a remount after mode click — reopen panel if needed
            if use_filters_panel and not self._filters_panel_open():
                self.open_filters_panel()
            self._select_invoice_type(invoice_type)

        if use_filters_panel:
            self.close_filters_panel()

        # Wait for table refresh
        try:
            self.page.wait_for_load_state("networkidle", timeout=30_000)
        except Exception:
            pass
        self.page.wait_for_timeout(1500)

    def expand_all_table_rows(self, max_passes: int = 8) -> None:
        """Expand hierarchical table rows (e.g. Fee procedure groups)."""
        table = self.page.locator(self.TABLE)
        if not table.count():
            return
        for _ in range(max_passes):
            # Common expand controls: aria-expanded=false buttons/chevrons in first cells
            closed = table.locator(
                "tbody tr button[aria-expanded='false'], "
                "tbody tr [aria-expanded='false']"
            )
            n = closed.count()
            if n == 0:
                break
            # Click currently visible closed expanders (re-query each pass)
            clicked = 0
            for i in range(min(n, 50)):
                try:
                    el = closed.nth(i)
                    if el.is_visible():
                        el.click(timeout=3_000)
                        clicked += 1
                        self.page.wait_for_timeout(150)
                except Exception:
                    continue
            if clicked == 0:
                break
            self.page.wait_for_timeout(500)

    # Empty-state copy differs by report (Horse vs Extract vs others).
    EMPTY_STATE_PATTERN = re.compile(
        r"No (invoices|data|results) found|nothing to (show|display)|no records",
        re.IGNORECASE,
    )

    def has_no_invoice_data(self) -> bool:
        """True when UI shows an empty-state message (any report wording).

        Must not rely only on Export being disabled — Extract keeps
        Download Excel enabled even when the table is gone.
        """
        empty = get_by_text_insensitive(self.page, self.EMPTY_STATE_PATTERN)
        try:
            n = empty.count()
            for i in range(min(n, 5)):
                if empty.nth(i).is_visible():
                    return True
        except Exception:
            pass

        table = self.page.locator(self.TABLE)
        table_visible = False
        try:
            table_visible = bool(table.count() and table.first.is_visible())
        except Exception:
            table_visible = False
        if table_visible:
            return False

        # No visible table + Export/Download disabled → empty
        for sel in (self.EXPORT_BUTTON, self.DOWNLOAD_EXCEL_BUTTON):
            btn = self.page.locator(sel)
            try:
                if btn.count() and btn.first.is_visible() and btn.first.is_disabled():
                    return True
            except Exception:
                continue
        return False

    def wait_for_table_or_empty(self, timeout_ms: int = 60_000) -> bool:
        """Wait until a data table appears OR an empty-state message is shown.

        Returns True if empty (no rows), False if a table is ready.
        """
        table = self.page.locator(self.TABLE)
        empty = get_by_text_insensitive(self.page, self.EMPTY_STATE_PATTERN)
        either = table.or_(empty)
        expect(either.first).to_be_visible(timeout=timeout_ms)
        if self.has_no_invoice_data():
            return True
        if table.count() and table.first.is_visible():
            return False
        # Fallback: treat as empty if still no visible table
        return True

    def read_table_rows(
        self,
        *,
        expand_all: bool = False,
        hierarchy: str | None = None,
    ) -> tuple[list[str], list[dict[str, str]]]:
        """Return (headers, rows) from the main report table."""
        if self.wait_for_table_or_empty():
            return [], []

        table = self.page.locator(self.TABLE)
        expect(table).to_be_visible(timeout=15_000)

        if expand_all:
            self.expand_all_table_rows()

        raw_headers = [h.strip() for h in table.locator("thead th").all_inner_texts()]
        headers = [h for h in raw_headers if h]  # drop blank expand-column headers

        rows: list[dict[str, str]] = []
        body_rows = table.locator("tbody tr")
        count = body_rows.count()
        current_location = ""
        current_state = ""

        for i in range(count):
            raw_cells = [c.strip() for c in body_rows.nth(i).locator("td").all_inner_texts()]
            if not raw_cells:
                continue

            # Align cells to non-empty headers (table may have leading blank th/td)
            cells = raw_cells
            if len(raw_headers) > len(headers) and (not raw_headers[0]):
                drop = len(raw_headers) - len(headers)
                if len(cells) >= drop + len(headers):
                    cells = cells[drop:]
            if len(cells) < len(headers):
                continue

            first_raw = cells[0]
            first_line = first_raw.split("\n")[0].strip()
            first_lower = first_line.lower()
            if first_lower in ("total", "grand total", "totals") or first_lower.startswith(
                "total ("
            ):
                continue
            # Skip nested sub-header rows
            if "fee group" in first_lower and "fee code" in first_lower:
                continue
            if first_lower in ("# of fee occurrences", "cost excl. gst", "gst"):
                continue

            # Location hierarchy: State → Location → "Group · CODE\nFee Name"
            if hierarchy == "location":
                if " · " in first_line:
                    group_code, _, _rest = first_line.partition(" · ")
                    code = first_line.split(" · ", 1)[1].strip()
                    fee_name = ""
                    if "\n" in first_raw:
                        fee_name = first_raw.split("\n", 1)[1].strip()
                    money_cells = [
                        (c.split("\n")[0].strip() if c else "") for c in cells[1:]
                    ]
                    row_map = {
                        "state": current_state,
                        "location name": current_location,
                        "fee group": group_code.strip(),
                        "fee code": code,
                        "fee name": fee_name,
                        "location": current_location,
                    }
                    # Map remaining numeric columns by header order (skip Location)
                    for j, h in enumerate(headers[1:], start=0):
                        if j < len(money_cells):
                            row_map[h.lower()] = money_cells[j]
                    if code:
                        rows.append(row_map)
                    continue

                # Non-fee row: treat as location (or state) label
                label = first_line
                # State rows are short (NSW/VIC/QLD...) — still update context for children
                if label.upper() in self.LOCATION_STATE_CODES:
                    current_state = label.upper()
                if label and " · " not in label:
                    # Prefer non-state labels as location name when length suggests site name
                    if len(label) > 3:
                        current_location = label
                    # Keep state-level aggregate rows too (key=state/location label)
                    money_cells = [
                        (c.split("\n")[0].strip() if c else "") for c in cells
                    ]
                    row_map = {
                        headers[j].lower(): money_cells[j]
                        for j in range(len(headers))
                        if j < len(money_cells)
                    }
                    row_map["location"] = label
                    rows.append(row_map)
                continue

            # Default flat table parsing
            cells = [(c.split("\n")[0].strip() if c else "") for c in cells]
            row_map = {headers[j].lower(): cells[j].strip() for j in range(len(headers))}

            # For fee report: skip group-only rows (no procedure/fee code)
            fee_code = row_map.get("procedure/fee code", "").strip()
            if "procedure/fee code" in row_map and not fee_code:
                continue

            rows.append(row_map)

        if hierarchy == "location":
            # Rows are reshaped to fee-detail dicts; expose those keys as headers
            detail_headers = [
                "State",
                "Location Name",
                "Fee Group",
                "Fee Code",
                "Fee Name",
                "# of Fee occurrences",
                "Cost Excl. GST",
                "GST",
                "Gross Amount Incl. GST",
            ]
            # Keep only fee-detail rows for comparison
            fee_rows = [r for r in rows if r.get("fee code")]
            return detail_headers, fee_rows

        return headers, rows

    def export_excel(
        self, downloads_dir: Path, *, filename_prefix: str = ""
    ) -> Path | None:
        """Click Export or Download Excel and save the file.

        Returns None when the report is empty (Export disabled / no data).
        """
        downloads_dir.mkdir(parents=True, exist_ok=True)

        if self.has_no_invoice_data():
            return None

        export = self.page.locator(self.EXPORT_BUTTON)
        download_excel = self.page.locator(self.DOWNLOAD_EXCEL_BUTTON)

        if export.count() and export.first.is_visible():
            button = export.first
        elif download_excel.count() and download_excel.first.is_visible():
            button = download_excel.first
        else:
            raise RuntimeError("Neither Export nor Download Excel button found")

        expect(button).to_be_visible(timeout=30_000)
        if button.is_disabled():
            return None
        expect(button).to_be_enabled(timeout=60_000)

        with self.page.expect_download(timeout=180_000) as download_info:
            button.click()

        download = download_info.value
        safe_prefix = re.sub(r"[^A-Za-z0-9_-]+", "_", filename_prefix).strip("_")
        name = Path(download.suggested_filename).name
        if not name:
            raise ValueError("The Excel download did not provide a file name.")
        if safe_prefix:
            name = f"{safe_prefix}_{name}"
        target = self._unique_download_path(downloads_dir, name)
        download.save_as(target)
        if not target.is_file() or target.stat().st_size == 0:
            raise ValueError("The downloaded Excel file is missing or empty.")
        return target

    @staticmethod
    def _unique_download_path(downloads_dir: Path, filename: str) -> Path:
        source = Path(filename)
        unique_name = f"{source.stem}_{uuid4().hex}{source.suffix}"
        return downloads_dir / unique_name
