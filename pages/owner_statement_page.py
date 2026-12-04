"""Page object for owner monthly statement exports."""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from uuid import uuid4

from playwright.sync_api import Download, Locator, Page, expect
from utils.locators import (
    get_by_text_insensitive,
    xpath_contains_text,
    xpath_equals_text,
)
from utils.value_comparison import parse_decimal


@dataclass(frozen=True)
class HorseStatement:
    horse: str
    daily_fees: Decimal
    incidentals: Decimal
    subtotal: Decimal
    gst: Decimal
    total: Decimal
    has_relevant_data: bool = True


@dataclass(frozen=True)
class StatementDownload:
    original_path: Path
    content_paths: tuple[Path, ...]

    @property
    def content_path(self) -> Path:
        if len(self.content_paths) != 1:
            raise ValueError(
                "The downloaded archive contains multiple report files."
            )
        return self.content_paths[0]


class OwnerStatementPage:
    """Navigate the logged-in owner to the latest Live month and exports."""

    LATEST_LIVE_LINK = f"//a[{xpath_contains_text('.', 'Live')}]"
    DOWNLOAD_BUTTON = f"//button[{xpath_equals_text('.', 'Download')}]"
    SUMMARY_PDF_BUTTON = (
        f"//button[{xpath_equals_text('normalize-space()', 'Summary PDF')}]"
    )
    DETAILED_PDF_BUTTON = (
        f"//button[{xpath_equals_text('normalize-space()', 'Detailed PDF')}]"
    )
    PER_HORSE_PDF_BUTTON = (
        f"//button[{xpath_equals_text('normalize-space()', 'Per Horse PDF')}]"
    )
    SUMMARY_EXCEL_BUTTON = (
        f"//button[{xpath_contains_text('.', 'Export Summary Excel')}]"
    )
    DETAILED_EXCEL_BUTTON = (
        f"//button[{xpath_contains_text('.', 'Export Detailed Excel')}]"
    )
    PIVOT_EXCEL_BUTTON = f"//button[{xpath_contains_text('.', 'Pivot Excel')}]"
    LIVE_SUMMARY_HEADING = "Recorded so far"
    STATEMENT_FORM_BUTTON = "Show me my charges so far in statement form"
    LIVE_SUMMARY_BUTTON = "Back to live summary"
    HORSE_TOGGLE = "[role='button'][aria-expanded][class*='py-4']"
    COLLAPSED_HORSE_TOGGLE = (
        "[role='button'][aria-expanded='false'][class*='py-4']"
    )
    CURRENCY_PATTERN = re.compile(
        r"\$\s*(\(?-?\d[\d,]*(?:\.\d{1,2})?\)?)"
    )
    def __init__(self, page: Page) -> None:
        self.page = page

    def open_latest_live_month(self) -> None:
        link = self.page.locator(self.LATEST_LIVE_LINK)
        expect(link).to_have_count(1, timeout=60_000)
        expect(link).to_be_visible(timeout=60_000)
        link.click()
        self.page.wait_for_url("**/owner/live", timeout=60_000)
        get_by_text_insensitive(
            self.page, self.LIVE_SUMMARY_HEADING
        ).wait_for(
            state="visible",
            timeout=90_000,
        )
        statement_form = get_by_text_insensitive(
            self.page, self.STATEMENT_FORM_BUTTON, exact=True
        )
        expect(statement_form).to_be_visible(timeout=30_000)
        statement_form.click()
        expect(
            get_by_text_insensitive(
                self.page, self.LIVE_SUMMARY_BUTTON, exact=True
            )
        ).to_be_visible(timeout=30_000)
        expect(self.page).to_have_url(re.compile(r".*/owner/live/?(?:\?.*)?$"))
        expect(self.page.locator(self.HORSE_TOGGLE).first).to_be_visible(
            timeout=90_000
        )

    def capture_all_horses(self) -> list[HorseStatement]:
        self._expand_all_horses()
        toggles = self.page.locator(self.HORSE_TOGGLE)
        if toggles.count() == 0:
            raise ValueError("The Live statement contains no horse sections.")

        statements = []
        for index in range(toggles.count()):
            toggle = toggles.nth(index)
            heading = toggle.locator("h2")
            expect(heading).to_have_count(1)
            horse = " ".join(heading.inner_text().split())
            if not horse:
                raise ValueError(f"Horse section {index + 1} has no horse name.")

            card = toggle.locator(
                "xpath=ancestor::div[contains(@class,'sm:ml-7.5')][1]"
            )
            card_text = card.inner_text().casefold()
            no_training_fees = "no training fees" in card_text
            no_charges = (
                "no invoices or charges have been issued" in card_text
            )
            statements.append(
                HorseStatement(
                    horse=horse,
                    daily_fees=self._read_amount(
                        card,
                        "Total Daily Fees",
                        allow_zero_if_absent=True,
                        zero_absent_evidence=no_training_fees or no_charges,
                    ),
                    incidentals=self._read_amount(
                        card,
                        "Total Incidentals",
                        allow_zero_if_absent=True,
                        zero_absent_evidence=no_charges,
                    ),
                    subtotal=self._read_amount(
                        card,
                        "Sub-Total",
                        allow_zero_if_absent=True,
                        zero_absent_evidence=no_charges,
                    ),
                    gst=self._read_amount(
                        card,
                        "GST",
                        allow_zero_if_absent=True,
                        zero_absent_evidence=no_charges,
                    ),
                    total=self._read_amount(
                        card,
                        "Total",
                        allow_zero_if_absent=True,
                        zero_absent_evidence=no_charges,
                    ),
                    has_relevant_data=not no_charges,
                )
            )
        return statements

    def _expand_all_horses(self) -> None:
        for _ in range(100):
            collapsed = self.page.locator(self.COLLAPSED_HORSE_TOGGLE)
            if collapsed.count() == 0:
                return
            first = collapsed.first
            first.scroll_into_view_if_needed()
            first.click(timeout=30_000)
        raise RuntimeError("Could not expand all horse sections.")

    @classmethod
    def _read_amount(
        cls,
        card: Locator,
        label: str,
        *,
        allow_zero_if_absent: bool = False,
        zero_absent_evidence: bool = False,
    ) -> Decimal:
        label_locator = get_by_text_insensitive(card, label, exact=True)
        count = label_locator.count()
        if count == 0 and allow_zero_if_absent:
            if zero_absent_evidence:
                return Decimal("0.00")
            incidentals_section = get_by_text_insensitive(
                card, "Incidentals", exact=True
            )
            if label == "Total Incidentals" and incidentals_section.count() == 0:
                return Decimal("0.00")
        if count != 1:
            raise ValueError(
                f"Expected one '{label}' amount in a horse section; found {count}."
            )

        row = label_locator.first.locator(
            "xpath=ancestor::div[contains(@class,'flex items-center')][1]"
        )
        amount_cell = row.locator(":scope > div").nth(1)
        raw_amount = amount_cell.inner_text().strip()
        matches = cls.CURRENCY_PATTERN.findall(raw_amount)
        if len(matches) > 1:
            raise ValueError(
                f"Expected one currency amount for '{label}' in a horse section."
            )
        lines = raw_amount.splitlines()
        amount_text = matches[0] if matches else (lines[-1].strip() if lines else "")
        if amount_text.casefold() == label.casefold():
            amount_text = ""
        try:
            amount = parse_decimal(amount_text)
        except ValueError as exc:
            raise ValueError(
                f"Could not read a valid currency amount for '{label}' in a horse section."
            ) from exc
        if amount is None:
            return Decimal("0.00")
        return amount.quantize(Decimal("0.01"))

    def download_export(
        self,
        *,
        button_selector: str,
        output_dir: Path,
        timeout_ms: int = 90_000,
    ) -> StatementDownload:
        output_dir.mkdir(parents=True, exist_ok=True)
        button = self.page.locator(button_selector)
        if not button.count() or not button.first.is_visible():
            self.page.locator(self.DOWNLOAD_BUTTON).click()
        expect(button).to_be_visible(timeout=15_000)

        with self.page.expect_download(timeout=timeout_ms) as download_info:
            button.click()
        download: Download = download_info.value
        filename = Path(download.suggested_filename).name
        if not filename:
            raise ValueError("The export download did not provide a file name.")
        destination = self._unique_download_path(output_dir, filename)
        download.save_as(str(destination))
        if not destination.is_file() or destination.stat().st_size == 0:
            raise ValueError("The export download is missing or empty.")

        content_paths = self._extract_zip_payload(destination, output_dir)
        return StatementDownload(destination, content_paths)

    @staticmethod
    def _unique_download_path(output_dir: Path, filename: str) -> Path:
        source = Path(filename)
        unique_name = f"{source.stem}_{uuid4().hex}{source.suffix}"
        return output_dir / unique_name

    @staticmethod
    def _extract_zip_payload(path: Path, output_dir: Path) -> tuple[Path, ...]:
        if path.suffix.lower() != ".zip":
            return (path,)
        if not zipfile.is_zipfile(path):
            raise ValueError("The downloaded ZIP file is invalid or corrupted.")

        destination = output_dir / f"{path.stem}_extracted"
        destination.mkdir(parents=True, exist_ok=True)
        payloads = []
        seen_targets: set[Path] = set()
        try:
            with zipfile.ZipFile(path) as archive:
                for entry in archive.infolist():
                    member = Path(entry.filename.replace("\\", "/"))
                    if entry.is_dir():
                        continue
                    if member.suffix.lower() not in {".xlsx", ".xlsm", ".pdf"}:
                        continue
                    if (
                        member.is_absolute()
                        or ".." in member.parts
                        or (member.parts and ":" in member.parts[0])
                    ):
                        raise ValueError(
                            "The export ZIP contains an unsafe file path."
                        )
                    target = destination.joinpath(*member.parts)
                    if target in seen_targets:
                        raise ValueError(
                            "The export ZIP contains duplicate report paths."
                        )
                    seen_targets.add(target)
                    target.parent.mkdir(parents=True, exist_ok=True)
                    target.write_bytes(archive.read(entry))
                    payloads.append(target)
        except (zipfile.BadZipFile, OSError, RuntimeError) as exc:
            raise ValueError("The downloaded ZIP file is invalid or corrupted.") from exc
        if not payloads:
            raise ValueError("The export ZIP contains no Excel or PDF payloads.")
        return tuple(payloads)
