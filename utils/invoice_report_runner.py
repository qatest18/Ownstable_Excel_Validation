"""Shared runner: login → open report → for each filter combo → UI vs Excel."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from playwright.sync_api import Page, sync_playwright

import config
from pages.invoice_report_page import InvoiceReportPage
from pages.login_page import LoginPage
from utils.invoice_report_writer import save_invoice_report
from utils.invoice_ui_excel_comparator import (
    ScenarioResult,
    compare_ui_to_excel,
    format_invoice_report_text,
)
from utils.browser_window import maximize_browser_window


@dataclass(frozen=True)
class FilterCombo:
    """One Platform Mode + Invoice Type combination to validate."""

    code: str  # short label e.g. M_Owner
    platform_mode: str | None  # "Managed" | "Invoicing Only" | None
    invoice_type: str | None  # "Owner Invoices" | "Service Provider Invoices" | None

    @property
    def scenario_label(self) -> str:
        parts = []
        if self.platform_mode:
            mode = "M" if self.platform_mode == InvoiceReportPage.MODE_MANAGED else "I"
            parts.append(f"Platform Mode={mode} ({self.platform_mode})")
        if self.invoice_type:
            parts.append(f"Invoice Type={self.invoice_type}")
        return " | ".join(parts) if parts else self.code


@dataclass(frozen=True)
class InvoiceReportSpec:
    part_name: str
    report_title: str
    slug: str
    nav_span: str
    key_column: str
    combos: tuple[FilterCombo, ...]
    use_filters_panel: bool = True
    expand_all_rows: bool = False
    hierarchy: str | None = None
    report_base_name: str = ""

    @property
    def base_name(self) -> str:
        return self.report_base_name or f"{self.part_name.lower()}_validation_report"


# --- Filter combo presets ---

M = InvoiceReportPage.MODE_MANAGED
I = InvoiceReportPage.MODE_INVOICING_ONLY
OWNER = InvoiceReportPage.TYPE_OWNER
SP = InvoiceReportPage.TYPE_SERVICE_PROVIDER

COMBOS_M_I_OWNER_SP = (
    FilterCombo("M_Owner", M, OWNER),
    FilterCombo("I_Owner", I, OWNER),
    FilterCombo("M_SP", M, SP),
    FilterCombo("I_SP", I, SP),
)

# Some reports lock Invoice Type (Owner report = owner only, SP report = SP only)
COMBOS_M_I_ONLY = (
    FilterCombo("M", M, None),
    FilterCombo("I", I, None),
)

COMBOS_OWNER_SP_ONLY = (
    FilterCombo("Owner", None, OWNER),
    FilterCombo("SP", None, SP),
)


REPORT_SPECS: dict[str, InvoiceReportSpec] = {
    "invoices_by_horse": InvoiceReportSpec(
        part_name="invoicesByHorse_part",
        report_title="Invoices by Horse",
        slug="invoices-by-horse",
        nav_span="Invoices by Horse",
        key_column="horse",
        combos=COMBOS_M_I_OWNER_SP,
        use_filters_panel=True,
        report_base_name="invoices_by_horse_validation_report",
    ),
    "invoice_summary_by_horse_extract": InvoiceReportSpec(
        part_name="invoiceSummaryByHorseExtract_part",
        report_title="Invoice Summary by Horse Extract",
        slug="invoice-summary-by-horse-extract",
        nav_span="Invoice Summary by Horse Extract",
        key_column="horse",
        combos=COMBOS_M_I_OWNER_SP,
        use_filters_panel=False,  # filters are on-page
        report_base_name="invoice_summary_by_horse_extract_validation_report",
    ),
    "invoices_by_owner": InvoiceReportSpec(
        part_name="invoicesByOwner_part",
        report_title="Invoices by Owner",
        slug="invoices-by-owner",
        nav_span="Invoices by Owner",
        key_column="owner",
        # UI has Platform Mode only; Invoice Type is implicitly Owner Invoices
        combos=COMBOS_M_I_ONLY,
        use_filters_panel=True,
        report_base_name="invoices_by_owner_validation_report",
    ),
    "invoices_by_service_provider": InvoiceReportSpec(
        part_name="invoicesByServiceProvider_part",
        report_title="Invoices by Service Provider",
        slug="invoices-by-service-provider",
        nav_span="Invoices by Service Provider",
        key_column="name",  # UI/Excel header is "Name"
        # UI has Platform Mode only; Invoice Type is implicitly Service Provider Invoices
        combos=COMBOS_M_I_ONLY,
        use_filters_panel=True,
        report_base_name="invoices_by_service_provider_validation_report",
    ),
    "invoices_by_location": InvoiceReportSpec(
        part_name="invoicesByLocation_part",
        report_title="Invoices by Location",
        slug="invoices-by-location",
        nav_span="Invoices by Location",
        key_column="fee code",
        combos=COMBOS_M_I_OWNER_SP,
        use_filters_panel=True,
        expand_all_rows=True,
        hierarchy="location",
        report_base_name="invoices_by_location_validation_report",
    ),
    "invoices_by_fee": InvoiceReportSpec(
        part_name="invoicesByFee_part",
        report_title="Invoices by Procedure and Fee",
        slug="invoices-by-fee",
        nav_span="Invoices by Procedure and Fee",
        key_column="procedure/fee code",
        combos=COMBOS_OWNER_SP_ONLY,
        use_filters_panel=True,
        expand_all_rows=True,
        report_base_name="invoices_by_fee_validation_report",
    ),
}


def run_invoice_report_validation(spec: InvoiceReportSpec) -> int:
    """Execute one report part; return 0 if all scenarios pass."""
    downloads_dir = config.DOWNLOADS_DIR / "invoice_reports" / spec.slug
    downloads_dir.mkdir(parents=True, exist_ok=True)

    results: list[ScenarioResult] = []

    with sync_playwright() as p:
        browser = p.chromium.launch(
            channel="chrome",
            headless=False,
            slow_mo=50,
            args=["--start-maximized"],
        )
        context = browser.new_context(accept_downloads=True, no_viewport=True)
        page = context.new_page()
        maximize_browser_window(page)
        page.set_default_timeout(60_000)

        LoginPage(page, config.BASE_URL).login(config.EMAIL, config.PASSWORD)
        print("Login successful.")

        report = InvoiceReportPage(page, config.BASE_URL)
        report.open_report(slug=spec.slug, nav_span=spec.nav_span)
        print(f"Opened: {spec.report_title}")

        for i, combo in enumerate(spec.combos, 1):
            label = combo.scenario_label
            print(f"\n[{i}/{len(spec.combos)}] {label}")

            report.apply_filters(
                platform_mode=combo.platform_mode,
                invoice_type=combo.invoice_type,
                use_filters_panel=spec.use_filters_panel,
            )

            headers, ui_rows = report.read_table_rows(
                expand_all=spec.expand_all_rows,
                hierarchy=spec.hierarchy,
            )
            print(f"  UI rows: {len(ui_rows)}")

            excel_path = report.export_excel(
                downloads_dir,
                filename_prefix=f"{combo.code}",
            )

            if excel_path is None:
                # Empty report: UI has no rows and Export is disabled
                result = ScenarioResult(scenario=label)
                result.ui_row_count = len(ui_rows)
                result.excel_row_count = 0
                result.excel_file = "(no export — no invoices)"
                if ui_rows:
                    result.passed = False
                    print("  FAILED — UI has rows but Export is disabled / empty")
                else:
                    result.checks.append(
                        "UI and Excel both empty (no data for selected filters)"
                    )
                    print("  PASSED — both empty (no data for selected filters)")
            else:
                print(f"  Excel: {excel_path.name}")
                result = compare_ui_to_excel(
                    scenario=label,
                    ui_headers=headers,
                    ui_rows=ui_rows,
                    excel_path=excel_path,
                    key_column=spec.key_column,
                )
                if result.passed:
                    print(f"  PASSED — {result.ui_row_count} rows match Excel")
                else:
                    print(
                        f"  FAILED — {len(result.mismatches)} field mismatch(es), "
                        f"{len(result.missing_in_excel)} missing in Excel, "
                        f"{len(result.missing_in_ui)} missing in UI"
                    )

            results.append(result)

        browser.close()

    report_paths = save_invoice_report(
        results,
        config.DOWNLOADS_DIR,
        part_name=spec.part_name,
        report_title=spec.report_title,
        base_name=spec.base_name,
    )
    print("\n" + format_invoice_report_text(
        results, part_name=spec.part_name, report_title=spec.report_title
    ))
    print("\nReports saved:")
    print(f"  TXT:  {report_paths['txt']}")
    print(f"  HTML: {report_paths['html']}")

    failed = [r for r in results if not r.passed]
    return 1 if failed else 0


def run_invoice_report_validation_on_page(
    page: Page,
    spec: InvoiceReportSpec,
) -> list[ScenarioResult]:
    """Pytest-friendly runner using an existing logged-in page."""
    downloads_dir = config.DOWNLOADS_DIR / "invoice_reports" / spec.slug
    downloads_dir.mkdir(parents=True, exist_ok=True)
    results: list[ScenarioResult] = []

    report = InvoiceReportPage(page, config.BASE_URL)
    report.open_report(slug=spec.slug, nav_span=spec.nav_span)

    for combo in spec.combos:
        report.apply_filters(
            platform_mode=combo.platform_mode,
            invoice_type=combo.invoice_type,
            use_filters_panel=spec.use_filters_panel,
        )
        headers, ui_rows = report.read_table_rows(
            expand_all=spec.expand_all_rows,
            hierarchy=spec.hierarchy,
        )
        excel_path = report.export_excel(
            downloads_dir, filename_prefix=f"{combo.code}"
        )
        if excel_path is None:
            result = ScenarioResult(scenario=combo.scenario_label)
            result.ui_row_count = len(ui_rows)
            result.excel_file = "(no export — no invoices)"
            if ui_rows:
                result.passed = False
            else:
                result.checks.append(
                    "UI and Excel both empty (no data for selected filters)"
                )
            results.append(result)
        else:
            results.append(
                compare_ui_to_excel(
                    scenario=combo.scenario_label,
                    ui_headers=headers,
                    ui_rows=ui_rows,
                    excel_path=excel_path,
                    key_column=spec.key_column,
                )
            )

    save_invoice_report(
        results,
        config.DOWNLOADS_DIR,
        part_name=spec.part_name,
        report_title=spec.report_title,
        base_name=spec.base_name,
    )
    return results
