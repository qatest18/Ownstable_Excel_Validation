"""Live UI-to-Excel validation for the owner statement Summary export."""

from __future__ import annotations

from pathlib import Path

import pytest

from pages.owner_statement_page import OwnerStatementPage
from utils.owner_statement_report import (
    failed_owner_statement_report,
    save_owner_statement_report,
)
from utils.owner_statement_summary_validator import (
    SummaryValidation,
    read_summary_excel,
    validate_summary_against_ui,
)

REPORT_NAME = "owner_statement_summary_excel_validation_report"


@pytest.mark.e2e
def test_owner_statement_summary_excel_matches_latest_live_month(
    owner_statement_page: OwnerStatementPage,
    owner_statement_output_dir: Path,
) -> None:
    scenario_dir = owner_statement_output_dir / "summary_excel"
    scenario_dir.mkdir(parents=True, exist_ok=True)
    downloaded = None
    report: SummaryValidation

    try:
        ui_horses = owner_statement_page.capture_all_horses()
        downloaded = owner_statement_page.download_export(
            button_selector=OwnerStatementPage.SUMMARY_EXCEL_BUTTON,
            output_dir=scenario_dir,
        )
        excel_horses = read_summary_excel(downloaded.content_path)
        report = validate_summary_against_ui(ui_horses, excel_horses)
    except (OSError, ValueError, RuntimeError) as exc:
        report = failed_owner_statement_report("Summary Excel", exc)
        save_owner_statement_report(
            "Summary Excel",
            report,
            scenario_dir,
            base_name=REPORT_NAME,
            export_file=downloaded.original_path.name if downloaded else "",
        )
        raise

    paths = save_owner_statement_report(
        "Summary Excel",
        report,
        scenario_dir,
        base_name=REPORT_NAME,
        export_file=downloaded.content_path.name,
    )
    assert report.passed, (
        "Owner statement Summary Excel validation failed. "
        f"See {paths['txt']} and {paths['html']}."
    )
