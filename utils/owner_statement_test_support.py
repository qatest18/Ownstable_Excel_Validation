"""Shared execution/report handling for independent owner export tests."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

from playwright.sync_api import Error as PlaywrightError

from pages.owner_statement_page import (
    HorseStatement,
    OwnerStatementPage,
    StatementDownload,
)
from utils.owner_statement_report import (
    failed_owner_statement_report,
    save_owner_statement_report,
)
from utils.owner_statement_summary_validator import SummaryValidation


ExportValidator = Callable[
    [list[HorseStatement], StatementDownload],
    SummaryValidation,
]


def run_owner_export_scenario(
    owner_statement_page: OwnerStatementPage,
    owner_statement_output_dir: Path,
    *,
    scenario: str,
    folder_name: str,
    report_name: str,
    button_selector: str,
    validator: ExportValidator,
) -> None:
    scenario_dir = owner_statement_output_dir / folder_name
    scenario_dir.mkdir(parents=True, exist_ok=True)
    downloaded: StatementDownload | None = None
    try:
        ui_horses = owner_statement_page.capture_all_horses()
        downloaded = owner_statement_page.download_export(
            button_selector=button_selector,
            output_dir=scenario_dir,
        )
        report = validator(ui_horses, downloaded)
    except (OSError, ValueError, RuntimeError, PlaywrightError) as exc:
        report = failed_owner_statement_report(scenario, exc)
        paths = save_owner_statement_report(
            scenario,
            report,
            scenario_dir,
            base_name=report_name,
            export_file=downloaded.original_path.name if downloaded else "",
        )
        raise AssertionError(
            f"{scenario} execution failed. See {paths['txt']} and {paths['html']}."
        ) from exc

    paths = save_owner_statement_report(
        scenario,
        report,
        scenario_dir,
        base_name=report_name,
        export_file=downloaded.original_path.name,
    )
    assert report.passed, (
        f"Owner statement {scenario} validation failed. "
        f"See {paths['txt']} and {paths['html']}."
    )
