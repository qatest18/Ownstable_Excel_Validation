"""Live UI-to-PDF validation for the owner statement Summary export."""

from pathlib import Path

import pytest

from pages.owner_statement_page import OwnerStatementPage
from utils.owner_statement_export_validator import validate_summary_pdf
from utils.owner_statement_test_support import run_owner_export_scenario


@pytest.mark.e2e
def test_owner_statement_summary_pdf_matches_latest_live_month(
    owner_statement_page: OwnerStatementPage,
    owner_statement_output_dir: Path,
) -> None:
    run_owner_export_scenario(
        owner_statement_page,
        owner_statement_output_dir,
        scenario="Summary PDF",
        folder_name="summary_pdf",
        report_name="owner_statement_summary_pdf_validation_report",
        button_selector=OwnerStatementPage.SUMMARY_PDF_BUTTON,
        validator=lambda horses, download: validate_summary_pdf(
            download.content_path, horses
        ),
    )
