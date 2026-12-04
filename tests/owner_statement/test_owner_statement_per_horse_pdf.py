"""Live UI-to-PDF validation for the owner statement Per Horse archive."""

from pathlib import Path

import pytest

from pages.owner_statement_page import OwnerStatementPage
from utils.owner_statement_export_validator import validate_per_horse_pdfs
from utils.owner_statement_test_support import run_owner_export_scenario


@pytest.mark.e2e
def test_owner_statement_per_horse_pdfs_match_latest_live_month(
    owner_statement_page: OwnerStatementPage,
    owner_statement_output_dir: Path,
) -> None:
    run_owner_export_scenario(
        owner_statement_page,
        owner_statement_output_dir,
        scenario="Per Horse PDF",
        folder_name="per_horse_pdf",
        report_name="owner_statement_per_horse_pdf_validation_report",
        button_selector=OwnerStatementPage.PER_HORSE_PDF_BUTTON,
        validator=lambda horses, download: validate_per_horse_pdfs(
            download.content_paths, horses
        ),
    )
