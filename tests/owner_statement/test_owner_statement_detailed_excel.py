"""Live UI-to-Excel validation for the owner statement Detailed export."""

from pathlib import Path

import pytest

from pages.owner_statement_page import OwnerStatementPage
from utils.owner_statement_export_validator import validate_detailed_excel
from utils.owner_statement_test_support import run_owner_export_scenario


@pytest.mark.e2e
def test_owner_statement_detailed_excel_matches_latest_live_month(
    owner_statement_page: OwnerStatementPage,
    owner_statement_output_dir: Path,
) -> None:
    run_owner_export_scenario(
        owner_statement_page,
        owner_statement_output_dir,
        scenario="Detailed Excel",
        folder_name="detailed_excel",
        report_name="owner_statement_detailed_excel_validation_report",
        button_selector=OwnerStatementPage.DETAILED_EXCEL_BUTTON,
        validator=lambda horses, download: validate_detailed_excel(
            download.content_path, horses
        ),
    )
