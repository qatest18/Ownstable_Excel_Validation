"""Isolated TEST-only fixtures for owner statement exports."""

from __future__ import annotations

from pathlib import Path

import pytest
from dotenv import dotenv_values
from playwright.sync_api import Error as PlaywrightError, Page

from pages.login_page import LoginPage
from pages.owner_statement_page import OwnerStatementPage
from utils.owner_statement_report import (
    failed_owner_statement_report,
    save_owner_statement_report,
)

PROJECT_ROOT = Path(__file__).resolve().parents[2]
TEST_BASE_URL = "https://test.ownstable.horse"
TEST_CREDENTIALS_FILE = PROJECT_ROOT / ".env.owner_statement_test"
REPORT_SPECS = {
    "test_owner_statement_summary_excel_matches_latest_live_month": (
        "Summary Excel",
        "summary_excel",
        "owner_statement_summary_excel_validation_report",
    ),
    "test_owner_statement_summary_pdf_matches_latest_live_month": (
        "Summary PDF",
        "summary_pdf",
        "owner_statement_summary_pdf_validation_report",
    ),
    "test_owner_statement_detailed_pdf_matches_latest_live_month": (
        "Detailed PDF",
        "detailed_pdf",
        "owner_statement_detailed_pdf_validation_report",
    ),
    "test_owner_statement_per_horse_pdfs_match_latest_live_month": (
        "Per Horse PDF",
        "per_horse_pdf",
        "owner_statement_per_horse_pdf_validation_report",
    ),
    "test_owner_statement_detailed_excel_matches_latest_live_month": (
        "Detailed Excel",
        "detailed_excel",
        "owner_statement_detailed_excel_validation_report",
    ),
    "test_owner_statement_pivot_excel_matches_latest_live_month": (
        "Pivot Excel",
        "pivot_excel",
        "owner_statement_pivot_excel_validation_report",
    ),
}


@pytest.fixture(scope="session")
def owner_statement_test_credentials() -> tuple[str, str]:
    values = dotenv_values(TEST_CREDENTIALS_FILE)
    email = values.get("OWNER_STATEMENT_TEST_EMAIL")
    password = values.get("OWNER_STATEMENT_TEST_PASSWORD")
    if not email or not password:
        raise RuntimeError(
            "Set OWNER_STATEMENT_TEST_EMAIL and OWNER_STATEMENT_TEST_PASSWORD "
            "in the ignored .env.owner_statement_test file."
        )
    return email, password


@pytest.fixture
def owner_statement_page(
    page: Page,
    request: pytest.FixtureRequest,
    owner_statement_test_credentials: tuple[str, str],
    owner_statement_output_dir: Path,
) -> OwnerStatementPage:
    if TEST_BASE_URL != "https://test.ownstable.horse":
        raise RuntimeError("Owner statement tests are restricted to TEST.")
    email, password = owner_statement_test_credentials
    try:
        LoginPage(page, TEST_BASE_URL).login(email, password)
        owner_page = OwnerStatementPage(page)
        owner_page.open_latest_live_month()
        return owner_page
    except (OSError, ValueError, RuntimeError, PlaywrightError) as exc:
        spec = REPORT_SPECS.get(request.node.name.split("[", 1)[0])
        if spec is not None:
            scenario, folder_name, report_name = spec
            scenario_dir = owner_statement_output_dir / folder_name
            report = failed_owner_statement_report(scenario, exc)
            save_owner_statement_report(
                scenario,
                report,
                scenario_dir,
                base_name=report_name,
            )
        raise


@pytest.fixture
def owner_statement_output_dir() -> Path:
    output = PROJECT_ROOT / "downloads" / "owner_statement_test"
    output.mkdir(parents=True, exist_ok=True)
    return output
