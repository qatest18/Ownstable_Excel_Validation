from utils.excel_validator import ValidationResult
from utils.html_report import render_report_page
from utils.invoice_report_writer import format_invoice_report_html
from utils.invoice_ui_excel_comparator import ScenarioResult
from utils.owner_statement_report import format_owner_statement_html
from utils.owner_statement_summary_validator import ValidationCheck
from utils.part_b_comparator import ProviderUIResult
from utils.part_b_report import format_part_b_html_report
from utils.part_c_report import format_part_c_html_report
from utils.report_generator import format_html_validation_report
from utils.trainer_margin_validator import (
    TrainerMarginCheck,
    format_trainer_margin_html_report,
)


def test_html_report_generators_use_the_shared_report_layout() -> None:
    provider_result = ProviderUIResult(
        provider="Provider One",
        checks=["UI rows match Excel"],
    )
    invoice_result = ScenarioResult(
        scenario="Managed + Owner",
        checks=["UI rows match Excel"],
    )
    owner_check = ValidationCheck(
        name="Gross amount",
        passed=True,
        expected="$10.00",
        actual="$10.00",
        horse="Horse One",
    )
    trainer_check = TrainerMarginCheck(
        name="Gross total",
        expected=10,
        actual=10,
        passed=True,
    )

    reports = [
        format_html_validation_report(
            [ValidationResult(provider="Provider One", checks=["Workbook matches"])]
        ),
        format_part_b_html_report([provider_result]),
        format_part_c_html_report([provider_result]),
        format_invoice_report_html(
            [invoice_result],
            part_name="Invoices by Horse",
            report_title="UI vs Excel",
        ),
        format_owner_statement_html("Summary Excel", [owner_check]),
        format_trainer_margin_html_report([trainer_check], excel_file="report.xlsx"),
    ]

    for report in reports:
        assert "Quality assurance · validation report" in report
        assert "summary-grid" in report
        assert "Check distribution" in report
        assert "table-scroll" in report
        assert "report-header" in report


def test_shared_html_layout_escapes_report_metadata() -> None:
    report = render_report_page(
        title="<unsafe title>",
        description="Validation <details>",
        generated="today",
        stats=[("Checks", "1", "info")],
        outcomes=[("Passed", 1, "pass")],
        sections="<section class='panel'>Details</section>",
    )

    assert "&lt;unsafe title&gt;" in report
    assert "Validation &lt;details&gt;" in report
