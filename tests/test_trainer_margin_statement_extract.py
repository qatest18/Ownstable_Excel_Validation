"""Trainer Margin Statement Extract — workbook validation."""

from __future__ import annotations

import openpyxl
import pytest

from pages.trainer_margin_statement_page import TrainerMarginStatementPage
from utils.trainer_margin_validator import (
    format_trainer_margin_report,
    save_trainer_margin_report,
    validate_trainer_margin_workbook,
)


@pytest.mark.trainer_margin
@pytest.mark.e2e
def test_trainer_margin_statement_extract_excel_validation(logged_in_page, downloads_dir):
    report_page = TrainerMarginStatementPage(logged_in_page)
    report_page.open_extract_page()
    excel_path = report_page.download_all_providers_excel(downloads_dir)
    assert excel_path.exists(), f"Download failed: {excel_path}"

    results = validate_trainer_margin_workbook(excel_path)
    report_paths = save_trainer_margin_report(
        results, downloads_dir, excel_file=excel_path.name
    )
    report = format_trainer_margin_report(results, excel_file=excel_path.name)
    print(f"\n{report}")
    print(f"Reports saved: {report_paths}")
    assert all(result.passed for result in results), report


@pytest.mark.trainer_margin
def test_trainer_margin_workbook_validator(tmp_path):
    workbook_path = tmp_path / "trainer-margin.xlsx"
    _create_sample_workbook(workbook_path)

    results = validate_trainer_margin_workbook(workbook_path)
    reports = save_trainer_margin_report(
        results, tmp_path, excel_file=workbook_path.name
    )

    assert len(results) == 22
    assert all(result.passed for result in results), format_trainer_margin_report(results)
    assert reports["txt"].is_file()
    assert reports["html"].is_file()
    report_html = reports["html"].read_text(encoding="utf-8")
    assert "Mismatch Summary" in report_html
    assert "Detail by Service Provider" in report_html
    assert "22/22 checks passed" in report_html
    assert "class='card passed'" in report_html


@pytest.mark.trainer_margin
def test_trainer_margin_workbook_validator_with_one_provider(tmp_path):
    workbook_path = tmp_path / "trainer-margin-one-provider.xlsx"
    _create_sample_workbook(workbook_path)
    workbook = openpyxl.load_workbook(workbook_path)
    summary = workbook["Summary"]
    summary["A14"] = None
    summary["A27"] = None
    summary["B13"] = 30
    summary["B26"] = 66
    for row in (2, 3):
        workbook["Invoices"].cell(row, 4, "Provider One")
    for row in (2, 3, 4):
        workbook["Invoice Items"].cell(row, 3, "Provider One")
    workbook.save(workbook_path)

    results = validate_trainer_margin_workbook(workbook_path)

    assert len(results) == 18
    assert all(result.passed for result in results), format_trainer_margin_report(results)


@pytest.mark.trainer_margin
def test_trainer_margin_workbook_validator_reports_mismatches(tmp_path):
    workbook_path = tmp_path / "trainer-margin-invalid.xlsx"
    _create_sample_workbook(workbook_path)
    workbook = openpyxl.load_workbook(workbook_path)
    workbook["Invoices"]["Q2"] = 23
    workbook.save(workbook_path)

    results = validate_trainer_margin_workbook(workbook_path)

    gross_check = next(
        result
        for result in results
        if result.name.startswith("Invoices Total Gross Amount")
    )
    assert not gross_check.passed
    reports = save_trainer_margin_report(
        results, tmp_path, excel_file=workbook_path.name
    )
    report_html = reports["html"].read_text(encoding="utf-8")
    assert "FAILED" in report_html
    assert "class='card failed'" in report_html
    assert "<tr class='fail'>" in report_html


@pytest.mark.trainer_margin
def test_trainer_margin_invoice_items_trainer_amount_mismatch(tmp_path):
    workbook_path = tmp_path / "trainer-margin-items-invalid.xlsx"
    _create_sample_workbook(workbook_path)
    workbook = openpyxl.load_workbook(workbook_path)
    workbook["Invoice Items"]["H2"] = 9
    workbook.save(workbook_path)

    results = validate_trainer_margin_workbook(workbook_path)

    item_check = next(
        result
        for result in results
        if result.name.startswith("Invoice Items Trainer Amount")
    )
    assert not item_check.passed


def _create_sample_workbook(path):
    workbook = openpyxl.Workbook()
    summary = workbook.active
    summary.title = "Summary"
    summary["A1"] = "Trainer Margin Statement Summary"
    for cell, value in {
        "B5": 2,
        "B6": 3,
        "A8": "Total Cost Amount",
        "B8": 60,
        "A9": "Total Trainer Amount",
        "B9": 30,
        "A10": "Total GST",
        "B10": 6,
        "A11": "Total Gross Amount",
        "B11": 66,
    }.items():
        summary[cell] = value
    summary["A13"] = "Trainer Amount - Provider One"
    summary["B13"] = 10
    summary["A14"] = "Trainer Amount - Provider Two"
    summary["B14"] = 20
    summary["A26"] = "Gross Amount - Provider One"
    summary["B26"] = 22
    summary["A27"] = "Gross Amount - Provider Two"
    summary["B27"] = 44

    invoices = workbook.create_sheet("Invoices")
    invoice_headers = [None] * 17
    invoice_headers[0] = "Invoice ID"
    invoice_headers[3] = "Service Provider"
    invoice_headers[12:17] = [
        "Item Count",
        "Total Cost",
        "Trainer Amount",
        "GST",
        "Gross Amount",
    ]
    invoices.append(invoice_headers)
    for invoice_id, provider, item_count, cost, trainer, gst, gross in [
        (101, "Provider One", 1, 20, 10, 2, 22),
        (102, "Provider Two", 2, 40, 20, 4, 44),
    ]:
        row = [None] * 17
        row[0], row[3] = invoice_id, provider
        row[12:17] = [item_count, cost, trainer, gst, gross]
        invoices.append(row)

    items = workbook.create_sheet("Invoice Items")
    item_headers = ["Invoice Item ID", "Invoice ID", "Service Provider", None, None, None,
                    "Total Cost", "Trainer Amount", "GST", "Gross Amount"]
    items.append(item_headers)
    items.append([1001, 101, "Provider One", None, None, None, 20, 10, 2, 22])
    items.append([1002, 102, "Provider Two", None, None, None, 20, 10, 2, 22])
    items.append([1003, 102, "Provider Two", None, None, None, 20, 10, 2, 22])
    workbook.save(path)
