"""invoicesByFee_part — UI vs Excel for Invoices by Procedure and Fee."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook

from pages.invoice_report_page import InvoiceReportPage
from utils.invoice_report_runner import REPORT_SPECS, run_invoice_report_validation_on_page
from utils.invoice_ui_excel_comparator import (
    compare_ui_to_excel,
    format_invoice_report_text,
)


@pytest.mark.invoices_by_fee
@pytest.mark.e2e
def test_invoices_by_fee_ui_vs_excel(logged_in_page):
    spec = REPORT_SPECS["invoices_by_fee"]
    results = run_invoice_report_validation_on_page(logged_in_page, spec)
    failed = [r for r in results if not r.passed]
    assert not failed, format_invoice_report_text(
        results, part_name=spec.part_name, report_title=spec.report_title
    )


def test_invoice_fee_amounts_sum_matching_excel_detail_rows(
    tmp_path: Path,
) -> None:
    excel_path = tmp_path / "invoice-fee.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "Procedure/Fee Code",
            "Service Provider",
            "Procedure/Fee Name",
            "# of Fee occurrences",
            "Cost Before Discount",
            "Discount",
            "Cost",
            "GST",
            "Gross Amount",
        ]
    )
    worksheet.append([
        "CHEA005", "Chris Waller Racing", "Beach Trip", 4, 606.76, 0, 606.76,
        60.68, 667.44,
    ])
    worksheet.append([
        "CHEA005", "Chris Waller Racing", "Beach Trip", 1, 162.92, 0, 162.92,
        16.29, 179.21,
    ])
    worksheet.append([
        "CHEA005", "Chris Waller Racing", "Beach Trip", 2, 174.03, -19.81, 154.22,
        15.42, 169.64,
    ])
    worksheet.append(
        ["CHEA005", "Chris Waller Racing", "Other Fee", 1, 5, 0, 5, 0.5, 5.5]
    )
    workbook.save(excel_path)

    result = compare_ui_to_excel(
        scenario="Owner Invoices",
        ui_headers=[
            "Procedure/Fee Code",
            "Service Provider",
            "Cost Before Discount",
            "Discount",
            "Cost",
            "GST",
            "Gross Amount",
        ],
        ui_rows=[
            {
                "procedure/fee code": "CHEA005",
                "service provider": "Chris Waller Racing",
                "procedure/fee name": "Beach Trip",
                "# of fee occurrences": "7",
                "cost before discount": "$943.71",
                "discount": "($19.81)",
                "cost": "$923.90",
                "gst": "$92.39",
                "gross amount": "$1,016.29",
            }
        ],
        excel_path=excel_path,
        key_column="procedure/fee code",
    )

    assert result.passed
    assert not result.mismatches


def test_invoice_export_destination_is_unique_and_keeps_extension(
    tmp_path: Path,
) -> None:
    first = InvoiceReportPage._unique_download_path(
        tmp_path, "Owner_Invoices-by-Fee-2026-12-04.xlsx"
    )
    second = InvoiceReportPage._unique_download_path(
        tmp_path, "Owner_Invoices-by-Fee-2026-12-04.xlsx"
    )

    assert first != second
    assert first.parent == tmp_path
    assert first.suffix == ".xlsx"
    assert first.name.startswith("Owner_Invoices-by-Fee-2026-12-04_")
