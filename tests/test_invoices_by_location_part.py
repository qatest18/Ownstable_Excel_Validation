"""invoicesByLocation_part — UI vs Excel for Invoices by Location."""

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


@pytest.mark.invoices_by_location
@pytest.mark.e2e
def test_invoices_by_location_ui_vs_excel(logged_in_page):
    spec = REPORT_SPECS["invoices_by_location"]
    results = run_invoice_report_validation_on_page(logged_in_page, spec)
    failed = [r for r in results if not r.passed]
    assert not failed, format_invoice_report_text(
        results, part_name=spec.part_name, report_title=spec.report_title
    )


def test_location_comparison_preserves_state_and_duplicate_fee_rows(
    tmp_path: Path,
) -> None:
    excel_path = tmp_path / "invoices-by-location.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(
        [
            "State",
            "Location Name",
            "Fee Group",
            "Fee Code",
            "Fee Name",
            "# of Fee occurrences",
            "GST",
            "Gross Amount Incl. GST",
        ]
    )
    worksheet.append(
        ["NSW", "Chris Waller Racing", "Health", "CHEA003", "Physio Stretch", 10, 4.72, 51.80]
    )
    worksheet.append(
        [
            "VIC",
            "Chris Waller Racing",
            "Health",
            "CHEA003",
            "Icing, Aqua and Treadmill",
            63,
            58.38,
            643.02,
        ]
    )
    worksheet.append(
        ["NSW", "Chris Waller Racing", "Racing Expenses", "SYS-NOM", "Nomination fee", 6, 85, 935]
    )
    worksheet.append(
        ["NSW", "Chris Waller Racing", "Racing Expenses", "SYS-NOM", "Nomination fee", 8, 195, 2145]
    )
    workbook.save(excel_path)

    ui_headers = [
        "State",
        "Location Name",
        "Fee Group",
        "Fee Code",
        "Fee Name",
        "# of Fee occurrences",
        "GST",
        "Gross Amount Incl. GST",
    ]
    ui_rows = [
        {
            "state": "NSW",
            "location name": "Chris Waller Racing",
            "fee group": "Racing Expenses",
            "fee code": "SYS-NOM",
            "fee name": "Nomination fee",
            "# of fee occurrences": "8",
            "gst": "$195.00",
            "gross amount incl. gst": "$2,145.00",
        },
        {
            "state": "VIC",
            "location name": "Chris Waller Racing",
            "fee group": "Health",
            "fee code": "CHEA003",
            "fee name": "Icing, Aqua and Treadmill",
            "# of fee occurrences": "63",
            "gst": "$58.38",
            "gross amount incl. gst": "$643.02",
        },
        {
            "state": "NSW",
            "location name": "Chris Waller Racing",
            "fee group": "Health",
            "fee code": "CHEA003",
            "fee name": "Physio Stretch",
            "# of fee occurrences": "10",
            "gst": "$4.72",
            "gross amount incl. gst": "$51.80",
        },
        {
            "state": "NSW",
            "location name": "Chris Waller Racing",
            "fee group": "Racing Expenses",
            "fee code": "SYS-NOM",
            "fee name": "Nomination fee",
            "# of fee occurrences": "6",
            "gst": "$85.00",
            "gross amount incl. gst": "$935.00",
        },
    ]

    result = compare_ui_to_excel(
        scenario="Managed Owner Invoices",
        ui_headers=ui_headers,
        ui_rows=ui_rows,
        excel_path=excel_path,
        key_column="fee code",
    )

    assert result.passed
    assert not result.mismatches
    assert not result.missing_in_excel
    assert not result.missing_in_ui


def test_location_table_rows_retain_the_current_state(monkeypatch) -> None:
    class CellRow:
        def __init__(self, values: list[str]) -> None:
            self.values = values

        def locator(self, _selector: str):
            return self

        def all_inner_texts(self) -> list[str]:
            return self.values

    class BodyRows:
        def __init__(self, rows: list[list[str]]) -> None:
            self.rows = rows

        def count(self) -> int:
            return len(self.rows)

        def nth(self, index: int) -> CellRow:
            return CellRow(self.rows[index])

    class Table:
        def __init__(self) -> None:
            self.headers = CellRow(
                ["Fee", "# of Fee occurrences", "GST", "Gross Amount Incl. GST"]
            )
            self.body = BodyRows(
                [
                    ["NSW", "", "", ""],
                    ["Chris Waller Racing", "", "", ""],
                    ["Health · CHEA003\nPhysio Stretch", "10", "$4.72", "$51.80"],
                ]
            )

        def locator(self, selector: str):
            return self.headers if selector == "thead th" else self.body

    class FakePage:
        def locator(self, _selector: str) -> Table:
            return table

    class Expectation:
        def to_be_visible(self, **_kwargs) -> None:
            return None

    table = Table()
    monkeypatch.setattr("pages.invoice_report_page.expect", lambda _locator: Expectation())
    report = InvoiceReportPage(FakePage(), "")
    monkeypatch.setattr(report, "wait_for_table_or_empty", lambda: False)

    headers, rows = report.read_table_rows(hierarchy="location")

    assert headers[0] == "State"
    assert rows[0]["state"] == "NSW"
    assert rows[0]["location name"] == "Chris Waller Racing"
