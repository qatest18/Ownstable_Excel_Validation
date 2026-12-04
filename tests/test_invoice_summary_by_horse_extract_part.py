"""invoiceSummaryByHorseExtract_part — UI vs Excel."""

from __future__ import annotations

import pytest

from utils.invoice_report_runner import REPORT_SPECS, run_invoice_report_validation_on_page
from utils.invoice_ui_excel_comparator import format_invoice_report_text


@pytest.mark.invoice_summary_by_horse_extract
@pytest.mark.e2e
def test_invoice_summary_by_horse_extract_ui_vs_excel(logged_in_page):
    spec = REPORT_SPECS["invoice_summary_by_horse_extract"]
    results = run_invoice_report_validation_on_page(logged_in_page, spec)
    failed = [r for r in results if not r.passed]
    assert not failed, format_invoice_report_text(
        results, part_name=spec.part_name, report_title=spec.report_title
    )
