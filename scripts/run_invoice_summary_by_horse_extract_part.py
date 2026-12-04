#!/usr/bin/env python3
"""invoiceSummaryByHorseExtract_part — UI vs Excel (4 filter combos)."""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from utils.invoice_report_runner import REPORT_SPECS, run_invoice_report_validation


def main() -> int:
    return run_invoice_report_validation(REPORT_SPECS["invoice_summary_by_horse_extract"])


if __name__ == "__main__":
    raise SystemExit(main())
