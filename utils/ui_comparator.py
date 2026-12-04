"""Compare Provider Statement UI totals with Excel Summary values."""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from config import CURRENCY_TOLERANCE
from utils.excel_validator import Mismatch, ProviderSummary, read_summary_sheet
from utils.value_comparison import compare_values
import openpyxl

FIELD_LABELS = {
    "invoices_count": "Invoices Count",
    "provider_invoice_amount": "Provider Invoice Amount (Gross Total)",
    "ownstable_invoice_amount": "Ownstable Invoice Amount",
    "net_amount": "Net Amount (Payable Total)",
}


@dataclass
class UIComparisonResult:
    provider: str
    passed: bool = True
    checks: list[str] = field(default_factory=list)
    mismatches: list[Mismatch] = field(default_factory=list)

    def add_pass(self, msg: str) -> None:
        self.checks.append(msg)

    def add_mismatch(
        self,
        field: str,
        expected,
        actual,
        source: str = "UI",
        *,
        is_currency: bool = False,
        reason: str = "values differ after normalization",
    ) -> None:
        if is_currency:
            exp_fmt = f"${float(expected):,.2f}"
            act_fmt = f"${float(actual):,.2f}"
        else:
            exp_fmt = str(expected)
            act_fmt = str(actual)
        self.mismatches.append(
            Mismatch(
                provider=self.provider,
                field=field,
                expected=exp_fmt,
                actual=act_fmt,
                source=source,
                reason=reason,
            )
        )
        self.passed = False

    @property
    def errors(self) -> list[str]:
        return [m.message() for m in self.mismatches]


def get_summary_for_provider(excel_path: Path, provider_name: str) -> ProviderSummary | None:
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    for summary in read_summary_sheet(wb):
        if summary.name.lower() == provider_name.lower():
            return summary
    return None


def compare_ui_to_excel(
    provider_name: str,
    excel_path: Path,
    ui_totals: dict,
) -> UIComparisonResult:
    """
    Part B: Compare UI totals to Excel Summary for a service provider.

    UI fields:
    - invoices_count vs Summary.invoices_count
    - provider_invoice_amount vs Summary.gross_total (S inv amt)
    - ownstable_invoice_amount vs Summary.gross_total - Summary.payable_total (X inv amt)
    - net_amount vs Summary.payable_total (S - X)
    """
    result = UIComparisonResult(provider=provider_name)
    summary = get_summary_for_provider(excel_path, provider_name)

    if not summary:
        result.add_mismatch(
            "Service Provider",
            expected="listed on Summary sheet",
            actual=f"'{provider_name}' not found",
            source="Excel Summary",
        )
        return result

    expected_ownstable = summary.gross_total - summary.payable_total

    comparisons = [
        ("invoices_count", "Invoices Count", summary.invoices_count, False),
        ("provider_invoice_amount", FIELD_LABELS["provider_invoice_amount"], summary.gross_total, True),
        ("ownstable_invoice_amount", FIELD_LABELS["ownstable_invoice_amount"], expected_ownstable, True),
        ("net_amount", FIELD_LABELS["net_amount"], summary.payable_total, True),
    ]

    for ui_key, label, expected, is_currency in comparisons:
        actual = ui_totals.get(ui_key)
        comparison = compare_values(
            expected,
            actual,
            kind="amount" if is_currency else "number",
            allow_zero_missing=True,
            tolerance=Decimal(str(CURRENCY_TOLERANCE)),
        )
        if comparison.equal:
            result.add_pass(f"{label} matches Summary ({actual})")
        else:
            result.add_mismatch(
                label,
                expected=expected,
                actual="not found on page" if actual is None else actual,
                source="UI",
                is_currency=is_currency,
                reason=comparison.reason,
            )

    return result


def format_ui_mismatch_report(results: list[UIComparisonResult]) -> str:
    lines: list[str] = []
    passed = sum(1 for r in results if r.passed)
    all_mismatches: list[Mismatch] = []
    for r in results:
        all_mismatches.extend(r.mismatches)

    lines.append("=" * 72)
    lines.append("PROVIDER STATEMENT UI vs EXCEL — COMPARISON REPORT")
    lines.append("=" * 72)
    lines.append(f"Result: {passed}/{len(results)} service providers passed")
    lines.append("")

    if all_mismatches:
        lines.append("MISMATCHES (UI does not match Excel Summary):")
        lines.append("-" * 72)
        for i, m in enumerate(all_mismatches, 1):
            lines.append(f"  {i}. {m.message()}")
        lines.append("-" * 72)
        lines.append("")

    for result in results:
        status = "PASSED" if result.passed else "FAILED"
        lines.append(f"[{status}] {result.provider}")
        for m in result.mismatches:
            lines.append(f"  ✗ {m.field}: {m.source} = {m.actual} | Summary = {m.expected}")
        for check in result.checks:
            lines.append(f"  ✓ {check}")
        lines.append("")

    return "\n".join(lines)


def print_ui_comparison_report(results: list[UIComparisonResult]) -> None:
    print(format_ui_mismatch_report(results))
