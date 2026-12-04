"""TXT and HTML reports for independent owner statement tests."""

from __future__ import annotations

from datetime import datetime
from html import escape
from pathlib import Path

from utils.html_report import render_report_page
from utils.owner_statement_summary_validator import (
    SummaryValidation,
    ValidationCheck,
)


def format_owner_statement_text(
    scenario: str, checks: list[ValidationCheck], *, export_file: str = ""
) -> str:
    passed = sum(check.passed for check in checks)
    lines = [
        "=" * 78,
        f"OWNER STATEMENT - {scenario.upper()} VALIDATION REPORT",
        "=" * 78,
        f"Export file: {export_file or '(not available)'}",
        f"Result: {passed}/{len(checks)} checks passed",
        "",
    ]
    for check in checks:
        scope = f" [{check.horse}]" if check.horse else ""
        status = "PASS" if check.passed else "FAIL"
        detail = f" — {check.detail}" if check.detail else ""
        lines.append(
            f"{status}{scope} {check.name}: expected {check.expected}; "
            f"actual {check.actual}{detail}"
        )
    return "\n".join(lines)


def format_owner_statement_html(
    scenario: str, checks: list[ValidationCheck], *, export_file: str = ""
) -> str:
    passed = sum(check.passed for check in checks)
    total = len(checks)
    rows = []
    for index, check in enumerate(checks, start=1):
        row_status = "pass" if check.passed else "fail"
        rows.append(
            f"<tr class='{row_status}'>"
            f"<td>{index}</td><td>{escape(check.horse)}</td>"
            f"<td>{escape(check.name)}</td>"
            f"<td>{escape(check.expected)}</td><td>{escape(check.actual)}</td>"
            f"<td>{escape(check.detail)}</td></tr>"
        )
    if not rows:
        rows.append(
            "<tr class='fail'><td colspan='6'>No checks were completed.</td></tr>"
        )
    generated = datetime.now().strftime("%d %b %Y, %I:%M %p")
    sections = f"""
    <section class="panel">
      <h2>Detailed checks</h2>
      <p class="section-description">Expected and actual export values for each horse and validation.</p>
      <p class="meta"><strong>Export:</strong> {escape(export_file or '(not available)')}</p>
      <div class="table-scroll"><table>
        <thead><tr><th>#</th><th>Horse</th><th>Check</th><th>Expected</th>
          <th>Actual</th><th>Detail</th></tr></thead>
        <tbody>{''.join(rows)}</tbody>
      </table></div>
    </section>
    """
    return render_report_page(
        title=f"Owner Statement — {scenario} Validation",
        description="Owner statement export validation",
        generated=generated,
        stats=[
            ("Passed checks", str(passed), "pass"),
            ("Failed checks", str(total - passed), "fail"),
            ("Checks recorded", str(total), "info"),
        ],
        outcomes=[
            ("Passed", passed, "pass"),
            ("Failed", total - passed, "fail"),
        ],
        sections=sections,
    )


def save_owner_statement_report(
    scenario: str,
    report: SummaryValidation,
    output_dir: Path,
    *,
    base_name: str,
    export_file: str = "",
) -> dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    txt_path = output_dir / f"{base_name}.txt"
    html_path = output_dir / f"{base_name}.html"
    txt_path.write_text(
        format_owner_statement_text(
            scenario, report.checks, export_file=export_file
        ),
        encoding="utf-8",
    )
    html_path.write_text(
        format_owner_statement_html(
            scenario, report.checks, export_file=export_file
        ),
        encoding="utf-8",
    )
    return {"txt": txt_path, "html": html_path}


def failed_owner_statement_report(
    scenario: str, error: Exception
) -> SummaryValidation:
    report = SummaryValidation()
    report.checks.append(
        ValidationCheck(
            name=f"{scenario} execution",
            passed=False,
            expected="complete live UI-to-export validation",
            actual=type(error).__name__,
            detail=str(error),
        )
    )
    return report
