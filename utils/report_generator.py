"""Generate TXT and HTML validation reports."""

from __future__ import annotations

from datetime import datetime
from html import escape
from pathlib import Path

from utils.excel_validator import ValidationResult, collect_all_mismatches, format_mismatch_report
from utils.html_report import render_report_page


def format_html_validation_report(
    results: list[ValidationResult],
    *,
    excel_file: str | None = None,
) -> str:
    passed = sum(1 for r in results if r.passed)
    total = len(results)
    all_mismatches = collect_all_mismatches(results)
    generated = datetime.now().strftime("%d %b %Y, %I:%M %p")
    mismatch_rows = ""
    if all_mismatches:
        rows = []
        for i, m in enumerate(all_mismatches, 1):
            rows.append(
                f"<tr class='fail-row'>"
                f"<td>{i}</td>"
                f"<td><strong>{escape(m.provider)}</strong></td>"
                f"<td>{escape(m.field)}</td>"
                f"<td>{escape(m.source)}</td>"
                f"<td class='actual'>{escape(m.actual)}</td>"
                f"<td class='expected'>{escape(m.expected)}</td>"
                f"</tr>"
            )
        mismatch_rows = "\n".join(rows)
    else:
        mismatch_rows = (
            "<tr><td colspan='6' class='no-mismatch'>"
            "No mismatches — all service providers match Summary."
            "</td></tr>"
        )

    provider_cards = []
    for result in results:
        status = "passed" if result.passed else "failed"
        status_label = "PASSED" if result.passed else "FAILED"

        mismatch_items = "".join(
            f"<li class='mismatch-item'>"
            f"<strong>{escape(m.field)}</strong> does not match Summary — "
            f"{escape(m.source)} has <span class='actual'>{escape(m.actual)}</span>, "
            f"Summary has <span class='expected'>{escape(m.expected)}</span>"
            f"</li>"
            for m in result.mismatches
        )
        pass_items = "".join(
            f"<li class='pass-item'>{escape(check)}</li>" for check in result.checks
        )

        mismatch_block = (
            f"<div class='mismatch-block'><h4>Mismatches</h4><ul>{mismatch_items}</ul></div>"
            if mismatch_items
            else ""
        )
        provider_cards.append(
            f"""
            <section class="provider-card {status}">
              <header>
                <h3>{escape(result.provider)}</h3>
                <span class="badge {status}">{status_label}</span>
              </header>
              {mismatch_block}
              <div class="checks-block">
                <h4>Verified checks</h4>
                <ul>{pass_items}</ul>
              </div>
            </section>
            """
        )

    check_count = sum(len(result.checks) + len(result.mismatches) for result in results)
    excel_info = (
        f"<p class='meta'><strong>Excel file:</strong> {escape(excel_file)}</p>"
        if excel_file
        else ""
    )
    sections = f"""
    <section class="panel">
      <h2>Mismatch Summary</h2>
      <p class="section-description">Differences between provider sheets and the Summary worksheet.</p>
      {excel_info}
      <div class="table-scroll"><table>
        <thead><tr><th>#</th><th>Service Provider</th><th>Field</th><th>Source</th>
          <th>Actual Value</th><th>Summary Value</th></tr></thead>
        <tbody>{mismatch_rows}</tbody>
      </table></div>
    </section>
    <section class="panel">
      <h2>Detail by Service Provider</h2>
      <p class="section-description">Recorded checks and mismatches for each service provider.</p>
      {''.join(provider_cards)}
    </section>
    """
    return render_report_page(
        title="Service Provider Statement — Excel Validation",
        description="Read-only workbook consistency checks",
        generated=generated,
        stats=[
            ("Passed providers", str(passed), "pass"),
            ("Failed providers", str(total - passed), "fail"),
            ("Checks recorded", str(check_count), "info"),
            ("Service providers", str(total), "info"),
        ],
        outcomes=[
            ("Passed", passed, "pass"),
            ("Failed", total - passed, "fail"),
        ],
        sections=sections,
    )


def save_validation_reports(
    results: list[ValidationResult],
    output_dir: Path,
    *,
    excel_file: str | None = None,
    base_name: str = "excel_validation_report",
) -> dict[str, Path]:
    """Save both TXT and HTML validation reports. Returns paths."""
    output_dir.mkdir(parents=True, exist_ok=True)
    txt_path = output_dir / f"{base_name}.txt"
    html_path = output_dir / f"{base_name}.html"

    txt_path.write_text(format_mismatch_report(results), encoding="utf-8")
    html_path.write_text(
        format_html_validation_report(results, excel_file=excel_file),
        encoding="utf-8",
    )
    return {"txt": txt_path, "html": html_path}


def save_validation_report(results: list[ValidationResult], output_path: Path) -> Path:
    """Save TXT report (backward compatible). Also writes HTML alongside."""
    paths = save_validation_reports(
        results,
        output_path.parent,
        base_name=output_path.stem,
    )
    return paths["txt"]
