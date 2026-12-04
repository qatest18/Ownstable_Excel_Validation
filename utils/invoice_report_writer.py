"""Save TXT + HTML reports for invoice Business Report validations."""

from __future__ import annotations

from datetime import datetime
from html import escape
from pathlib import Path

from utils.html_report import render_report_page
from utils.invoice_ui_excel_comparator import (
    ScenarioResult,
    format_invoice_report_text,
)


def format_invoice_report_html(
    results: list[ScenarioResult],
    *,
    part_name: str,
    report_title: str,
) -> str:
    passed = sum(1 for r in results if r.passed)
    total = len(results)
    generated = datetime.now().strftime("%d %b %Y, %I:%M %p")

    mismatch_rows: list[str] = []
    n = 1
    for r in results:
        for m in r.mismatches:
            mismatch_rows.append(
                f"<tr class='fail'><td>{n}</td><td>{escape(r.scenario)}</td>"
                f"<td>{escape(m.row_key)}</td><td>{escape(m.field)}</td>"
                f"<td class='actual'>{escape(m.ui_value)}</td>"
                f"<td class='expected'>{escape(m.excel_value)}</td></tr>"
            )
            n += 1
        for key in r.missing_in_excel:
            mismatch_rows.append(
                f"<tr class='fail'><td>{n}</td><td>{escape(r.scenario)}</td>"
                f"<td>{escape(key)}</td><td>Missing in Excel</td>"
                f"<td colspan='2'>Row in UI but not in Excel</td></tr>"
            )
            n += 1
        for key in r.missing_in_ui:
            mismatch_rows.append(
                f"<tr class='fail'><td>{n}</td><td>{escape(r.scenario)}</td>"
                f"<td>{escape(key)}</td><td>Missing in UI</td>"
                f"<td colspan='2'>Row in Excel but not in UI</td></tr>"
            )
            n += 1

    if not mismatch_rows:
        mismatch_rows.append(
            "<tr><td colspan='6' class='ok'>No mismatches — UI matches Excel.</td></tr>"
        )

    cards = []
    for r in results:
        status = "passed" if r.passed else "failed"
        label = "PASSED" if r.passed else "FAILED"
        items = "".join(f"<li class='bad'>{escape(m.message())}</li>" for m in r.mismatches)
        items += "".join(
            f"<li class='bad'>{escape(key)} missing from Excel</li>"
            for key in r.missing_in_excel
        )
        items += "".join(
            f"<li class='bad'>{escape(key)} missing from UI</li>"
            for key in r.missing_in_ui
        )
        ok = "".join(f"<li class='good'>{escape(c)}</li>" for c in r.checks)
        cards.append(
            f"<section class='card {status}'><header><h3>{escape(r.scenario)}</h3>"
            f"<span class='badge {status}'>{label}</span></header>"
            f"<p class='counts'>UI rows: {r.ui_row_count} | Excel rows: {r.excel_row_count}"
            f"{' | ' + escape(r.excel_file) if r.excel_file else ''}</p>"
            f"<ul>{items}{ok}</ul></section>"
        )

    mismatch_count = sum(
        len(result.mismatches) + len(result.missing_in_excel) + len(result.missing_in_ui)
        for result in results
    )
    check_count = sum(
        len(result.checks) + len(result.mismatches)
        + len(result.missing_in_excel) + len(result.missing_in_ui)
        for result in results
    )
    sections = f"""
    <section class="panel">
      <h2>Mismatches</h2>
      <p class="section-description">Differences between the report UI and the Excel export.</p>
      <div class="table-scroll"><table>
        <thead><tr><th>#</th><th>Scenario</th><th>Row</th><th>Field</th><th>UI</th><th>Excel</th></tr></thead>
        <tbody>{''.join(mismatch_rows)}</tbody>
      </table></div>
    </section>
    <section class="panel">
      <h2>Test outcomes</h2>
      <p class="section-description">{escape(report_title)} · {escape(part_name)}</p>
      {''.join(cards)}
    </section>
    """
    return render_report_page(
        title=part_name,
        description=report_title,
        generated=generated,
        stats=[
            ("Passed scenarios", str(passed), "pass"),
            ("Failed scenarios", str(total - passed), "fail"),
            ("Checks recorded", str(check_count), "info"),
            ("Mismatch rows", str(mismatch_count), "fail" if mismatch_count else "pass"),
        ],
        outcomes=[
            ("Passed", passed, "pass"),
            ("Failed", total - passed, "fail"),
        ],
        sections=sections,
    )


def save_invoice_report(
    results: list[ScenarioResult],
    downloads_dir: Path,
    *,
    part_name: str,
    report_title: str,
    base_name: str,
) -> dict[str, Path]:
    downloads_dir.mkdir(parents=True, exist_ok=True)
    txt_path = downloads_dir / f"{base_name}.txt"
    html_path = downloads_dir / f"{base_name}.html"
    txt_path.write_text(
        format_invoice_report_text(
            results, part_name=part_name, report_title=report_title
        ),
        encoding="utf-8",
    )
    html_path.write_text(
        format_invoice_report_html(
            results, part_name=part_name, report_title=report_title
        ),
        encoding="utf-8",
    )
    return {"txt": txt_path, "html": html_path}
