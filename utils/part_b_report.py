"""Part B TXT + HTML reports."""

from __future__ import annotations

from datetime import datetime
from html import escape
from pathlib import Path

from utils.html_report import render_report_page
from utils.part_b_comparator import ProviderUIResult, format_part_b_report


def format_part_b_html_report(
    results: list[ProviderUIResult],
    *,
    excel_file: str | None = None,
) -> str:
    passed = sum(1 for r in results if r.passed)
    total = len(results)
    generated = datetime.now().strftime("%d %b %Y, %I:%M %p")

    mismatch_rows = []
    n = 1
    for r in results:
        for m in r.mismatches:
            mismatch_rows.append(
                f"<tr class='fail'><td>{n}</td><td>{escape(r.provider)}</td>"
                f"<td>{escape(m.invoice_id)}</td><td>{escape(m.field)}</td>"
                f"<td class='actual'>{escape(m.ui_value)}</td>"
                f"<td class='expected'>{escape(m.excel_value)}</td></tr>"
            )
            n += 1
        for inv in r.missing_in_excel:
            mismatch_rows.append(
                f"<tr class='fail'><td>{n}</td><td>{escape(r.provider)}</td>"
                f"<td>{escape(inv)}</td><td>Missing in Excel</td>"
                f"<td colspan='2'>Invoice in UI but not in Excel sheet</td></tr>"
            )
            n += 1
        for inv in r.missing_in_ui:
            mismatch_rows.append(
                f"<tr class='fail'><td>{n}</td><td>{escape(r.provider)}</td>"
                f"<td>{escape(inv)}</td><td>Missing in UI</td>"
                f"<td colspan='2'>Invoice in Excel but not shown in UI</td></tr>"
            )
            n += 1

    if not mismatch_rows:
        mismatch_rows.append(
            "<tr><td colspan='6' class='ok'>No mismatches — all UI data matches Excel.</td></tr>"
        )

    cards = []
    for r in results:
        status = "passed" if r.passed else "failed"
        label = "PASSED" if r.passed else "FAILED"
        items = "".join(f"<li class='bad'>{escape(m.message())}</li>" for m in r.mismatches)
        items += "".join(
            f"<li class='bad'>{escape(r.provider)} | Invoice {escape(inv)} missing from Excel</li>"
            for inv in r.missing_in_excel
        )
        items += "".join(
            f"<li class='bad'>{escape(r.provider)} | Invoice {escape(inv)} missing from UI</li>"
            for inv in r.missing_in_ui
        )
        ok = "".join(f"<li class='good'>{escape(c)}</li>" for c in r.checks)
        cards.append(
            f"<section class='card {status}'><header><h3>{escape(r.provider)}</h3>"
            f"<span class='badge {status}'>{label}</span></header>"
            f"<p class='counts'>UI rows: {r.ui_row_count} | Excel rows: {r.excel_row_count}</p>"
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
    excel_line = (
        f"<p class='meta'><strong>Excel:</strong> {escape(excel_file)}</p>"
        if excel_file
        else ""
    )
    sections = f"""
    <section class="panel">
      <h2>Mismatch Summary</h2>
      <p class="section-description">Differences between the service-provider UI and Excel workbook.</p>
      {excel_line}
      <div class="table-scroll"><table>
        <thead><tr><th>#</th><th>Service Provider</th><th>Invoice</th><th>Field</th>
          <th>UI Value</th><th>Excel Value</th></tr></thead>
        <tbody>{''.join(mismatch_rows)}</tbody>
      </table></div>
    </section>
    <section class="panel">
      <h2>Detail by Service Provider</h2>
      <p class="section-description">Recorded row counts, checks, and differences for each provider.</p>
      {''.join(cards)}
    </section>
    """
    return render_report_page(
        title="Part B — UI vs Excel Validation",
        description="Service-provider invoice reconciliation",
        generated=generated,
        stats=[
            ("Passed providers", str(passed), "pass"),
            ("Failed providers", str(total - passed), "fail"),
            ("Checks recorded", str(check_count), "info"),
            ("Mismatch rows", str(mismatch_count), "fail" if mismatch_count else "pass"),
        ],
        outcomes=[
            ("Passed", passed, "pass"),
            ("Failed", total - passed, "fail"),
        ],
        sections=sections,
    )


def save_part_b_reports(
    results: list[ProviderUIResult],
    output_dir: Path,
    *,
    excel_file: str | None = None,
    base_name: str = "part_b_validation_report",
) -> dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    txt = output_dir / f"{base_name}.txt"
    html = output_dir / f"{base_name}.html"
    txt.write_text(format_part_b_report(results, excel_file or ""), encoding="utf-8")
    html.write_text(format_part_b_html_report(results, excel_file=excel_file), encoding="utf-8")
    return {"txt": txt, "html": html}
