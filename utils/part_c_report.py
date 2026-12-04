"""Part C TXT + HTML reports (UI vs per-SP downloaded Excel)."""

from __future__ import annotations

from datetime import datetime
from html import escape
from pathlib import Path

from utils.html_report import render_report_page
from utils.part_b_comparator import ProviderUIResult, collect_part_b_mismatches


def format_part_c_report(
    results: list[ProviderUIResult],
    master_excel_file: str = "",
) -> str:
    lines: list[str] = []
    passed = sum(1 for r in results if r.passed)
    all_mismatches = collect_part_b_mismatches(results)

    lines.append("=" * 72)
    lines.append("PART C — UI vs PER-SERVICE-PROVIDER DOWNLOADED EXCEL")
    lines.append("=" * 72)
    if master_excel_file:
        lines.append(f"Master Excel (Summary list): {master_excel_file}")
    lines.append(f"Result: {passed}/{len(results)} service providers passed")
    lines.append("")

    if all_mismatches or any(r.missing_in_excel or r.missing_in_ui for r in results):
        lines.append("MISMATCHES:")
        lines.append("-" * 72)
        n = 1
        for r in results:
            for m in r.mismatches:
                lines.append(f"  {n}. {m.message()}")
                n += 1
            for inv in r.missing_in_excel:
                if inv == "Provider sheet not found or has no invoice rows":
                    lines.append(f"  {n}. {r.provider} — {inv}")
                else:
                    lines.append(
                        f"  {n}. {r.provider} | Invoice {inv} — in UI but NOT in downloaded Excel"
                    )
                n += 1
            for inv in r.missing_in_ui:
                lines.append(
                    f"  {n}. {r.provider} | Invoice {inv} — in downloaded Excel but NOT in UI"
                )
                n += 1
        lines.append("-" * 72)
        lines.append("")
    else:
        lines.append("No mismatches — all UI data matches each provider's downloaded Excel.")
        lines.append("")

    lines.append("DETAIL BY SERVICE PROVIDER:")
    lines.append("-" * 72)
    for r in results:
        status = "PASSED" if r.passed else "FAILED"
        lines.append(f"\n[{status}] {r.provider}")
        if r.provider_excel_file:
            lines.append(f"  Downloaded Excel: {r.provider_excel_file}")
        lines.append(f"  UI rows: {r.ui_row_count} | Excel rows: {r.excel_row_count}")
        for m in r.mismatches:
            lines.append(f"  ✗ {m.message()}")
        for inv in r.missing_in_excel:
            lines.append(f"  ✗ Missing in Excel: {inv}")
        for inv in r.missing_in_ui:
            lines.append(f"  ✗ Missing in UI: {inv}")
        for c in r.checks:
            lines.append(f"  ✓ {c}")

    lines.append("\n" + "=" * 72)
    return "\n".join(lines)


def format_part_c_html_report(
    results: list[ProviderUIResult],
    *,
    master_excel_file: str | None = None,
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
                f"<td colspan='2'>Not in provider downloaded Excel</td></tr>"
            )
            n += 1
        for inv in r.missing_in_ui:
            mismatch_rows.append(
                f"<tr class='fail'><td>{n}</td><td>{escape(r.provider)}</td>"
                f"<td>{escape(inv)}</td><td>Missing in UI</td>"
                f"<td colspan='2'>In Excel but not shown in UI</td></tr>"
            )
            n += 1

    if not mismatch_rows:
        mismatch_rows.append(
            "<tr><td colspan='6' class='ok'>No mismatches — all UI data matches downloaded Excel.</td></tr>"
        )

    cards = []
    for r in results:
        status = "passed" if r.passed else "failed"
        label = "PASSED" if r.passed else "FAILED"
        excel_note = (
            f"<p class='counts'>Downloaded Excel: {escape(r.provider_excel_file)}</p>"
            if r.provider_excel_file
            else ""
        )
        items = "".join(f"<li class='bad'>{escape(m.message())}</li>" for m in r.mismatches)
        items += "".join(
            f"<li class='bad'>Invoice {escape(inv)} missing from downloaded Excel</li>"
            for inv in r.missing_in_excel
        )
        items += "".join(
            f"<li class='bad'>Invoice {escape(inv)} missing from UI</li>" for inv in r.missing_in_ui
        )
        ok = "".join(f"<li class='good'>{escape(c)}</li>" for c in r.checks)
        cards.append(
            f"<section class='card {status}'><header><h3>{escape(r.provider)}</h3>"
            f"<span class='badge {status}'>{label}</span></header>"
            f"{excel_note}"
            f"<p class='counts'>UI rows: {r.ui_row_count} | Excel rows: {r.excel_row_count}</p>"
            f"<ul>{items}{ok}</ul></section>"
        )

    master_line = (
        f"<p><strong>Master Excel (Summary):</strong> {escape(master_excel_file)}</p>"
        if master_excel_file
        else ""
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
      <h2>Mismatch Summary</h2>
      <p class="section-description">Differences between UI rows and each provider's downloaded workbook.</p>
      {master_line}
      <div class="table-scroll"><table>
        <thead><tr><th>#</th><th>Service Provider</th><th>Invoice</th><th>Field</th>
          <th>UI Value</th><th>Excel Value</th></tr></thead>
        <tbody>{''.join(mismatch_rows)}</tbody>
      </table></div>
    </section>
    <section class="panel">
      <h2>Detail by Service Provider</h2>
      <p class="section-description">Provider downloads, row counts, checks, and differences.</p>
      {''.join(cards)}
    </section>
    """
    return render_report_page(
        title="Part C — UI vs Per-Provider Excel",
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


def save_part_c_reports(
    results: list[ProviderUIResult],
    output_dir: Path,
    *,
    master_excel_file: str | None = None,
    base_name: str = "part_c_validation_report",
) -> dict[str, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    txt = output_dir / f"{base_name}.txt"
    html = output_dir / f"{base_name}.html"
    txt.write_text(format_part_c_report(results, master_excel_file or ""), encoding="utf-8")
    html.write_text(
        format_part_c_html_report(results, master_excel_file=master_excel_file),
        encoding="utf-8",
    )
    return {"txt": txt, "html": html}
