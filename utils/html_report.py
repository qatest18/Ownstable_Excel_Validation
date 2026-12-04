"""Shared layout for generated HTML validation reports."""

from __future__ import annotations

from html import escape


def render_report_page(
    *,
    title: str,
    description: str,
    generated: str,
    stats: list[tuple[str, str, str]],
    outcomes: list[tuple[str, int, str]],
    sections: str,
) -> str:
    stat_cards = "".join(
        f"<article class='stat-card'><h2>{escape(label)}</h2>"
        f"<strong class='stat-value {escape(tone)}'>{escape(value)}</strong></article>"
        for label, value, tone in stats
    )
    outcome_total = sum(count for _, count, _ in outcomes)
    outcome_rows = "".join(
        f"<div class='distribution-row'><span>{escape(label)}</span>"
        f"<div class='bar-track'><span class='bar-fill {escape(tone)}' "
        f"style='width:{count / outcome_total * 100 if outcome_total else 0:.1f}%'></span></div>"
        f"<strong>{count}</strong></div>"
        for label, count, tone in outcomes
    )
    distribution = (
        "<section class='panel distribution'><h2>Check distribution</h2>"
        "<p class='section-description'>Recorded validation outcomes by result.</p>"
        f"{outcome_rows}</section>"
        if outcomes
        else ""
    )
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{escape(title)}</title>
  <style>
    :root {{
      color-scheme: light;
      --navy: #142a47;
      --navy-light: #1d416a;
      --background: #f2f6fc;
      --panel: #ffffff;
      --text: #1d2b42;
      --muted: #71819b;
      --border: #dce5f1;
      --pass: #17865f;
      --pass-bg: #e4f5ee;
      --fail: #cc4050;
      --fail-bg: #fdebed;
      --skip: #aa7417;
      --skip-bg: #fff3dc;
      --info: #347bd1;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      background: var(--background);
      color: var(--text);
      font: 15px/1.55 -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }}
    .report-header {{
      padding: 38px max(24px, calc((100% - 1460px) / 2));
      background: linear-gradient(110deg, var(--navy), var(--navy-light));
      color: #fff;
    }}
    .eyebrow {{
      margin: 0 0 10px;
      color: #a9c7e8;
      font-size: .78rem;
      font-weight: 800;
      letter-spacing: .12em;
      text-transform: uppercase;
    }}
    .report-header h1 {{ margin: 0; font-size: clamp(1.8rem, 3vw, 2.6rem); line-height: 1.2; }}
    .report-header .subtitle {{ margin: 12px 0 0; color: #d5e0ef; }}
    .report-main {{ max-width: 1460px; margin: 0 auto; padding: 28px 24px 44px; }}
    .summary-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
      gap: 16px;
      margin: 0 0 20px;
    }}
    .stat-card, .panel {{
      border: 1px solid var(--border);
      border-radius: 15px;
      background: var(--panel);
      box-shadow: 0 8px 22px rgba(27, 49, 79, .06);
    }}
    .stat-card {{ min-height: 116px; padding: 20px 23px; }}
    .stat-card h2 {{ margin: 0 0 8px; color: var(--muted); font-size: .88rem; font-weight: 650; }}
    .stat-value {{ font-size: 2rem; line-height: 1.1; }}
    .stat-value.pass {{ color: var(--pass); }}
    .stat-value.fail {{ color: var(--fail); }}
    .stat-value.skip {{ color: var(--skip); }}
    .stat-value.info {{ color: var(--info); }}
    .panel {{ margin: 0 0 20px; padding: 23px 26px; }}
    .panel > h2 {{ margin: 0 0 5px; font-size: 1.25rem; }}
    .section-description {{ margin: 0 0 17px; color: var(--muted); font-size: .9rem; }}
    .distribution-row {{
      display: grid;
      grid-template-columns: minmax(110px, 165px) minmax(100px, 1fr) 42px;
      align-items: center;
      gap: 14px;
      margin: 12px 0;
    }}
    .bar-track {{ height: 15px; overflow: hidden; border-radius: 999px; background: #eaf0f6; }}
    .bar-fill {{ display: block; height: 100%; border-radius: inherit; }}
    .bar-fill.pass {{ background: linear-gradient(90deg, #17865f, #56c69b); }}
    .bar-fill.fail {{ background: linear-gradient(90deg, #cc4050, #ef8791); }}
    .bar-fill.skip {{ background: linear-gradient(90deg, #bb841c, #edc05a); }}
    .bar-fill.info {{ background: linear-gradient(90deg, #347bd1, #80b4f2); }}
    .table-scroll {{ max-height: 450px; overflow: auto; border-radius: 8px; }}
    table {{ width: 100%; border-collapse: collapse; background: #fff; }}
    th, td {{ padding: 11px 13px; border-bottom: 1px solid var(--border); text-align: left; vertical-align: top; }}
    th {{
      position: sticky;
      top: 0;
      z-index: 1;
      background: #f4f7fb;
      color: #4c607e;
      font-size: .78rem;
      letter-spacing: .04em;
      text-transform: uppercase;
    }}
    tr.fail, tr.fail-row {{ background: #fff6f6; }}
    td.actual {{ color: var(--fail); font-weight: 650; }}
    td.expected {{ color: var(--pass); font-weight: 650; }}
    .ok, .no-mismatch {{ padding: 20px; color: var(--pass); text-align: center; font-weight: 650; }}
    .card, .provider-card {{
      overflow: hidden;
      margin: 0 0 13px;
      border: 1px solid var(--border);
      border-radius: 12px;
      background: #fff;
      box-shadow: 0 4px 14px rgba(27, 49, 79, .04);
    }}
    .card header, .provider-card header {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 14px;
      padding: 13px 17px;
      border-bottom: 1px solid var(--border);
      background: #fbfcfe;
    }}
    .card h3, .provider-card h3 {{ margin: 0; font-size: 1rem; }}
    .badge {{
      flex: 0 0 auto;
      padding: 4px 10px;
      border-radius: 999px;
      font-size: .72rem;
      font-weight: 800;
    }}
    .badge.passed {{ background: var(--pass-bg); color: var(--pass); }}
    .badge.failed {{ background: var(--fail-bg); color: var(--fail); }}
    .badge.pass {{ background: var(--pass-bg); color: var(--pass); }}
    .badge.fail {{ background: var(--fail-bg); color: var(--fail); }}
    .counts {{ padding: 0 17px; color: var(--muted); font-size: .85rem; }}
    .card ul, .provider-card ul {{ margin: 0; padding: 12px 18px 17px 37px; }}
    .card li, .provider-card li {{ margin: 0 0 6px; }}
    .good, .pass-item {{ color: #40506a; }}
    .bad, .mismatch-item {{ color: #a83140; }}
    .mismatch-block, .checks-block {{ padding: 13px 18px 16px; }}
    .mismatch-block {{ border-bottom: 1px solid #f3d9dc; background: #fff8f8; }}
    .mismatch-block h4, .checks-block h4 {{
      margin: 0 0 8px;
      color: var(--muted);
      font-size: .77rem;
      letter-spacing: .05em;
      text-transform: uppercase;
    }}
    .meta {{ color: var(--muted); font-size: .88rem; }}
    .banner {{ margin: 0 0 18px; font-weight: 700; }}
    .banner.pass {{ color: var(--pass); }}
    .banner.fail {{ color: var(--fail); }}
    @media (max-width: 650px) {{
      .report-header {{ padding: 28px 20px; }}
      .report-main {{ padding: 20px 14px 32px; }}
      .panel {{ padding: 18px 15px; }}
      .distribution-row {{ grid-template-columns: 90px minmax(60px, 1fr) 30px; gap: 8px; }}
    }}
  </style>
</head>
<body>
  <header class="report-header">
    <p class="eyebrow">Quality assurance · validation report</p>
    <h1>{escape(title)}</h1>
    <p class="subtitle">{escape(description)} · Generated {escape(generated)}</p>
  </header>
  <main class="report-main">
    <section class="summary-grid">{stat_cards}</section>
    {distribution}
    {sections}
  </main>
</body>
</html>"""
