"""One-off builder — generates the project documentation Word file."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

OUTPUT = Path(__file__).resolve().parent.parent / "OwnStable_Automation_Project_Documentation.docx"


def add_title(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    doc.add_heading(text, level=level)


def add_para(doc: Document, text: str, bold: bool = False) -> None:
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(11)


def add_bullet(doc: Document, text: str) -> None:
    doc.add_paragraph(text, style="List Bullet")


def add_table(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        for p in hdr[i].paragraphs:
            for r in p.runs:
                r.bold = True
    for ri, row in enumerate(rows):
        cells = table.rows[ri + 1].cells
        for ci, val in enumerate(row):
            cells[ci].text = val
    doc.add_paragraph()


def build() -> Path:
    doc = Document()

    # Title page
    add_title(doc, "OwnStable Automation")
    sub = doc.add_paragraph("Service Provider Statement - Extract")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.runs[0].font.size = Pt(14)
    sub.runs[0].font.color.rgb = RGBColor(0x44, 0x44, 0x44)
    doc.add_paragraph()
    meta = doc.add_paragraph("Project Documentation")
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.runs[0].italic = True
    doc.add_page_break()

    # 1. Framework
    add_heading(doc, "1. Framework & Technology Stack")
    add_para(
        doc,
        "This project automates validation of Business Reports → Service Provider Statement - Extract "
        "on the Ownstable test environment (https://test.ownstable.horse).",
    )
    add_table(
        doc,
        ["Layer", "Technology", "Purpose"],
        [
            ["Web automation", "Playwright + Python", "Login, navigation, file downloads, reliable waits"],
            ["Test runner", "pytest + pytest-playwright", "Structured tests with markers (part_a, part_b, part_c)"],
            ["Excel parsing", "openpyxl", "Read Summary/provider sheets, sum columns, row comparison"],
            ["Browser", "System Google Chrome", "Uses channel: chrome — no Playwright Chromium download"],
            ["Configuration", "python-dotenv", "Credentials and base URL in .env file"],
        ],
    )
    add_para(doc, "Design pattern: Page Object Model (POM)", bold=True)
    add_bullet(doc, "pages/login_page.py — Login flow")
    add_bullet(doc, "pages/business_reports_page.py — Part A Excel download")
    add_bullet(doc, "pages/service_provider_extract_page.py — Part B & C UI, dropdown, downloads")

    # 2. Navigation
    add_heading(doc, "2. Common Navigation (All Parts)")
    add_para(doc, "Every test follows this UI path:")
    steps = [
        "Login with email and password",
        "Click Business Reports in the sidebar",
        "Click Service Provider Statement - Extract → Download Extract →",
        "Click Download Excel",
    ]
    for i, s in enumerate(steps, 1):
        add_bullet(doc, f"Step {i}: {s}")

    add_para(
        doc,
        "Text-based locators match without regard to letter case. Before credentials "
        "or other actions, login navigation waits for the full page load for up to "
        "120 seconds and fails if that load does not complete.",
    )
    add_para(doc, "Key XPath — Extract download link:", bold=True)
    p = doc.add_paragraph()
    p.add_run(
        "//a[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', "
        "'abcdefghijklmnopqrstuvwxyz'), 'service provider statement - extract')]"
        "/child::span[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', "
        "'abcdefghijklmnopqrstuvwxyz'), 'download extract →')]"
    ).font.name = "Courier New"

    add_para(doc, "Parts B & C additionally use:", bold=True)
    add_bullet(
        doc,
        "SP dropdown: //label[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', "
        "'abcdefghijklmnopqrstuvwxyz'), 'service provider')]/following::input[1]",
    )
    add_bullet(
        doc,
        "SP option: //div[@role='option']//span[contains(translate(text(), "
        "'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), "
        "'{provider name in lowercase}')]",
    )

    # 3. Part A
    add_heading(doc, "3. Part A — Excel Internal Validation")
    add_para(doc, "Goal:", bold=True)
    add_para(doc, "Verify the downloaded master Excel file is internally consistent across all sheets.")
    add_para(doc, "Flow:", bold=True)
    for s in [
        "Login → navigate to Service Provider Statement - Extract",
        "Download full Extract Excel (NO service provider filter)",
        "Read Summary sheet for each service provider",
        "Validate each provider against its own sheets in the same file",
    ]:
        add_bullet(doc, s)

    add_para(doc, "What is validated:", bold=True)
    add_table(
        doc,
        ["Summary Field", "Verified Against"],
        [
            ["Invoices Count", "Invoice row count on provider sheet (e.g. CPVP)"],
            ["Gross Total", "Sum of Column G (Gross Amount)"],
            ["Payable Total", "Sum of Column I (Payable)"],
            ["Ownstable Gross", "Sum of Column H = Gross Total − Payable Total"],
            ["Gross Total (Items)", "Sum of Gross Amount on {Provider} - Items sheet"],
            ["Horses", "Distinct horse count in Column B"],
        ],
    )

    add_para(doc, "Run commands:", bold=True)
    add_bullet(doc, "Script: python scripts/run_part_a_validation.py")
    add_bullet(doc, "Pytest: pytest tests/test_part_a_excel_validation.py -m part_a -s")
    add_bullet(doc, "Reports: downloads/part_a_validation_report.txt and .html")

    # 4. Part B
    add_heading(doc, "4. Part B — UI vs Master Excel")
    add_para(doc, "Goal:", bold=True)
    add_para(
        doc,
        "Compare invoice rows shown in the UI against the provider's tab in the master downloaded Excel.",
    )
    add_para(doc, "Flow:", bold=True)
    for s in [
        "Download master Excel (no SP selected) — get provider list from Summary sheet",
        "For EACH service provider in Summary only (skips SPs not in Summary)",
        "Select SP in UI dropdown",
        "Read invoice table from UI",
        "Compare UI rows with that provider's tab in the MASTER Excel file",
        "Browser stays open until all providers are processed",
    ]:
        add_bullet(doc, s)

    add_para(doc, "Fields compared per invoice row (matched by Invoice ID, order-independent):", bold=True)
    for f in [
        "Horse", "Client", "Date of Service", "Due Date", "Description",
        "Gross Amount", "Payable", "Paid",
        "(Ownstable Gross is skipped — not shown in UI)",
    ]:
        add_bullet(doc, f)

    add_para(doc, "Run commands:", bold=True)
    add_bullet(doc, "Script: python scripts/run_part_b_validation.py")
    add_bullet(doc, "Pytest: pytest tests/test_part_b_ui_vs_excel.py -m part_b -s")
    add_bullet(doc, "Reports: downloads/part_b_validation_report.txt and .html")

    # 5. Part C
    add_heading(doc, "5. Part C — UI vs Per-SP Downloaded Excel")
    add_para(doc, "Goal:", bold=True)
    add_para(
        doc,
        "Same as Part B, but each service provider gets its own separately downloaded Excel file. "
        "UI data is compared against that individual file, not the master Excel tab.",
    )
    add_para(doc, "Flow:", bold=True)
    for s in [
        "Download master Excel first (to get Summary provider list)",
        "For each SP in Summary: select SP in UI dropdown",
        "Read invoice rows from UI",
        "Download Excel for THAT service provider only",
        "Compare UI rows against the separately downloaded Excel file",
        "Browser stays open until all providers are processed",
    ]:
        add_bullet(doc, s)

    add_para(doc, "Run commands:", bold=True)
    add_bullet(doc, "Script: python scripts/run_part_c_validation.py")
    add_bullet(doc, "Pytest: pytest tests/test_part_c_ui_vs_provider_excel.py -m part_c -s")
    add_bullet(doc, "Reports: downloads/part_c_validation_report.txt and .html")
    add_bullet(doc, "Per-SP Excel files saved in: downloads/part_c/")

    # 6. Reports
    add_heading(doc, "6. How Reports Are Generated")
    add_para(doc, "Each part produces TXT and HTML reports in the downloads/ folder.")
    add_table(
        doc,
        ["Part", "TXT Report", "HTML Report"],
        [
            ["Part A", "part_a_validation_report.txt", "part_a_validation_report.html"],
            ["Part B", "part_b_validation_report.txt", "part_b_validation_report.html"],
            ["Part C", "part_c_validation_report.txt", "part_c_validation_report.html"],
        ],
    )

    add_para(doc, "Report structure:", bold=True)
    for s in [
        "Summary banner — e.g. 8/10 service providers passed",
        "Mismatch table — provider, invoice ID, field, UI value, Excel value",
        "Detail by service provider — pass/fail status with all checks listed",
    ]:
        add_bullet(doc, s)

    add_para(doc, "Example mismatch message:", bold=True)
    ex = doc.add_paragraph()
    ex.add_run(
        "Coolmore (Mt White) | Invoice 11754 | Description does not match —\n"
        "UI: Spelling Fees - Speller Agistment (Paddock) * 7 (for the period 01-Jun-26 to 07-Jun-26)\n"
        "Excel: Spelling Fees - Speller Agistment (Paddock) * 7  (for the period 01-Jun-26 to 07-Jun-26)"
    ).font.size = Pt(10)

    add_para(doc, "HTML reports can be opened in any browser for a visual pass/fail view with colour-coded results.")

    # 7. Project structure
    add_heading(doc, "7. Project Structure")
    structure = """OwnStableAutomation/
├── config.py
├── conftest.py
├── pages/
│   ├── login_page.py
│   ├── business_reports_page.py
│   └── service_provider_extract_page.py
├── utils/
│   ├── excel_validator.py
│   ├── report_generator.py
│   ├── part_b_comparator.py
│   ├── part_b_report.py
│   └── part_c_report.py
├── tests/
│   ├── test_part_a_excel_validation.py
│   ├── test_part_b_ui_vs_excel.py
│   └── test_part_c_ui_vs_provider_excel.py
├── scripts/
│   ├── run_part_a_validation.py
│   ├── run_part_b_validation.py
│   └── run_part_c_validation.py
└── downloads/"""
    p = doc.add_paragraph()
    p.add_run(structure).font.name = "Courier New"
    p.runs[0].font.size = Pt(9)

    # 8. Setup & Quick reference
    add_heading(doc, "8. Setup")
    for s in [
        "cd /Users/admin/Desktop/OwnStableAutomation",
        "python3 -m venv .venv",
        "source .venv/bin/activate",
        "pip install -r requirements.txt",
        "cp .env.example .env  (add credentials)",
    ]:
        add_bullet(doc, s)

    add_heading(doc, "9. Quick Command Reference")
    add_table(
        doc,
        ["Part", "Command", "What it does"],
        [
            ["Part A", "python scripts/run_part_a_validation.py", "Excel internal validation"],
            ["Part B", "python scripts/run_part_b_validation.py", "UI vs master Excel tab"],
            ["Part C", "python scripts/run_part_c_validation.py", "UI vs per-SP downloaded Excel"],
        ],
    )

    add_heading(doc, "10. Summary")
    add_para(
        doc,
        "Playwright automates login and Excel download from Ownstable. openpyxl validates Excel "
        "internally (Part A) and against the UI (Parts B & C). Clear TXT and HTML reports are "
        "generated for every service provider with detailed mismatch information when validation fails.",
    )

    doc.save(OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    path = build()
    print(path)
