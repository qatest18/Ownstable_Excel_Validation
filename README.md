# OwnStable Business Reports Automation

Playwright + Python automation for OwnStable **Business Reports**:

1. **Service Provider Statement Extract** (Parts A / B / C)
2. **Trainer Margin Statement Extract** (Payment Status = All, workbook reconciliation)
3. **Invoice report UI vs Excel export** (Horse, Extract, Owner, Service Provider, Location, Fee)

> **New machine / nothing installed?** Follow the full guide: **[SETUP.md](SETUP.md)**

## Setup

```bash
cd /Users/admin/Desktop/OwnStableAutomation
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip setuptools wheel
python -m pip install --only-binary=:all: lxml
python -m pip install python-docx
python -m pip install playwright pytest pytest-playwright openpyxl pandas python-dotenv pypdf greenlet
python -m playwright install chromium
python -c "import playwright, pytest, openpyxl, pandas, docx, pypdf, lxml; print('ALL PACKAGES INSTALLED SUCCESSFULLY')"
python -m pip install -r requirements.txt
cp .env.example .env   # add credentials
```

> Uses **system Google Chrome** (`channel: chrome`) — no Playwright Chromium download required.

If importing Playwright fails with `No module named 'greenlet._greenlet'`, repair
the native dependency in the active environment:

```bash
python -m pip install --no-cache-dir --force-reinstall --only-binary=:all: greenlet
python -c "import greenlet; from playwright.sync_api import sync_playwright; print('Playwright and greenlet OK')"
```

Use `python -m pip` so the repair targets the same interpreter used to run the
scripts. If the import still fails, recreate `.venv` on this machine and reinstall
`requirements.txt`; virtual environments must not be copied between machines or
Python versions.

---

## Run Tests

Activate the virtual environment first:

```bash
source .venv/bin/activate
```

All generated HTML validation reports use a consistent, responsive layout with
run summaries, pass/fail distribution, and detailed checks. TXT reports remain
available alongside the HTML reports.

### Part A — Excel validation (Summary vs all provider sheets)

| | Command |
|---|---|
| **Script** | `python scripts/run_part_a_validation.py` |
| **Pytest** | `pytest tests/test_part_a_excel_validation.py::test_part_a_excel_validation -m part_a -s` |
| **All Part A tests** | `pytest tests/test_part_a_excel_validation.py -m part_a -s` |

**Reports:**
- `downloads/part_a_validation_report.txt`
- `downloads/part_a_validation_report.html`

---

### Part B — UI vs Excel (per service provider from Summary sheet)

| | Command |
|---|---|
| **Script** | `python scripts/run_part_b_validation.py` |
| **Pytest** | `pytest tests/test_part_b_ui_vs_excel.py::test_part_b_ui_matches_excel_per_provider -m part_b -s` |
| **All Part B tests** | `pytest tests/test_part_b_ui_vs_excel.py -m part_b -s` |

**Reports:**
- `downloads/part_b_validation_report.txt`
- `downloads/part_b_validation_report.html`

---

### Part C — UI vs per-SP downloaded Excel

| | Command |
|---|---|
| **Script** | `python scripts/run_part_c_validation.py` |
| **Pytest** | `pytest tests/test_part_c_ui_vs_provider_excel.py::test_part_c_ui_matches_provider_downloaded_excel -m part_c -s` |
| **All Part C tests** | `pytest tests/test_part_c_ui_vs_provider_excel.py -m part_c -s` |

**Reports:**
- `downloads/part_c_validation_report.txt`
- `downloads/part_c_validation_report.html`

**Per-SP Excel downloads:** `downloads/part_c/`

---

### Trainer Margin Statement Extract — Excel validation

The test opens **Trainer Margin Statement Extract**, filters **Payment Status = All**,
and downloads the all-service-provider workbook. It validates Summary totals against
the Invoices and Invoice Items sheets, then checks the Summary amounts against both
detail sheets for at least two service providers.

| | Command |
|---|---|
| **Script** | `python scripts/run_trainer_margin_statement_validation.py` |
| **Pytest** | `pytest tests/test_trainer_margin_statement_extract.py::test_trainer_margin_statement_extract_excel_validation -m trainer_margin -s` |

**Reports:**
- `downloads/trainer_margin_statement_extract_validation_report.txt`
- `downloads/trainer_margin_statement_extract_validation_report.html`

---

### Accounting Summary Extract — Excel validation

The test logs in with the existing `.env` credentials, opens **Accounting Summary
Extract** from Business Reports, downloads the Excel workbook, and reconciles the
Summary totals against each category worksheet. Categories with all-zero summary
values are accepted when their worksheet is absent.

| | Command |
|---|---|
| **Script** | `python scripts/run_accounting_summary_validation.py` |
| **Pytest** | `python -m pytest tests/test_accounting_summary_extract.py::test_accounting_summary_extract_validation -m e2e -s` |

**Reports:**
- `downloads/accounting_summary_extract_validation_report.txt`
- `downloads/accounting_summary_extract_validation_report.html`

---

### Invoice report parts — UI vs Excel Export

For each report, the runner applies the filter combinations below, reads the **UI table**, clicks **Export** / **Download Excel**, and compares every overlapping column.

| Part | Script | Filter combinations |
|---|---|---|
| **invoicesByHorse_part** | `python scripts/run_invoices_by_horse_part.py` | M/I × Owner / Service Provider (4) |
| **invoiceSummaryByHorseExtract_part** | `python scripts/run_invoice_summary_by_horse_extract_part.py` | M/I × Owner / Service Provider (4) |
| **invoicesByOwner_part** | `python scripts/run_invoices_by_owner_part.py` | M/I only (Owner type is fixed in UI) (2) |
| **invoicesByServiceProvider_part** | `python scripts/run_invoices_by_service_provider_part.py` | M/I only (SP type is fixed in UI) (2) |
| **invoicesByLocation_part** | `python scripts/run_invoices_by_location_part.py` | M/I × Owner / Service Provider (4) |
| **invoicesByFee_part** | `python scripts/run_invoices_by_fee_part.py` | Owner / Service Provider only (2) |

`M` = Platform Mode **Managed**, `I` = Platform Mode **Invoicing Only**.

**Reports (TXT + HTML) land in `downloads/`:**
- `invoices_by_horse_validation_report.*`
- `invoice_summary_by_horse_extract_validation_report.*`
- `invoices_by_owner_validation_report.*`
- `invoices_by_service_provider_validation_report.*`
- `invoices_by_location_validation_report.*`
- `invoices_by_fee_validation_report.*`

**Pytest examples:**

```bash
pytest tests/test_invoices_by_horse_part.py -m invoices_by_horse -s
pytest tests/test_invoices_by_owner_part.py -m invoices_by_owner -s
pytest tests/test_invoices_by_fee_part.py -m invoices_by_fee -s
```

---

### Owner Monthly Statement exports — TEST only

These are independent live tests. Each test logs in with the dedicated local
owner-statement credentials in the ignored `.env.owner_statement_test` file and
is hard-pinned to `https://test.ownstable.horse`; the shared `.env`, login
fixture, and credentials used by other test suites are not used or changed.
Set `OWNER_STATEMENT_TEST_EMAIL` and `OWNER_STATEMENT_TEST_PASSWORD` in that
file before running a test.

| Export | Independent command | Report directory |
|---|---|---|
| Summary Excel | `.\.venv\Scripts\pytest.exe tests\owner_statement\test_owner_statement_summary_excel.py -q` | `downloads/owner_statement_test/summary_excel/` |
| Summary PDF | `.\.venv\Scripts\pytest.exe tests\owner_statement\test_owner_statement_summary_pdf.py -q` | `downloads/owner_statement_test/summary_pdf/` |
| Detailed PDF | `.\.venv\Scripts\pytest.exe tests\owner_statement\test_owner_statement_detailed_pdf.py -q` | `downloads/owner_statement_test/detailed_pdf/` |
| Per Horse PDF | `.\.venv\Scripts\pytest.exe tests\owner_statement\test_owner_statement_per_horse_pdf.py -q` | `downloads/owner_statement_test/per_horse_pdf/` |
| Detailed Excel | `.\.venv\Scripts\pytest.exe tests\owner_statement\test_owner_statement_detailed_excel.py -q` | `downloads/owner_statement_test/detailed_excel/` |
| Pivot Excel | `.\.venv\Scripts\pytest.exe tests\owner_statement\test_owner_statement_pivot_excel.py -q` | `downloads/owner_statement_test/pivot_excel/` |

Every test writes a separate `owner_statement_<scenario>_validation_report.txt`
and `.html` report in its directory. Tests wait for complete downloads, extract
supported ZIP payloads, and validate report content—not only the download
event. Summary exports reconcile each horse and all-horse totals; detailed
exports reconcile line items and per-horse totals; PDF checks inspect readable
content and financial values; Pivot Excel checks each horse subtotal and the
grand total.

---

## What Each Part Validates

### Part A — Excel internal consistency

Downloads the **full Extract Excel** (no service provider filter), then for each row on the **Summary** sheet checks:

| Summary field | Verified against |
|---|---|
| Invoices Count | Invoice row count on provider sheet |
| Gross Total | Sum of Gross Amount |
| Payable Total | Sum of Payable |
| Ownstable Gross | Gross − Payable (uses Ownstable Gross column when present) |
| Gross Total | Sum of Gross Amount on `{Provider} - Items` sheet |

### Part B — UI vs master Excel (provider sheet tab)

1. Downloads the **full Extract Excel** (no SP selected)
2. Reads service providers from the **Summary** sheet only
3. For each provider: selects SP in the UI dropdown, compares UI invoice rows against that provider's **tab in the master Excel**
4. Browser stays open until all Summary providers are processed

### Part C — UI vs per-SP downloaded Excel

Same flow as Part B, but after selecting each SP in the UI:

1. Downloads the **full Extract Excel** first (to get Summary provider list)
2. For each Summary provider: selects SP in UI → **downloads a separate Excel for that SP** → compares UI rows against **that downloaded file** (not the master Excel tab)
3. Browser stays open until all Summary providers are processed

---

## Navigation (Parts A, B, C)

1. Login → `https://test.ownstable.horse/login`
2. Click **Business Reports** (sidebar)
3. Click **Service Provider Statement Extract** (Statements category)

   Selector: `a[href*='service-provider-statement-extract']`

4. Click **Download Excel**

Part B and Part C additionally use:
- SP dropdown: `//label[contains(.,'Service Provider')]/following::input[1]`
- SP option: `//div[@role='option']//span[contains(text(),'{Provider Name}')]`

---

## Project Structure

```
OwnStableAutomation/
├── config.py
├── conftest.py
├── pages/
│   ├── login_page.py
│   ├── business_reports_page.py          # Part A download
│   ├── service_provider_extract_page.py  # Part B & C
│   ├── trainer_margin_statement_page.py   # Trainer Margin Extract download
│   ├── accounting_summary_page.py         # Accounting Summary Extract download
│   └── invoice_report_page.py             # Invoice report parts (filters + export)
├── utils/
│   ├── excel_validator.py
│   ├── trainer_margin_validator.py
│   ├── accounting_summary_validator.py
│   ├── report_generator.py
│   ├── part_b_comparator.py
│   ├── part_b_report.py
│   ├── part_c_report.py
│   ├── invoice_ui_excel_comparator.py    # UI table vs Excel compare
│   ├── invoice_report_writer.py          # TXT/HTML reports
│   └── invoice_report_runner.py          # Shared runner + report specs
├── tests/
│   ├── test_part_a_excel_validation.py
│   ├── test_part_b_ui_vs_excel.py
│   ├── test_part_c_ui_vs_provider_excel.py
│   ├── test_trainer_margin_statement_extract.py
│   ├── test_accounting_summary_extract.py
│   ├── test_invoices_by_horse_part.py
│   ├── test_invoice_summary_by_horse_extract_part.py
│   ├── test_invoices_by_owner_part.py
│   ├── test_invoices_by_service_provider_part.py
│   ├── test_invoices_by_location_part.py
│   └── test_invoices_by_fee_part.py
└── scripts/
    ├── run_part_a_validation.py
    ├── run_part_b_validation.py
    ├── run_part_c_validation.py
    ├── run_trainer_margin_statement_validation.py
    ├── run_accounting_summary_validation.py
    ├── run_invoices_by_horse_part.py
    ├── run_invoice_summary_by_horse_extract_part.py
    ├── run_invoices_by_owner_part.py
    ├── run_invoices_by_service_provider_part.py
    ├── run_invoices_by_location_part.py
    └── run_invoices_by_fee_part.py
```

---

## Quick reference

```bash
# Service Provider Statement Extract
python scripts/run_part_a_validation.py
python scripts/run_part_b_validation.py
python scripts/run_part_c_validation.py

# Trainer Margin Statement Extract
python scripts/run_trainer_margin_statement_validation.py

# Accounting Summary Extract
python scripts/run_accounting_summary_validation.py

# Invoice reports — UI vs Excel
python scripts/run_invoices_by_horse_part.py
python scripts/run_invoice_summary_by_horse_extract_part.py
python scripts/run_invoices_by_owner_part.py
python scripts/run_invoices_by_service_provider_part.py
python scripts/run_invoices_by_location_part.py
python scripts/run_invoices_by_fee_part.py

# Owner Monthly Statement exports (TEST only)
python -m pytest tests/owner_statement/test_owner_statement_summary_excel.py -q
python -m pytest tests/owner_statement/test_owner_statement_summary_pdf.py -q
python -m pytest tests/owner_statement/test_owner_statement_detailed_pdf.py -q
python -m pytest tests/owner_statement/test_owner_statement_per_horse_pdf.py -q
python -m pytest tests/owner_statement/test_owner_statement_detailed_excel.py -q
python -m pytest tests/owner_statement/test_owner_statement_pivot_excel.py -q
```
