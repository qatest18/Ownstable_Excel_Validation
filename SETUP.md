# Setup Guide — OwnStable Automation (From Zero)

Step-by-step instructions to run this project on a **new computer** that has nothing installed yet.

---

## What this project needs

| Thing | Why |
|---|---|
| **Python 3.10+** | Runs the automation scripts |
| **Google Chrome** | Browser used by Playwright (`channel: chrome`) |
| **Internet** | Logs into OwnStable test site |
| **OwnStable login** | Email + password stored in `.env` |
| **IDE (optional)** | Cursor or VS Code — easier to edit/run, not required |

You do **not** need Node.js, Java, or a Playwright Chromium download.

This project uses **system Google Chrome**, not Playwright’s bundled browser.

---

## Step 1 — Get the project on the new system

Copy the whole `OwnStableAutomation` folder (USB, zip, email, or git clone).

Example path after copy:

- **Mac:** `/Users/YourName/Desktop/OwnStableAutomation`
- **Windows:** `C:\Users\YourName\Desktop\OwnStableAutomation`

Do **not** rely on copying an old `.venv` folder — create a new virtual environment on the new machine (Step 6).

---

## Step 2 — Install Google Chrome

1. Open [https://www.google.com/chrome/](https://www.google.com/chrome/)
2. Download and install Chrome
3. Open Chrome once to confirm it works

---

## Step 3 — Install Python

### Mac

1. Open [https://www.python.org/downloads/](https://www.python.org/downloads/)
2. Download the latest **Python 3.x** installer
3. Run it → ensure **pip** is included
4. Open **Terminal** and check:

```bash
python3 --version
pip3 --version
```

You should see something like `Python 3.12.x`.

### Windows

1. Same download page: [https://www.python.org/downloads/](https://www.python.org/downloads/)
2. Run the installer
3. **Important:** tick **“Add python.exe to PATH”**
4. Open **Command Prompt** or **PowerShell** and check:

```bash
python --version
pip --version
```

---

## Step 4 — Install an IDE (optional but recommended)

Pick one:

- **Cursor** — [https://cursor.com](https://cursor.com)
- **VS Code** — [https://code.visualstudio.com](https://code.visualstudio.com)

Then:

1. Open the IDE
2. **File → Open Folder** → select `OwnStableAutomation`
3. Open the built-in terminal (**Terminal → New Terminal**)

You can also use only Terminal / Command Prompt with no IDE.

---

## Step 5 — Open Terminal in the project folder

### Mac

```bash
cd /Users/YourName/Desktop/OwnStableAutomation
```

### Windows

```bash
cd C:\Users\YourName\Desktop\OwnStableAutomation
```

Replace `YourName` with the actual username / path on that machine.

---

## Step 6 — Create a virtual environment

This keeps project packages separate from system Python.

### Mac

```bash
python3 -m venv .venv
source .venv/bin/activate
```

After activate, your prompt usually shows `(.venv)`.

### Windows (Command Prompt)

```bash
python -m venv .venv
.venv\Scripts\activate
```

### Windows (PowerShell)

```bash
python -m venv .venv
.venv\Scripts\Activate.ps1
```

If PowerShell blocks activation:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

Then run `Activate.ps1` again.

---

## Step 7 — Install project packages

With `.venv` active:

```bash
python -m pip install -r requirements.txt
```

This installs Playwright, pytest, openpyxl, pandas, python-dotenv, and related packages.
Verify that Playwright and its native greenlet dependency import before running
the browser scripts:

```bash
python -c "import greenlet; from playwright.sync_api import sync_playwright; print('Playwright and greenlet OK')"
```

---

## Step 8 — Create the `.env` credentials file

### Mac / Linux / Git Bash

```bash
cp .env.example .env
```

### Windows (Command Prompt)

```bash
copy .env.example .env
```

Open `.env` and set your OwnStable login:

```env
OWNSTABLE_EMAIL=your.email@example.com
OWNSTABLE_PASSWORD=your_password_here
OWNSTABLE_BASE_URL=https://test.ownstable.horse
```

Save the file.

Do **not** commit `.env` if you use git (it contains secrets).

---

## Step 9 — Run the project

Make sure `.venv` is still active (`(.venv)` in the prompt). If not, activate it again (Step 6).

### Part A — Excel validation (Summary vs provider sheets)

```bash
python scripts/run_part_a_validation.py
```

**Reports:**

- `downloads/part_a_validation_report.txt`
- `downloads/part_a_validation_report.html`

### Part B — UI vs master Excel (per service provider)

```bash
python scripts/run_part_b_validation.py
```

**Reports:**

- `downloads/part_b_validation_report.txt`
- `downloads/part_b_validation_report.html`

### Part C — UI vs per-provider downloaded Excel

```bash
python scripts/run_part_c_validation.py
```

**Reports:**

- `downloads/part_c_validation_report.txt`
- `downloads/part_c_validation_report.html`

Chrome will open, log in, navigate to Business Reports → Service Provider Statement - Extract, download Excel, and run checks.

---

## Every time you open the project later

1. Open Terminal in the project folder
2. Activate the virtual environment:

```bash
# Mac
source .venv/bin/activate

# Windows
.venv\Scripts\activate
```

3. Run the script you need (Part A / B / C)

You do **not** need to reinstall Python or run `pip install` again unless `requirements.txt` changes.

---

## Quick checklist (new machine, nothing installed)

1. Copy project folder
2. Install **Google Chrome**
3. Install **Python 3**
4. (Optional) Install **Cursor / VS Code**
5. `cd` into `OwnStableAutomation`
6. Create + activate `.venv`
7. `pip install -r requirements.txt`
8. Copy `.env.example` → `.env` and add login
9. Run `python scripts/run_part_a_validation.py` (or Part B / C)

---

## Common problems

| Problem | Fix |
|---|---|
| `python3: command not found` | Install Python; on Windows try `python` instead of `python3` |
| `pip: command not found` | Reinstall Python with pip / Add Python to PATH |
| Chrome does not open | Install Google Chrome from google.com/chrome |
| Login fails | Check email/password in `.env` |
| `ModuleNotFoundError` | Activate `.venv`, then `python -m pip install -r requirements.txt` |
| `No module named 'greenlet._greenlet'` | Repair the native wheel in the active environment: `python -m pip install --no-cache-dir --force-reinstall --only-binary=:all: greenlet`, then rerun the import check above. If it persists, recreate `.venv` on this machine and reinstall `requirements.txt`; do not copy a virtual environment between machines or Python versions. |
| Wrong folder | `cd` into `OwnStableAutomation` first |
| PowerShell activation blocked | Run `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` |

---

## Related docs

See [README.md](README.md) for what Part A / B / C validate, pytest commands, and project structure.
