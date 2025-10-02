# Qualys Report Downloader (XLSX only)

This Python script downloads an existing **Qualys report** by ID, handles the
CSV format (including Qualys’ preamble and `RESULTS` marker), and saves **only**
an `.xlsx` file to your Desktop in the folder `Qualys_reports`.

- API Endpoint: `/api/2.0/fo/report/?action=fetch`
- Platform URL: `https://qualysguard.qg2.apps.qualys.com`
- Output: `~/Desktop/Qualys_reports/qualys_report_YYYYMMDD_HHMMSS.xlsx`
- Compatible with: macOS, Linux, Windows

---

## Features

- Connects to the Qualys API to fetch a saved report by **report ID**.
- Handles Qualys CSV reports that include preamble text and a `RESULTS` marker.
- Parses the table into a **pandas DataFrame** and exports directly to `.xlsx`.
- Retries on transient HTTP errors and handles XML error payloads.
- Saves **only XLSX** (no intermediate CSV written to disk).
- Works across platforms (macOS, Linux, Windows).

---

## Prerequisites

- **Python 3.9+** recommended
- Access to **QualysGuard** with permission to fetch saved reports
- A valid **Report ID** for a CSV-formatted saved report

---

## Installation

```bash
# 1) Clone or download this repo
git clone <your-repo-url>
cd <repo-folder>

# 2) (Recommended) Create a virtual environment
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate

# 3) Install dependencies
pip install -r requirements.txt

---

## Configuration

Open the script (qualys_report_downloader.py) and adjust the constants at the top:

QUALYS_BASE_URL = "https://qualysguard.qg2.apps.qualys.com"
REPORT_ID = 123456  # <-- your Qualys saved report ID (must be CSV format)
OUTPUT_DIR = Path.home() / "Desktop" / "Qualys_reports"
XLSX_SHEET_NAME = "Report"
VERIFY_SSL = True   # Keep True unless you explicitly need to disable SSL checks


---

## Credentials
Set your Qualys username and password via environment variables for security:

macOS / Linux
export QUALYS_USERNAME="your_username"
export QUALYS_PASSWORD="your_password"

Windows (PowerShell)
setx QUALYS_USERNAME "your_username"
setx QUALYS_PASSWORD "your_password"
# reopen the shell for the variables to take effect


---

## Usage
Run the script after installation:

python qualys_report_downloader.py

---


## Example Output
Fetching Qualys report ID 123456 from https://qualysguard.qg2.apps.qualys.com …
Saved XLSX: /Users/oscar/Desktop/Qualys_reports/qualys_report_20251002_153015.xlsx
Done.


## How it Works

- Makes a POST request to Qualys: /api/2.0/fo/report/ with action=fetch and id.
- If response is XML, the script checks for errors (e.g. invalid report ID, wrong format).
- If response is CSV-like text, the script:
-- Skips all lines before the RESULTS marker.
-- Uses the line immediately after as the CSV header.
-- Loads rows into a pandas DataFrame.
-- Exports the DataFrame to an XLSX file with openpyxl.