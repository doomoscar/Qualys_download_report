#!/usr/bin/env python3
"""
Qualys Report Downloader (XLSX only) — handles 'RESULTS' preamble
- Fetches an existing Qualys report by ID
- Skips preamble lines until a line equal to 'RESULTS'
- Parses the CSV table that follows
- Saves ONLY an .xlsx file to Desktop/Qualys_reports

Creds via env vars: QUALYS_USERNAME, QUALYS_PASSWORD
Deps: requests, pandas, openpyxl
"""

from __future__ import annotations

import os
import sys
import getpass
from pathlib import Path
from datetime import datetime
from xml.etree import ElementTree as ET
import io

import requests
from requests.adapters import HTTPAdapter, Retry
import pandas as pd

# =========================
# ---- CONFIG CONSTANTS ----
# =========================
QUALYS_BASE_URL = "https://qualysguard.qg2.apps.qualys.com"  # change if needed
REPORT_ID = 21460099  # <-- put your Qualys Report ID here
OUTPUT_DIR = Path.home() / "Desktop" / "Qualys_reports"      # change if needed
XLSX_SHEET_NAME = "Report"
VERIFY_SSL = True
TIMEOUT_SECS = 120
APP_HEADER = "QualysReportDownloader"
# =========================


def _session_with_retries() -> requests.Session:
    s = requests.Session()
    retries = Retry(
        total=5,
        backoff_factor=0.6,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET", "POST"),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retries)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({
        "X-Requested-With": APP_HEADER,
        # Qualys often returns text/plain for CSV; accept anything text/csv-like.
        "Accept": "text/csv, application/csv, text/plain, */*",
    })
    return s


def _get_credentials() -> tuple[str, str]:
    user = os.getenv("QUALYS_USER")
    pwd = os.getenv("QUALYS_PASSWORD")
    if not user:
        user = input("QUALYS_USERNAME: ").strip()
    if not pwd:
        pwd = getpass.getpass("QUALYS_PASSWORD: ").strip()
    return user, pwd


def _qualys_fetch_report_bytes(session: requests.Session, username: str, password: str, report_id: int | str) -> bytes:
    """Fetch the report and return raw bytes. Raise if Qualys returns an XML error."""
    url = f"{QUALYS_BASE_URL}/api/2.0/fo/report/"
    data = {"action": "fetch", "id": str(report_id)}

    resp = session.post(url, data=data, auth=(username, password),
                        timeout=TIMEOUT_SECS, verify=VERIFY_SSL)

    if resp.status_code != 200:
        # Parse Qualys XML error when possible
        if "xml" in resp.headers.get("Content-Type", "").lower() or resp.text.strip().startswith("<"):
            try:
                root = ET.fromstring(resp.text)
                code = root.findtext(".//CODE", default="N/A")
                text = root.findtext(".//TEXT", default=resp.text[:500])
                raise ValueError(f"HTTP {resp.status_code} from Qualys. Code={code}; Message={text}")
            except ET.ParseError:
                pass
        raise ValueError(f"HTTP {resp.status_code} from Qualys. Body (truncated): {resp.text[:500]!r}")

    # Even with 200, Qualys can return an XML error payload—detect that.
    body_preview = resp.text.lstrip()
    if body_preview.startswith("<"):
        # XML payload (likely not a CSV report or an error)
        try:
            root = ET.fromstring(resp.text)
            if root.find(".//SERVICE_ERROR") is not None or root.find(".//CODE") is not None:
                code = root.findtext(".//CODE", default="N/A")
                text = root.findtext(".//TEXT", default="Unknown error")
                raise ValueError(f"Qualys returned an error XML: Code={code}; Message={text}")
        except ET.ParseError:
            pass
        raise ValueError("Received XML instead of CSV; ensure the saved report is configured for CSV output.")
    return resp.content


def _extract_results_table_text(csv_like_text: str) -> str:
    """
    Qualys CSVs may include a header/preamble and a line 'RESULTS' before the real CSV header.
    This function returns only the table (header + data) that follows the 'RESULTS' line.
    """
    lines = csv_like_text.splitlines()
    # Normalize whitespace and quotes around RESULTS
    results_idx = None
    for i, raw in enumerate(lines):
        token = raw.strip().strip('"').strip("'")
        if token.upper() == "RESULTS":
            results_idx = i
            break
    if results_idx is None:
        # No RESULTS marker found — assume entire payload is the table already.
        return csv_like_text

    # Expect header on the next non-empty line
    j = results_idx + 1
    while j < len(lines) and not lines[j].strip():
        j += 1
    table_lines = lines[j:] if j < len(lines) else []
    if not table_lines:
        raise ValueError("Found 'RESULTS' marker but no table content after it.")
    return "\n".join(table_lines)


def _csv_bytes_to_dataframe_qualys(csv_bytes: bytes) -> pd.DataFrame:
    """
    Convert Qualys CSV-like bytes (possibly with preamble + RESULTS line) to DataFrame.
    Tries UTF-8 variants then latin-1 for safety.
    """
    last_error = None
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            text = csv_bytes.decode(enc, errors="strict")
            table_text = _extract_results_table_text(text)
            return pd.read_csv(io.StringIO(table_text))
        except Exception as e:
            last_error = e
            continue
    # Final attempt: pass bytes through; pandas will try to guess
    try:
        return pd.read_csv(io.BytesIO(csv_bytes))
    except Exception as e:
        raise ValueError(f"Could not parse CSV content. Last error: {last_error}; final attempt error: {e}") from e


def _timestamped_basename(prefix: str = "qualys_report") -> str:
    return f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"


def save_dataframe_to_xlsx(df: pd.DataFrame, xlsx_path: Path, sheet_name: str) -> None:
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)


def main() -> int:
    if REPORT_ID in (None, "", 0):
        print("Please set a valid REPORT_ID constant.", file=sys.stderr)
        return 2

    username, password = _get_credentials()
    session = _session_with_retries()

    print(f"Fetching Qualys report ID {REPORT_ID} from {QUALYS_BASE_URL} …")
    try:
        raw_bytes = _qualys_fetch_report_bytes(session, username, password, REPORT_ID)
    except Exception as e:
        print(f"[ERROR] Failed to fetch report: {e}", file=sys.stderr)
        return 1

    try:
        df = _csv_bytes_to_dataframe_qualys(raw_bytes)
    except Exception as e:
        print(f"[ERROR] Failed to parse CSV content: {e}", file=sys.stderr)
        return 1

    xlsx_name = _timestamped_basename("qualys_report") + ".xlsx"
    xlsx_path = OUTPUT_DIR / xlsx_name

    try:
        save_dataframe_to_xlsx(df, xlsx_path, XLSX_SHEET_NAME)
        print(f"Saved XLSX: {xlsx_path}")
    except Exception as e:
        print(f"[ERROR] Failed to save XLSX: {e}", file=sys.stderr)
        return 1

    print("Done.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
