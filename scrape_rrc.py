"""
Scrape TX RRC T-1 (Transportation/Storage) filings from rrcsearch3.neubus.com
for every registration number in registrations.json.

Architecture
------------
1. Playwright launches a real Chrome briefly, lets the page's reCAPTCHA v3 flow
   issue a public Keycloak bearer token (stored in window.currentPublicToken).
2. Token + CSRF + cookies are harvested; browser closes.
3. requests.Session hits /getSearchImages directly, paginating until all
   filings per registration are retrieved.
4. Results are flattened and written to rrc_data_<YYYY-MM-DD>.xlsx:
     - Summary sheet (one row per registration with counts + operator)
     - One sheet per registration (full filing-by-filing log)

Run:  python scrape_rrc.py
Filter to a subset:  python scrape_rrc.py 08-0169 7C-0444
"""
from __future__ import annotations

import json
import re
import sys
import time
from datetime import datetime, date, timezone
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import requests
from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
REGS_FILE = HERE / "registrations.json"
PORTAL_URL = "https://rrcsearch3.neubus.com/search-profile?profileId=29"
BASE = "https://rrcsearch3.neubus.com"
PROFILE_ID = 29  # T-1 Transportation / Storage Reports
PAGE_SIZE = 100  # server-side max we've seen work fine
OUTPUT_XLSX = HERE / f"rrc_data_{date.today().isoformat()}.xlsx"

# User-facing date filter. Change these if you want a different window.
FILTER_START = date(2024, 1, 1)
FILTER_END = date(2100, 1, 1)  # effectively "today"

# Columns written to each per-registration sheet (in order).
FIELD_COLUMNS = [
    "registration_number",
    "report_period_year",
    "report_period_month",
    "operator_name",
    "operator_number",
    "gatherer_code",
    "processing_date",
    "last_updated_on",
    "submitter_firstname",
    "submitter_lastname",
    "submitter_email",
    "missing_information",
    "box_type",
    "boxnumber",
    "boxpart",
    "doc_id",
]


# ---------------------------------------------------------------------- session


class RRCSession:
    """Holds the public-token/CSRF/cookie bundle needed to call the JSON API."""

    def __init__(self) -> None:
        self.token: str | None = None
        self.csrf: str | None = None
        self.cookies: dict[str, str] = {}
        self.user_agent: str = ""

    def bootstrap(self) -> None:
        print("[bootstrap] launching Chrome to obtain public reCAPTCHA token...")
        with sync_playwright() as p:
            # reCAPTCHA v3 scores headless browsers too low; must be headful.
            browser = p.chromium.launch(channel="chrome", headless=False)
            context = browser.new_context()
            page = context.new_page()
            page.goto(PORTAL_URL, wait_until="networkidle", timeout=60_000)

            # Wait up to 60s for the public token
            token = None
            for _ in range(60):
                token = page.evaluate("() => window.currentPublicToken || null")
                if token:
                    break
                time.sleep(1)
            if not token:
                browser.close()
                raise RuntimeError("Public token never populated — site may require login.")

            csrf = page.evaluate(
                "() => document.querySelector('meta[name=\"csrf-token\"]')?.content || null"
            )
            ua = page.evaluate("() => navigator.userAgent")
            cookies = {c["name"]: c["value"] for c in context.cookies()}

            browser.close()

        self.token = token
        self.csrf = csrf
        self.user_agent = ua
        self.cookies = cookies
        print(f"[bootstrap] got token ({len(token)} chars), csrf ({len(csrf or '')} chars), "
              f"{len(cookies)} cookies")

    def session(self) -> requests.Session:
        s = requests.Session()
        s.headers.update({
            "authorization": f"Bearer {self.token}",
            "x-csrf-token": self.csrf or "",
            "x-xsrf-token": self.csrf or "",
            "x-requested-with": "XMLHttpRequest",
            "content-type": "application/json",
            "accept": "application/json, text/plain, */*",
            "origin": BASE,
            "referer": f"{PORTAL_URL}&se=",
            "user-agent": self.user_agent,
        })
        for k, v in self.cookies.items():
            s.cookies.set(k, v, domain="rrcsearch3.neubus.com")
        return s


# ------------------------------------------------------------------ API helpers


def search_page(s: requests.Session, reg: str, page: int, page_size: int = PAGE_SIZE) -> dict:
    body = {
        "excludeName": "",
        "excludeValue": "",
        "extraParams": "",
        "includeName": "",
        "order": "desc",
        "orderBy": "report_period_year",
        "page": page,
        "pageSize": page_size,
        "profile": PROFILE_ID,
        "recordFromDate": None,
        "recordToDate": None,
        "saveSearch": "false",
        "Searchitems": {
            "item": [{
                "key": "registration_number",
                "value": reg,
                "label": "Registration Number",
                "type": "TEXT",
            }]
        },
        "strict": "true",
    }
    r = s.post(f"{BASE}/getSearchImages", json=body, timeout=60)
    r.raise_for_status()
    data = r.json()
    if data.get("message") != "success":
        raise RuntimeError(f"Search failed for {reg}: {data}")
    return data["data"]["data"]


def flatten_image(image: dict) -> dict:
    """Turn image_fields[{field_name,field_value}] into a flat dict."""
    out: dict[str, Any] = {"doc_id": image.get("doc_id")}
    for pair in image.get("image_fields", []):
        out[pair["field_name"]] = pair.get("field_value")
    return out


def fetch_all_filings(s: requests.Session, reg: str) -> list[dict]:
    records: list[dict] = []
    page = 1
    total = None
    while True:
        payload = search_page(s, reg, page)
        # Server returns [] when there are no results at all.
        if not isinstance(payload, dict):
            if total is None:
                total = 0
                print(f"    {reg}: 0 total filings (no records)", flush=True)
            break
        meta = payload.get("meta", {})
        images = payload.get("search_results", {}).get("images", [])
        if total is None:
            total = int(meta.get("num_images", 0))
            print(f"    {reg}: {total} total filings", flush=True)
        records.extend(flatten_image(img) for img in images)
        if len(records) >= total or not images:
            break
        page += 1
    return records


def in_date_window(rec: dict) -> bool:
    """Keep rows whose report period falls in [FILTER_START, FILTER_END]."""
    y = rec.get("report_period_year")
    m = rec.get("report_period_month")
    if not y or not m:
        return False
    try:
        d = date(int(y), int(m), 1)
    except Exception:
        return False
    return FILTER_START <= d <= FILTER_END


# ------------------------------------------------------------------ xlsx writer


_SAFE_SHEET_NAME_RE = re.compile(r"[\\/*?:\[\]]")


def safe_sheet_name(name: str) -> str:
    return _SAFE_SHEET_NAME_RE.sub("_", name)[:31]


def write_sheet(wb, sheet_title: str, rows: list[dict], source_sheet: str, pipeline_name: str) -> None:
    ws = wb.create_sheet(safe_sheet_name(sheet_title))

    header_fill = PatternFill("solid", fgColor="002E69")
    header_font = Font(bold=True, color="FFFFFF")

    # Metadata band at top
    ws.cell(row=1, column=1, value="Registration").font = Font(bold=True)
    ws.cell(row=1, column=2, value=sheet_title)
    ws.cell(row=2, column=1, value="Source sheet").font = Font(bold=True)
    ws.cell(row=2, column=2, value=source_sheet)
    ws.cell(row=3, column=1, value="Pipeline (src)").font = Font(bold=True)
    ws.cell(row=3, column=2, value=pipeline_name or "")
    ws.cell(row=4, column=1, value="Filings in window").font = Font(bold=True)
    ws.cell(row=4, column=2, value=len(rows))

    header_row = 6
    for idx, col in enumerate(FIELD_COLUMNS, 1):
        c = ws.cell(row=header_row, column=idx, value=col)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center")

    # Sort rows by year desc, month desc
    def sort_key(r: dict) -> tuple[int, int]:
        try:
            return (int(r.get("report_period_year") or 0), int(r.get("report_period_month") or 0))
        except ValueError:
            return (0, 0)

    for i, row in enumerate(sorted(rows, key=sort_key, reverse=True), start=header_row + 1):
        for j, col in enumerate(FIELD_COLUMNS, 1):
            ws.cell(row=i, column=j, value=row.get(col))

    # Column widths
    widths = {
        "registration_number": 18, "report_period_year": 8, "report_period_month": 8,
        "operator_name": 32, "operator_number": 12, "gatherer_code": 12,
        "processing_date": 24, "last_updated_on": 14,
        "submitter_firstname": 16, "submitter_lastname": 16, "submitter_email": 28,
        "missing_information": 18, "box_type": 10, "boxnumber": 10, "boxpart": 14,
        "doc_id": 48,
    }
    for idx, col in enumerate(FIELD_COLUMNS, 1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(col, 14)
    ws.freeze_panes = "A7"


def write_summary(wb, summary_rows: list[dict]) -> None:
    ws = wb.create_sheet("Summary", 0)
    headers = [
        "Registration", "Source Sheet", "Pipeline (src)",
        "Operator Name (latest)", "Operator Number",
        "Total Filings", "Filings In Window",
        "Earliest Period", "Latest Period",
        "Scraped At (UTC)",
    ]
    header_fill = PatternFill("solid", fgColor="002E69")
    header_font = Font(bold=True, color="FFFFFF")
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=j, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(summary_rows, start=2):
        for j, key in enumerate(headers, 1):
            ws.cell(row=i, column=j, value=row.get(key))
    widths = [16, 22, 24, 32, 14, 14, 16, 14, 14, 22]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


# ------------------------------------------------------------------------ main


def main(filter_regs: list[str] | None = None) -> None:
    if not REGS_FILE.exists():
        raise SystemExit("registrations.json missing. Run extract_registrations.py first.")
    regs_payload = json.loads(REGS_FILE.read_text())
    sheet_to_info: dict[str, dict] = regs_payload["sheets"]

    # Build reg -> [source_sheet, pipeline_name] map (a reg can appear on multiple sheets)
    reg_to_sources: dict[str, list[tuple[str, str]]] = {}
    for sheet_name, info in sheet_to_info.items():
        for reg in info["registrations"]:
            reg_to_sources.setdefault(reg, []).append((sheet_name, info.get("pipeline_name") or ""))

    unique_regs = sorted(reg_to_sources)
    if filter_regs:
        unique_regs = [r for r in unique_regs if r in filter_regs]
        if not unique_regs:
            raise SystemExit(f"No matching registrations after filter: {filter_regs}")

    print(f"Scraping {len(unique_regs)} registration(s):")
    for r in unique_regs:
        srcs = ", ".join(s[0] for s in reg_to_sources[r])
        print(f"  {r}  <-  [{srcs}]")

    rrc = RRCSession()
    rrc.bootstrap()
    s = rrc.session()

    wb = openpyxl.Workbook()
    # Remove default sheet; we'll add Summary first, then per-reg sheets
    default = wb.active
    wb.remove(default)

    summary_rows: list[dict] = []
    scraped_ts = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%SZ")

    for i, reg in enumerate(unique_regs, 1):
        print(f"[{i}/{len(unique_regs)}] {reg}", flush=True)
        try:
            all_rows = fetch_all_filings(s, reg)
        except requests.HTTPError as e:
            if e.response is not None and e.response.status_code == 401:
                print("    401 — re-bootstrapping token and retrying once")
                rrc.bootstrap()
                s = rrc.session()
                all_rows = fetch_all_filings(s, reg)
            else:
                raise

        in_window = [r for r in all_rows if in_date_window(r)]
        source_sheet, pipeline_name = reg_to_sources[reg][0]

        # Per-registration sheet
        sheet_title = reg
        write_sheet(wb, sheet_title, in_window, source_sheet=source_sheet, pipeline_name=pipeline_name)

        # Summary row
        periods = sorted(
            (int(r["report_period_year"]), int(r["report_period_month"]))
            for r in all_rows
            if (r.get("report_period_year") or "").isdigit()
            and (r.get("report_period_month") or "").isdigit()
        )
        earliest = f"{periods[0][0]}-{periods[0][1]:02d}" if periods else ""
        latest = f"{periods[-1][0]}-{periods[-1][1]:02d}" if periods else ""

        # Operator from latest record in window (fall back to any)
        op_name = op_num = ""
        candidates = in_window or all_rows
        if candidates:
            candidates_sorted = sorted(
                candidates,
                key=lambda r: (int(r.get("report_period_year") or 0), int(r.get("report_period_month") or 0)),
                reverse=True,
            )
            op_name = candidates_sorted[0].get("operator_name") or ""
            op_num = candidates_sorted[0].get("operator_number") or ""

        summary_rows.append({
            "Registration": reg,
            "Source Sheet": source_sheet,
            "Pipeline (src)": pipeline_name,
            "Operator Name (latest)": op_name,
            "Operator Number": op_num,
            "Total Filings": len(all_rows),
            "Filings In Window": len(in_window),
            "Earliest Period": earliest,
            "Latest Period": latest,
            "Scraped At (UTC)": scraped_ts,
        })

    write_summary(wb, summary_rows)
    wb.save(OUTPUT_XLSX)
    print()
    print(f"Done. Wrote {OUTPUT_XLSX.name}")
    print(f"  {len(summary_rows)} registrations, "
          f"{sum(r['Filings In Window'] for r in summary_rows)} filings in window "
          f"(of {sum(r['Total Filings'] for r in summary_rows)} total on file)")


if __name__ == "__main__":
    main(sys.argv[1:] or None)
