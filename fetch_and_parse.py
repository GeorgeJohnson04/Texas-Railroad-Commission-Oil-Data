"""
Fetch + parse all in-window T-1 PDFs for every registration in registrations.json.

Flow:
  1. Bootstrap session (Playwright -> token/csrf/cookies).
  2. For each reg, list filings in [2024-01, today].
  3. For each filing, walk doc_id -> pieces -> files -> download PDF nuid.
  4. Cache raw PDF at pdfs/<reg>/<YYYY-MM>.pdf (skip if already on disk).
  5. Run parse_t1.parse_t1() and cache JSON at parsed/<reg>/<YYYY-MM>.json.

Re-runs are cheap: cached files are reused.
CLI: python fetch_and_parse.py [reg ...]  (empty = all 34)
"""
from __future__ import annotations

import json
import sys
import time
from datetime import date
from pathlib import Path
from typing import Any

import requests

from parse_t1 import parse_t1
from scrape_rrc import (
    RRCSession, fetch_all_filings, in_date_window,
    REGS_FILE, BASE, PROFILE_ID,
)


HERE = Path(__file__).resolve().parent
PDF_DIR = HERE / "pdfs"
PARSED_DIR = HERE / "parsed"
PDF_DIR.mkdir(exist_ok=True)
PARSED_DIR.mkdir(exist_ok=True)

FS_BASE = "https://rrcsearch3fs.neubus.com"

# Global per-request sleep to stay under the site's rate limit.
REQUEST_SLEEP = 0.4  # seconds

# Exponential backoff on 429 Too Many Requests
_BACKOFFS = (15, 45, 120, 300)


def _with_retry(fn, *args, reauth=None, **kwargs):
    """Run fn, retrying on HTTP 429/401/403 or connection/read timeouts.
    On 401/403 call reauth() (rebootstrap the session) before retrying."""
    last_err = None
    for attempt, wait in enumerate([0] + list(_BACKOFFS)):
        if wait:
            print(f"        transient error ({last_err}); sleep {wait}s, retry {attempt}",
                  flush=True)
            time.sleep(wait)
        try:
            return fn(*args, **kwargs)
        except requests.HTTPError as e:
            code = e.response.status_code if e.response is not None else None
            if code in (401, 403) and reauth is not None:
                last_err = str(code)
                print(f"        {code} auth expired; re-bootstrapping session",
                      flush=True)
                try:
                    reauth()
                except Exception as re:
                    print(f"        reauth failed: {re}")
                if attempt == len(_BACKOFFS):
                    raise
                continue
            if code == 429:
                last_err = "429"
                if attempt == len(_BACKOFFS):
                    raise
                continue
            raise
        except (requests.ConnectionError, requests.Timeout) as e:
            last_err = type(e).__name__
            if attempt == len(_BACKOFFS):
                raise
            continue
    raise RuntimeError("retry loop exhausted")


def get_doc_pieces(s: requests.Session, doc_id: str) -> list[dict]:
    time.sleep(REQUEST_SLEEP)
    r = s.post(f"{BASE}/getViewRecordOauth",
               json={"doc_id": doc_id, "profile_id": PROFILE_ID}, timeout=60)
    r.raise_for_status()
    return r.json()["data"]["data"]["Main"]


def get_piece_files(s: requests.Session, image_id: str) -> list[dict]:
    time.sleep(REQUEST_SLEEP)
    body = {"profile_id": PROFILE_ID, "image_id": image_id,
            "page": 1, "page_size": 10, "order_by": "", "order": ""}
    r = s.post(f"{BASE}/getTabFilesOauth", json=body, timeout=60)
    r.raise_for_status()
    return r.json()["data"]["data"]["files"]


def download_pdf(s: requests.Session, nuid: str, out_path: Path) -> int:
    time.sleep(REQUEST_SLEEP)
    url = f"{FS_BASE}/api/v1/single/{nuid}?profileId={PROFILE_ID}"
    r = s.get(url, timeout=180)
    r.raise_for_status()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_bytes(r.content)
    return len(r.content)


def period_key(rec: dict) -> str:
    y = str(rec.get("report_period_year") or "").zfill(4)
    m = str(rec.get("report_period_month") or "").zfill(2)
    return f"{y}-{m}"


def process_filing(get_session, reg: str, rec: dict, reauth) -> dict:
    """Download + parse one filing. get_session() returns the (possibly
    rebootstrapped) requests.Session. reauth() rebuilds the session."""
    period = period_key(rec)
    pdf_path = PDF_DIR / reg / f"{period}.pdf"
    parsed_path = PARSED_DIR / reg / f"{period}.json"

    if parsed_path.exists():
        return {"reg": reg, "period": period, "status": "cached-parse"}

    if not pdf_path.exists():
        # Walk doc_id -> pieces -> files, pick the PDF
        doc_id = rec["doc_id"]
        try:
            pieces = _with_retry(
                lambda: get_doc_pieces(get_session(), doc_id),
                reauth=reauth)
        except (requests.HTTPError, requests.ConnectionError,
                requests.Timeout) as e:
            return {"reg": reg, "period": period, "status": "error",
                    "error": f"pieces: {e}"}
        nuid = None
        piece_name = None
        for piece in pieces:
            try:
                files = _with_retry(
                    lambda: get_piece_files(get_session(), piece["doc_id"]),
                    reauth=reauth)
            except (requests.HTTPError, requests.ConnectionError,
                    requests.Timeout):
                continue
            for f in files:
                name = (f.get("name") or "").lower()
                if name.endswith(".pdf"):
                    nuid = f["nuid"]
                    piece_name = f["name"]
                    break
            if nuid:
                break
        if not nuid:
            return {"reg": reg, "period": period, "status": "no-pdf"}

        try:
            size = _with_retry(
                lambda: download_pdf(get_session(), nuid, pdf_path),
                reauth=reauth)
        except (requests.HTTPError, requests.ConnectionError,
                requests.Timeout) as e:
            return {"reg": reg, "period": period, "status": "error",
                    "error": f"download: {e}"}
        dl_note = f"dl:{size} {piece_name}"
    else:
        dl_note = "cached-pdf"

    try:
        report = parse_t1(pdf_path)
    except Exception as e:
        return {"reg": reg, "period": period, "status": "error",
                "error": f"parse: {e}"}

    # Augment with meta from search index (registration in particular).
    # When the PDF is scanned, header fields don't parse -- fall back to
    # the search index for year/month/operator so period columns align.
    report["source_registration"] = reg
    report["search_meta"] = {k: rec.get(k) for k in (
        "operator_name", "operator_number", "processing_date", "doc_id",
        "report_period_year", "report_period_month",
    )}
    if not report.get("year"):
        y = rec.get("report_period_year")
        report["year"] = int(y) if (y or "").isdigit() else None
    if not report.get("month"):
        m = rec.get("report_period_month")
        report["month"] = int(m) if (m or "").isdigit() else None
    if not report.get("operator") and rec.get("operator_name"):
        report["operator"] = rec.get("operator_name")
    parsed_path.parent.mkdir(parents=True, exist_ok=True)
    parsed_path.write_text(json.dumps(report, indent=2, default=str))
    return {"reg": reg, "period": period, "status": report["status"],
            "note": dl_note}


def main(filter_regs: list[str] | None = None) -> None:
    regs_payload = json.loads(REGS_FILE.read_text())
    unique_regs = sorted(regs_payload["unique_registrations"])
    if filter_regs:
        unique_regs = [r for r in unique_regs if r in filter_regs]

    rrc = RRCSession()
    rrc.bootstrap()
    session_holder = {"s": rrc.session()}

    def get_session():
        return session_holder["s"]

    def reauth():
        rrc.bootstrap()
        session_holder["s"] = rrc.session()

    totals = {"ok": 0, "scanned": 0, "cached-parse": 0, "no-pdf": 0, "error": 0}

    for i, reg in enumerate(unique_regs, 1):
        print(f"\n[{i}/{len(unique_regs)}] {reg}", flush=True)
        try:
            all_rows = _with_retry(
                lambda: fetch_all_filings(get_session(), reg),
                reauth=reauth)
        except (requests.HTTPError, requests.ConnectionError,
                requests.Timeout) as e:
            print(f"    search failed: {e}")
            continue

        in_win = [r for r in all_rows if in_date_window(r)]
        in_win.sort(key=period_key)
        print(f"    {len(in_win)} filings in window")

        for j, rec in enumerate(in_win, 1):
            result = process_filing(get_session, reg, rec, reauth)
            status = result["status"]
            totals[status] = totals.get(status, 0) + 1
            extra = result.get("note") or result.get("error") or ""
            print(f"      [{j}/{len(in_win)}] {result['period']}  "
                  f"{status}  {extra}", flush=True)

    print("\n=== Totals ===")
    for k, v in totals.items():
        print(f"  {k}: {v}")


if __name__ == "__main__":
    main(sys.argv[1:] or None)
