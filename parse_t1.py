"""
Parse a Texas Railroad Commission T-1 (Monthly Transportation & Storage Report) PDF.

Structure (per fillable PDFs adopted by RRC in 2024):
  Page 1      -- Summary (Balance, Receipts/Leases/Other totals, Deliveries totals, End-of-Month)
  Page 1A (*) -- Receipts from Other Sources detail, one per district
  Page 1B (*) -- Deliveries detail, one per district
  Page 3  (*) -- Stock on hand detail (not used here)

Old scanned filings (pre-2024, many) yield zero extractable text — parse_t1()
returns a dict with status="scanned" in that case.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any

import pdfplumber


# ---- helpers ---------------------------------------------------------------


def _to_int(s: str | None) -> int | None:
    if s is None:
        return None
    s = s.replace(",", "").replace("$", "").strip()
    if not s or s in ("-", "—"):
        return 0
    m = re.match(r"^-?\d+$", s)
    return int(m.group()) if m else None


_NUM_RE = re.compile(r"-?\d{1,3}(?:,\d{3})+|-?\d+")


def _repair_split_numbers(line: str) -> str:
    """pdfplumber sometimes splits digits of a form-field number at the
    fillable-box boundary: '20,068,940' -> '2 0,068,940'. Stitch these
    back together when the right half is clearly a comma-formatted
    number (has at least one ',xxx' group)."""
    return re.sub(
        r"(?<!\d)(\d)\s+(\d{1,3}(?:,\d{3})+)(?!\d)",
        r"\1\2",
        line,
    )


def _last_number(line: str) -> int | None:
    """The rightmost integer on a line (that's where barrel totals sit on T-1s)."""
    nums = _NUM_RE.findall(line)
    return _to_int(nums[-1]) if nums else None


# ---- data classes ----------------------------------------------------------


@dataclass
class ReceiptRow:
    operator_name: str
    facility_name: str
    rrc_identifier: str | None
    barrels: int


@dataclass
class DeliveryRow:
    operator_name: str
    facility_name: str
    rrc_identifier: str | None
    barrels: int


@dataclass
class DistrictDetail:
    district: str
    receipts: list[ReceiptRow] = field(default_factory=list)
    receipts_total: int | None = None
    deliveries: list[DeliveryRow] = field(default_factory=list)
    deliveries_total: int | None = None


@dataclass
class T1Report:
    operator: str | None = None
    address: str | None = None
    registration_no: str | None = None
    p5_no: str | None = None
    district_top: str | None = None  # e.g. "ALL" or "08"
    month: int | None = None
    year: int | None = None

    # Summary page 1 numbers
    balance_begin: int | None = None
    frozen_stock_begin: int | None = None
    liquid_hc_begin: int | None = None
    total_stock_begin: int | None = None
    receipts_leases_crude: int | None = None
    receipts_leases_condensate: int | None = None
    receipts_leases_total: int | None = None
    receipts_other_total: int | None = None
    total_all_receipts: int | None = None
    deliveries_total_gross: int | None = None  # line 19
    overage: int | None = None
    shortage: int | None = None
    total_deliveries: int | None = None  # line 22
    total_stock_end: int | None = None
    frozen_stock_end: int | None = None
    liquid_hc_end: int | None = None
    balance_end: int | None = None

    districts: list[DistrictDetail] = field(default_factory=list)

    status: str = "ok"   # "ok" | "scanned" | "error"
    error: str | None = None
    source_pdf: str | None = None


# ---- page classifiers ------------------------------------------------------


_MONTHS = {m.lower(): i for i, m in enumerate(
    ["January", "February", "March", "April", "May", "June", "July", "August",
     "September", "October", "November", "December"], start=1)}

_MONTH_ABBR = {m.lower(): i for i, m in enumerate(
    ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
     "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"], start=1)}


def _collapse_doubles(s: str) -> str:
    """Some old T-1s render headings with every character doubled
    ('PPaaggee 11--AA'). Collapse runs of 2 identical chars to one so
    pattern matching can find the intended label."""
    return re.sub(r"(.)\1", r"\1", s)


def _parse_header(text: str, report: T1Report) -> None:
    """Pull the common header fields that appear on every page.
    Handles both 2024 fillable form (Month/Year <Month> <Year>) and
    older form (Month <Mon>-<YY>)."""
    for line in text.splitlines():
        # Modern: "Operator <name> Month/Year December 2025"
        m = re.match(r"\s*Operator\s+(.+?)\s+Month/Year\s+(\w+)\s+(\d{4})", line)
        if m:
            report.operator = report.operator or m.group(1).strip()
            mn = m.group(2).lower()
            if mn in _MONTHS:
                report.month = _MONTHS[mn]
            report.year = int(m.group(3))
            continue
        # Modern, numeric: "Operator <name> Month/Year 02/2025"
        m = re.match(r"\s*Operator\s+(.+?)\s+Month/Year\s+(\d{1,2})/(\d{4})", line)
        if m:
            report.operator = report.operator or m.group(1).strip()
            report.month = int(m.group(2))
            report.year = int(m.group(3))
            continue
        # Older: "Operator <name> Month Jan-24"  (may also come as two lines)
        m = re.match(r"\s*Operator\s+(.+?)\s+Month\s+(\w{3})-(\d{2})\s*$", line)
        if m:
            report.operator = report.operator or m.group(1).strip()
            mn = m.group(2).lower()
            if mn in _MONTH_ABBR:
                report.month = _MONTH_ABBR[mn]
            report.year = 2000 + int(m.group(3))
            continue
        # Also a standalone "Month Jan-24" line
        m = re.match(r"\s*Month\s+(\w{3})-(\d{2})\s*$", line)
        if m:
            mn = m.group(1).lower()
            if mn in _MONTH_ABBR and report.month is None:
                report.month = _MONTH_ABBR[mn]
            if report.year is None:
                report.year = 2000 + int(m.group(2))
            continue
        m = re.match(r"\s*Address\s+(.+?)(?:\s+Registration No\.\s*(\S+))?\s*$", line)
        if m:
            report.address = report.address or m.group(1).strip()
            if m.group(2):
                report.registration_no = report.registration_no or m.group(2).strip()
            continue
        # Registration on own segment. Old form prefixes with "T-1".
        m = re.search(r"Registration No\.\s*(?:T-1\s+)?(\S+)", line)
        if m and not report.registration_no:
            report.registration_no = m.group(1).strip()
        m = re.search(r"P-?5 No\.\s*(\S+)", line)
        if m:
            report.p5_no = report.p5_no or m.group(1).strip()
        m = re.search(r"RRC District\s+(\S+)", line)
        if m and report.district_top is None:
            report.district_top = m.group(1).strip()


def _page_kind(text: str) -> str:
    """Which T-1 page type this PDF page is.
    Modern form: 'Oil and Gas Division  Page 1A'.
    Older form:  'Page 1-A' or doubled-character 'PPaaggee 11--AA'."""
    for probe in (text, _collapse_doubles(text)):
        m = re.search(r"\bPage\s+(1-?A|1-?B|1|3)\b", probe)
        if m:
            code = m.group(1).replace("-", "")
            if code in ("1A", "1B", "1", "3"):
                return code
    return "unknown"


def _normalize_district(code: str | None) -> str | None:
    """Zero-pad single-digit districts so '3' and '03' match."""
    if not code:
        return code
    c = code.strip().upper()
    if re.fullmatch(r"\d", c):
        return "0" + c
    return c


def _this_page_district(text: str) -> str | None:
    """On 1A/1B pages the district is always a specific code, not 'ALL'.
    Some old forms embed the district in a wrapped line; try a looser scan."""
    m = re.search(r"RRC District\s+(\S+)", text)
    if m:
        return _normalize_district(m.group(1).strip())
    return None


# ---- page-1 (summary) parsing ---------------------------------------------


_SUMMARY_PATTERNS: list[tuple[str, re.Pattern]] = [
    # Modern fillable form (2024+)
    ("balance_begin",            re.compile(r"^\s*1\.\s*Balance Available for Movement \(Beginning of Month\)\s+([-\d,]+)")),
    ("frozen_stock_begin",       re.compile(r"^\s*2\.\s*Frozen Stock\s+([-\d,]+)")),
    ("liquid_hc_begin",          re.compile(r"^\s*3\.\s*Liquid Hydrocarbons in Line\s+([-\d,]+)")),
    ("total_stock_begin",        re.compile(r"^\s*4\.\s*Total Stock \(Beginning of Month\)\s+([-\d,]+)")),
    ("receipts_leases_crude",    re.compile(r"^\s*5\.\s*Receipts from Leases \(Crude\)\s+([-\d,]+)")),
    ("receipts_leases_condensate", re.compile(r"^\s*6\.\s*Receipts from Leases \(Condensate on Form PR\)\s+([-\d,]+)")),
    ("receipts_leases_total",    re.compile(r"^\s*7\.\s*Total\s+([-\d,]+)")),
    ("total_all_receipts",       re.compile(r"^\s*13\.\s*Total All Receipts\s+([-\d,]+)")),
    ("deliveries_total_gross",   re.compile(r"^\s*19\.\s*Total\s+([-\d,]+)")),
    ("overage",                  re.compile(r"^\s*20\.\s*Overage\s+([-\d,]+)")),
    ("shortage",                 re.compile(r"^\s*21\.\s*Shortage\s+([-\d,]+)")),
    ("total_deliveries",         re.compile(r"^\s*22\.\s*Total Deliveries\s+([-\d,]+)")),
    ("total_stock_end",          re.compile(r"^\s*23\.\s*Total Stock End of Month .*?\s+([-\d,]+)\s*$")),
    ("frozen_stock_end",         re.compile(r"^\s*24\.\s*Frozen Stock\s+([-\d,]+)")),
    ("liquid_hc_end",            re.compile(r"^\s*25\.\s*Liquid Hydrocarbons in Line\s+([-\d,]+)")),
    ("balance_end",              re.compile(r"^\s*26\.\s*Balance Available for Movement \(End of Month\)\s+([-\d,]+)")),
    # Older form (Rev. 3-22-72) with ALL-CAPS labels
    ("balance_begin",            re.compile(r"^\s*BALANCE AVAILABLE FOR MOVEMENT \(BEGINNING OF MONTH\)\s+([-\d,]+)", re.I)),
    ("frozen_stock_begin",       re.compile(r"^\s*FROZEN STOCK\s+([-\d,]+)", re.I)),
    ("liquid_hc_begin",          re.compile(r"^\s*LIQUID HYDROCARBONS IN LINE\s+([-\d,]+)", re.I)),
    ("total_stock_begin",        re.compile(r"^\s*TOTAL STOCK.*?\(BEGINNING OF MONTH\)\s+([-\d,]+)", re.I)),
    ("receipts_leases_crude",    re.compile(r"^\s*RECEIPTS FROM LEASES\s*-\s*CRUDE\s+([-\d,]+)", re.I)),
    ("receipts_leases_condensate", re.compile(r"^\s*RECEIPTS FROM LEASES\s*-\s*\(LIQUIDS FROM GAS.*?\)\s+([-\d,]+)", re.I)),
    ("total_all_receipts",       re.compile(r"^\s*TOTAL ALL RECEIPTS\s+([-\d,]+)", re.I)),
    ("total_deliveries",         re.compile(r"^\s*TOTAL DELIVERIES\s+([-\d,]+)", re.I)),
    ("balance_end",              re.compile(r"^\s*BALANCE AVAILABLE FOR MOVEMENT \(END OF MONTH\)\s+([-\d,]+)", re.I)),
    ("frozen_stock_end",         re.compile(r"^\s*FROZEN STOCK \(END OF MONTH\)\s+([-\d,]+)", re.I)),
]


def _parse_page1_summary(text: str, report: T1Report) -> None:
    for line in text.splitlines():
        for attr, pat in _SUMMARY_PATTERNS:
            if getattr(report, attr) is not None:
                continue
            m = pat.match(line)
            if m:
                setattr(report, attr, _to_int(m.group(1)))
                break

    # Receipts-from-other-sources subtotal (modern form).
    m = re.search(r"SEE ATTACHED PAGE 1-A\s+([-\d,]+)\s*\n\s*12\.\s*Total\s+([-\d,]+)", text)
    if m:
        report.receipts_other_total = _to_int(m.group(2))


# ---- page-1A (receipts) / 1B (deliveries) parsing -------------------------


_SECTION_LABELS = ("Frac Oil", "Imports", "Other", "Exports")


def _parse_detail_table(text: str, kind: str) -> tuple[list[Any], int | None]:
    """
    kind: "receipts" or "deliveries"
    Returns (rows, total).  Each row is a ReceiptRow or DeliveryRow.
    """
    rows: list[Any] = []
    total: int | None = None
    cls = ReceiptRow if kind == "receipts" else DeliveryRow

    # Find the table section. Rows start after the header line.
    # Modern:  "8. Received From 9. Facility Name 10. RRC Identifier 11. Actual Receipts"
    # Older:   "1 RECEIVED FROM 2 FACILITY NAME 3 RRC Number 4 Actual Receipts"
    if kind == "receipts":
        header_re = re.compile(
            r"^\s*(?:8\.\s*Received From|1\s+RECEIVED FROM)", re.I)
        # Old form uses "TOTAL DISTRICT XX <num>" or bare "TOTAL <num>";
        # modern uses "12. Total <num>".
        total_re = re.compile(
            r"^\s*(?:12\.\s*Total|TOTAL(?:\s+DISTRICT\s+\S+)?)\s+([-\d,]+)\s*$", re.I)
    else:
        header_re = re.compile(
            r"^\s*(?:15\.\s*Delivered To|1\s+DELIVERED TO)", re.I)
        total_re = re.compile(
            r"^\s*(?:19\.\s*Total|TOTAL(?:\s+DISTRICT\s+\S+)?)\s+([-\d,]+)\s*$", re.I)

    lines = text.splitlines()
    in_section = False
    current_sub = None  # e.g. "Frac Oil", "Imports", "Other"
    for raw_line in lines:
        line = _repair_split_numbers(raw_line)
        if not in_section:
            if header_re.match(line):
                in_section = True
            continue

        # End of detail: the "X. Total" line
        m = total_re.match(line)
        if m:
            total = _to_int(m.group(1))
            break

        stripped = line.strip()
        if not stripped or stripped == "None":
            continue

        # Subsection label lines end with " -" (e.g. "Frac Oil -", "Imports -", "Other -", "Exports -")
        sub_m = re.match(r"^(Frac Oil|Imports|Other|Exports)\s*-?\s*$", stripped)
        if sub_m:
            current_sub = sub_m.group(1)
            continue

        # Data row: "<operator> <facility...> <rrc-id?> <barrels>"
        # RRC identifier has the form DD-DDDD or <n>[A-Z]-DDDD (e.g. 08-3801, 8A-0332, 7B-0674)
        # Barrels is the last number on the line.
        bbls = _last_number(stripped)
        if bbls is None:
            continue

        # Strip the trailing barrels off the line
        # Use rfind to locate it reliably even when operator/facility contain numbers.
        bbl_str = f"{bbls:,}" if bbls >= 1000 else str(bbls)
        if bbl_str in stripped:
            pre = stripped[:stripped.rfind(bbl_str)].rstrip()
        else:
            # Fallback: strip any trailing number-like token
            pre = re.sub(r"\s*-?\d{1,3}(?:,\d{3})+\s*$|\s*-?\d+\s*$", "", stripped)

        # Now try to pull out an RRC identifier just before the barrels.
        # Sometimes the form puts only the P-5 number there instead (no hyphen),
        # which we treat as "no RRC id" and strip as noise.
        rrc = None
        rrc_m = re.search(r"\b(\d{1,2}[A-Z]?-\d{4})\s*$", pre)
        if rrc_m:
            rrc = rrc_m.group(1)
            pre = pre[:rrc_m.start()].rstrip()
        else:
            # Strip trailing bare P-5 digits (no RRC id) — e.g. "...STG T-1 802767"
            pre = re.sub(r"\s+\d{5,7}\s*$", "", pre).rstrip()

        # Strip "T-1" / "R-1" document indicators (trailing or as separator).
        pre = re.sub(r"\s+[TR]-?1\b", " ", pre).rstrip()
        pre = re.sub(r"\s{2,}", " ", pre)
        pre = pre.rstrip(" -,")

        # Remainder: operator (first N words) + facility (rest). We don't
        # have a reliable delimiter, so we lean on the RRC form's typical
        # operator naming: operators end in "L.P.", "LLC", "Inc.", "Co.",
        # "Corp.", "Ltd.", "LLP", "Pipeline", "Company". Fall back to a
        # 2-word split if no suffix is found.
        operator = pre
        facility = ""
        # Suffixes must end at a word boundary or explicit period — otherwise
        # e.g. \bCorp matches inside "Corporation". Use (?:\.|\b(?!\w)) for the
        # tail so only real endings count.
        _END = r"(?:\.|(?=\s|,|$|-))"
        suffixes = [
            rf"\bL\.?\s*P\.?{_END}",
            rf"\bL\.?L\.?C{_END}",
            rf"\bInc{_END}",
            rf"\bCompany{_END}",
            rf"\bCo{_END}",
            rf"\bCorp{_END}",
            rf"\bL\.?L\.?P{_END}",
            rf"\bLtd{_END}",
            r"\bPipeline\b", r"\bPipe Line\b",
        ]
        best_end = -1
        for suf in suffixes:
            for m in re.finditer(suf, pre):
                if m.end() > best_end:
                    best_end = m.end()
        if best_end > 0:
            operator = pre[:best_end].strip()
            facility = pre[best_end:].lstrip(" .,").strip()
        else:
            # No recognizable operator suffix — put everything in operator
            operator = pre
            facility = ""

        rows.append(cls(operator_name=operator, facility_name=facility,
                        rrc_identifier=rrc, barrels=bbls))

    return rows, total


# ---- top-level parser ------------------------------------------------------


def parse_t1(pdf_path: str | Path) -> dict:
    pdf_path = Path(pdf_path)
    report = T1Report(source_pdf=str(pdf_path))

    try:
        pdf = pdfplumber.open(pdf_path)
    except Exception as e:
        report.status = "error"
        report.error = f"pdfplumber open failed: {e}"
        return asdict(report)

    total_text_len = 0
    district_accum: dict[str, DistrictDetail] = {}

    try:
        for page in pdf.pages:
            text = page.extract_text() or ""
            total_text_len += len(text)
            if not text.strip():
                continue

            _parse_header(text, report)
            kind = _page_kind(text)

            if kind == "1":
                _parse_page1_summary(text, report)
            elif kind == "1A":
                d = _this_page_district(text) or "unknown"
                det = district_accum.setdefault(d, DistrictDetail(district=d))
                rows, total = _parse_detail_table(text, "receipts")
                det.receipts.extend(rows)
                # Only set total once (first 1A page per district carries it)
                if det.receipts_total is None and total is not None:
                    det.receipts_total = total
            elif kind == "1B":
                d = _this_page_district(text) or "unknown"
                det = district_accum.setdefault(d, DistrictDetail(district=d))
                rows, total = _parse_detail_table(text, "deliveries")
                det.deliveries.extend(rows)
                if det.deliveries_total is None and total is not None:
                    det.deliveries_total = total
            # page "3" (stock on hand) and "unknown" — ignore
    finally:
        pdf.close()

    if total_text_len < 200:
        report.status = "scanned"
        report.error = "PDF has little/no extractable text (likely scanned image)"

    report.districts = list(district_accum.values())
    return asdict(report)


# ---- quick CLI test --------------------------------------------------------


if __name__ == "__main__":
    import json, sys
    if len(sys.argv) < 2:
        print("usage: python parse_t1.py <path-to-pdf>")
        sys.exit(1)
    rep = parse_t1(sys.argv[1])
    print(json.dumps(rep, indent=2, default=str))
