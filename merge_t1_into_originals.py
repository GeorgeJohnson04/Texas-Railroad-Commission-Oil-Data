"""
Merge T-1 sheet data into the user's original pipeline sheets.

Strategy: for each (original, t1) pair, match facility rows by
(operator, facility) and periods by date header in row 5. If an original
Oil cell is empty, copy the T-1 Oil value into it. Preserve all
formatting and existing formulas. Never overwrite a populated cell.
"""
from __future__ import annotations

import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

HERE = Path(__file__).resolve().parent
SRC = HERE / "Latest Rail Road Commision T-1 Filing - with T-1 volumes v2.xlsx"
OUT = HERE / "Latest Rail Road Commision T-1 Filing - with T-1 volumes v3.xlsx"

# original_sheet -> T-1 sheet (single-reg)
MAPPING = {
    "Nu-Star":         "NuStar - Wichita Falls",
    "EPIC":            "EPIC T-1",
    "Cactus 1":        "Cactus 1 T-1",
    "Cactus 2":        "Cactus 2 T-1",
    "Gray Oak":        "Gray Oak T-1",
    "Sunrise":         "Sunrise 2",
    "Wink-Webster":    "Wink to Webster",
    "WTG":             "West Texas Gulf",
    "M2E":             "Midland to Echo",
    "Centurion":       "Centurion Pipeline",
    "Permian Express": "Permian Express T-1",
}

SKIP_LABELS = {
    "receipts from others", "deliveries", "build/(draw)",
    "ending pipeline balance", "check", "pipeline name",
    "registration number", "facility",
}


def _norm(s: object) -> str:
    if s is None:
        return ""
    t = str(s).lower().strip()
    t = re.sub(r"[^a-z0-9]+", " ", t).strip()
    # Drop common corp suffixes that vary
    t = re.sub(r"\b(l ?p|l ?l ?c|inc|corp|corporation|company|co|ltd)\b", "", t).strip()
    t = re.sub(r"\s+", " ", t)
    return t


def _row_label(ws: Worksheet, r: int) -> str:
    return str(ws.cell(r, 2).value or "").strip().lower()


def _is_total_row(ws: Worksheet, r: int) -> bool:
    """Row has SUM formula in col E and no B text."""
    b = ws.cell(r, 2).value
    e = ws.cell(r, 5).value
    if b:
        return False
    if isinstance(e, str) and e.startswith("=SUM"):
        return True
    return False


def _period_cols(ws: Worksheet) -> dict[str, int]:
    """Return {YYYY-MM: col} from whichever row (3..7) contains date headers."""
    best_row, best_count = None, 0
    for r in range(3, 8):
        count = sum(1 for c in range(1, ws.max_column + 1)
                    if isinstance(ws.cell(r, c).value, datetime))
        if count > best_count:
            best_row, best_count = r, count
    if best_row is None:
        return {}
    out = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(best_row, c).value
        if isinstance(v, datetime):
            out[v.strftime("%Y-%m")] = c
    return out


def _facility_rows(ws: Worksheet) -> list[tuple[int, str, str]]:
    """Return [(row, operator, facility)] for all data rows in the sheet."""
    rows = []
    for r in range(1, ws.max_row + 1):
        b = ws.cell(r, 2).value
        c = ws.cell(r, 3).value
        lbl = _row_label(ws, r)
        if not b:
            continue
        if lbl in SKIP_LABELS:
            continue
        if lbl.startswith("district "):
            continue
        if _is_total_row(ws, r):
            continue
        # Must have an operator string (col B) to count as a facility row.
        rows.append((r, str(b).strip(), str(c).strip() if c else ""))
    return rows


def _key(op: str, fac: str) -> tuple[str, str]:
    return (_norm(op), _norm(fac))


def _match_rows(orig_rows, t1_rows):
    """Return {orig_row: t1_row} by exact (op,fac) key; falls back to
    (op,) only if facility is empty on either side."""
    t1_index: dict[tuple[str, str], int] = {}
    t1_op_only: dict[str, list[int]] = {}
    for (r, op, fac) in t1_rows:
        t1_index[_key(op, fac)] = r
        t1_op_only.setdefault(_norm(op), []).append(r)

    mapping: dict[int, int] = {}
    for (r, op, fac) in orig_rows:
        k = _key(op, fac)
        if k in t1_index:
            mapping[r] = t1_index[k]
            continue
        # Fall back to operator-only match if unique
        cands = t1_op_only.get(_norm(op), [])
        if len(cands) == 1:
            mapping[r] = cands[0]
    return mapping


def _bopd_formula(orig_cell_pattern: str, oil_col_letter: str, bopd_col_letter: str, row: int) -> str:
    """Return a Bopd formula that matches the original sheet's style."""
    # Detect from an existing populated Bopd cell if possible; else default.
    if orig_cell_pattern and "+" in orig_cell_pattern:
        return f"=+{oil_col_letter}{row}/${bopd_col_letter}$1"
    return f"={oil_col_letter}{row}/{bopd_col_letter}$1"


def _col_letter(n: int) -> str:
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def merge_pair(orig: Worksheet, t1: Worksheet) -> dict:
    orig_periods = _period_cols(orig)
    t1_periods = _period_cols(t1)
    common_periods = sorted(set(orig_periods) & set(t1_periods))

    orig_rows = _facility_rows(orig)
    t1_rows = _facility_rows(t1)
    matched = _match_rows(orig_rows, t1_rows)

    # Detect Bopd style once from first populated original Bopd cell
    sample_bopd = None
    for r, _, _ in orig_rows:
        for p, c in orig_periods.items():
            v = orig.cell(r, c + 1).value
            if isinstance(v, str) and v.startswith("="):
                sample_bopd = v
                break
        if sample_bopd:
            break

    updates = 0
    skipped_present = 0
    unmatched_rows = len(orig_rows) - len(matched)
    period_writes: dict[str, int] = {}

    for orig_r, t1_r in matched.items():
        for period in common_periods:
            oc = orig_periods[period]
            tc = t1_periods[period]
            existing = orig.cell(orig_r, oc).value
            if existing is not None and existing != "":
                skipped_present += 1
                continue
            new_val = t1.cell(t1_r, tc).value
            # Only take numeric Oil values (not formulas, not None)
            if not isinstance(new_val, (int, float)):
                continue
            orig.cell(orig_r, oc, new_val)
            # Add Bopd formula in col oc+1 if not already there
            bc = oc + 1
            if orig.cell(orig_r, bc).value in (None, ""):
                oil_letter = _col_letter(oc)
                bopd_letter = _col_letter(bc)
                orig.cell(orig_r, bc, _bopd_formula(sample_bopd or "", oil_letter, bopd_letter, orig_r))
            updates += 1
            period_writes[period] = period_writes.get(period, 0) + 1

    return {
        "updates": updates,
        "skipped_populated": skipped_present,
        "matched_rows": len(matched),
        "orig_rows": len(orig_rows),
        "t1_rows": len(t1_rows),
        "unmatched_rows": unmatched_rows,
        "common_periods": len(common_periods),
        "by_period": period_writes,
    }


def main():
    print(f"Loading {SRC.name}")
    wb = load_workbook(SRC)

    summary = []
    for orig_name, t1_name in MAPPING.items():
        if orig_name not in wb.sheetnames:
            print(f"  skip: original '{orig_name}' missing")
            continue
        if t1_name not in wb.sheetnames:
            print(f"  skip: t1 '{t1_name}' missing")
            continue
        orig = wb[orig_name]
        t1 = wb[t1_name]
        res = merge_pair(orig, t1)
        summary.append((orig_name, t1_name, res))
        print(f"\n[{orig_name}] <- [{t1_name}]")
        print(f"  matched {res['matched_rows']}/{res['orig_rows']} rows "
              f"(t1 has {res['t1_rows']}); unmatched_orig={res['unmatched_rows']}")
        print(f"  common periods: {res['common_periods']}")
        print(f"  updates={res['updates']}  skipped(already populated)={res['skipped_populated']}")
        if res["by_period"]:
            top = sorted(res["by_period"].items())
            print(f"  by period: {top}")

    wb.save(OUT)
    print(f"\nSaved: {OUT.name}")
    print("\n=== Totals ===")
    total = sum(s[2]["updates"] for s in summary)
    print(f"  total cells updated: {total}")


if __name__ == "__main__":
    main()
