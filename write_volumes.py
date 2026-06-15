"""
Read parsed T-1 JSON from parsed/<reg>/<YYYY-MM>.json and build volume sheets
(district-by-district Receipts / Deliveries / Build-Draw / Balance) in the
existing rrc_data_<date>.xlsx workbook.

Layout per registration sheet (`Vol_<reg>`), mirroring the user's screenshot:
  - Header band: registration, pipeline name, operator, P-5, date window
  - For each district:
      District NN                [blank] [blank] | 2024-01 | 2024-02 | ...
      Receipts From Others       (section header)
      <operator>  <facility>  <id>         <barrels per month>
      ...
      Total Receipts                            <sum per month>
      Deliveries                                 (section header)
      <operator>  <facility>  <id>         <barrels per month>
      ...
      Total Deliveries                          <sum per month>
  - Overall summary rows at bottom:
      Total All Receipts (from form)            <val per month>
      Total Deliveries (from form)              <val per month>
      Build/(Draw)                              <receipts - deliveries>
      Ending Pipeline Balance                   <balance_end per month>
"""
from __future__ import annotations

import calendar
import json
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
PARSED_DIR = HERE / "parsed"
REGS_FILE = HERE / "registrations.json"

WORKBOOK = HERE / f"rrc_data_{date.today().isoformat()}.xlsx"

# ---- styles ---------------------------------------------------------------

NAVY_FILL = PatternFill("solid", fgColor="002E69")
GREY_FILL = PatternFill("solid", fgColor="D9D9D9")
LIGHT_GREY_FILL = PatternFill("solid", fgColor="F2F2F2")
SUBTOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
YELLOW_FILL = PatternFill("solid", fgColor="FFFF00")
WHITE_BOLD = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
CENTER = Alignment(horizontal="center", vertical="center")
TOP_BORDER = Border(top=Side(style="thin", color="000000"))
NUM_FMT = "#,##0;(#,##0);-"
BOPD_FMT = "#,##0.00;(#,##0.00);-"
THIN_BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)

_MONTH_ABBR = ["", "Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def period_label(y: int, m: int) -> str:
    return f"{_MONTH_ABBR[m]}-{y % 100:02d}"


# ---- aggregation ----------------------------------------------------------


def load_reports(reg: str) -> list[dict]:
    d = PARSED_DIR / reg
    if not d.exists():
        return []
    out = []
    for p in sorted(d.glob("*.json")):
        try:
            rpt = json.loads(p.read_text())
        except Exception as e:
            print(f"  skip {p.name}: {e}")
            continue
        # Fill year/month from filename for older cached scanned reports
        # that were parsed before the year/month fallback was added.
        if not rpt.get("year") or not rpt.get("month"):
            stem = p.stem  # "YYYY-MM"
            if len(stem) == 7 and stem[4] == "-":
                try:
                    rpt["year"] = rpt.get("year") or int(stem[:4])
                    rpt["month"] = rpt.get("month") or int(stem[5:])
                except ValueError:
                    pass
        out.append(rpt)
    return out


def aggregate(reports: list[dict]) -> tuple[list[tuple[int, int]], dict]:
    """
    Returns (periods_sorted, per_district_data).
    per_district_data[district] = {
        'receipts': {(op, fac, id): {(y,m): bbls}},
        'deliveries': {(op, fac, id): {(y,m): bbls}},
    }
    Also returns form-summary per period for the bottom summary rows, keyed under
    per_district_data['_summary'] = {
        'total_all_receipts': {(y,m): int},
        'total_deliveries':   {(y,m): int},
        'balance_end':        {(y,m): int},
        'operator':           {(y,m): str},
        'p5_no':              {(y,m): str},
    }
    """
    periods: set[tuple[int, int]] = set()
    districts: dict[str, dict] = {}
    summary = {"total_all_receipts": {}, "total_deliveries": {},
               "balance_end": {}, "operator": {}, "p5_no": {}}

    for r in reports:
        y = r.get("year")
        m = r.get("month")
        if not (y and m):
            continue
        pkey = (int(y), int(m))
        periods.add(pkey)

        if r.get("status") != "ok":
            # Still record the period so it appears; rows just stay empty.
            continue

        summary["total_all_receipts"][pkey] = r.get("total_all_receipts")
        summary["total_deliveries"][pkey] = r.get("total_deliveries")
        summary["balance_end"][pkey] = r.get("balance_end")
        summary["operator"][pkey] = r.get("operator")
        summary["p5_no"][pkey] = r.get("p5_no")

        for d in r.get("districts", []):
            dkey = d.get("district") or "—"
            dd = districts.setdefault(dkey, {
                "receipts": defaultdict(dict),
                "deliveries": defaultdict(dict),
            })
            for rec in d.get("receipts", []):
                key = (rec.get("operator_name") or "",
                       rec.get("facility_name") or "",
                       rec.get("rrc_identifier") or "")
                dd["receipts"][key][pkey] = rec.get("barrels") or 0
            for rec in d.get("deliveries", []):
                key = (rec.get("operator_name") or "",
                       rec.get("facility_name") or "",
                       rec.get("rrc_identifier") or "")
                dd["deliveries"][key][pkey] = rec.get("barrels") or 0

    periods_sorted = sorted(periods)
    districts["_summary"] = summary
    return periods_sorted, districts


# ---- sheet building -------------------------------------------------------


def _num_col_letter(n: int) -> str:
    return get_column_letter(n)


def _oil_col(i: int) -> int:
    """Column index (1-based) of the Oil sub-column for month #i (0-based)."""
    return 5 + 3 * i  # E, H, K, N, Q, T, ...


def _bopd_col(i: int) -> int:
    return _oil_col(i) + 1  # F, I, L, O, R, U, ...


def _emit_section(ws, row: int, kind: str, rows_map: dict,
                  periods: list, district_label: str | None,
                  include_dates: bool, include_subheaders: bool):
    """Emit a Receipts or Deliveries section.

    kind: 'receipts' or 'deliveries'
    rows_map: {(op, fac, id): {(y,m): bbls}}
    district_label: 'District N' header; pass None to skip the district row
    include_dates: emit month-date headers merged across Oil+Bopd cols in the
                   district row (usually only for the first district)
    include_subheaders: emit 'Oil'/'Bopd' labels in the section header row
                       (usually only for the first section on the sheet)
    Returns (next_row, total_row).
    """
    if district_label is not None:
        ws.cell(row, 1).fill = YELLOW_FILL
        c = ws.cell(row, 2, district_label)
        c.font = BOLD
        c.fill = YELLOW_FILL
        ws.cell(row, 3).fill = YELLOW_FILL
        if include_dates:
            for i, (y, m) in enumerate(periods):
                oil_c = _oil_col(i)
                c = ws.cell(row, oil_c, datetime(y, m, 1))
                c.font = BOLD
                c.alignment = CENTER
                c.number_format = "m/d/yyyy"
                ws.merge_cells(start_row=row, start_column=oil_c,
                               end_row=row, end_column=oil_c + 1)
        row += 1

    title = "Receipts From Others" if kind == "receipts" else "Deliveries"
    c = ws.cell(row, 2, title)
    c.font = BOLD
    c = ws.cell(row, 3, "Facility")
    c.font = BOLD
    if include_subheaders:
        for i in range(len(periods)):
            oil_c = _oil_col(i)
            c = ws.cell(row, oil_c, "Oil")
            c.font = BOLD
            c.alignment = CENTER
            c = ws.cell(row, oil_c + 1, "Bopd")
            c.font = BOLD
            c.alignment = CENTER
    row += 1

    # Data rows
    keys = sorted(rows_map.keys(),
                  key=lambda k: (k[0].lower(), k[1].lower(), k[2]))
    data_start = row
    for key in keys:
        op, fac, _ident = key
        ws.cell(row, 2, op)
        ws.cell(row, 3, fac)
        for i, p in enumerate(periods):
            v = rows_map[key].get(p)
            if v is None:
                continue
            oil_c = _oil_col(i)
            oil_letter = get_column_letter(oil_c)
            bopd_letter = get_column_letter(oil_c + 1)
            c = ws.cell(row, oil_c, v)
            c.number_format = NUM_FMT
            c = ws.cell(row, oil_c + 1,
                        f"={oil_letter}{row}/{bopd_letter}$1")
            c.number_format = BOPD_FMT
        row += 1
    data_end = row - 1

    # Total row (no label in col B/C — matches original). Sum formulas.
    total_row = row
    for i in range(len(periods)):
        oil_c = _oil_col(i)
        oil_letter = get_column_letter(oil_c)
        bopd_letter = get_column_letter(oil_c + 1)
        if data_end >= data_start:
            rng_oil = f"{oil_letter}{data_start}:{oil_letter}{data_end}"
            rng_bopd = f"{bopd_letter}{data_start}:{bopd_letter}{data_end}"
            c = ws.cell(row, oil_c, f"=SUM({rng_oil})")
            c.number_format = NUM_FMT
            c.font = BOLD
            c.border = TOP_BORDER
            c = ws.cell(row, oil_c + 1, f"=SUM({rng_bopd})")
            c.number_format = BOPD_FMT
            c.font = BOLD
            c.border = TOP_BORDER
        else:
            c = ws.cell(row, oil_c, 0)
            c.number_format = NUM_FMT
            c.font = BOLD
            c.border = TOP_BORDER
            c = ws.cell(row, oil_c + 1, 0)
            c.number_format = BOPD_FMT
            c.font = BOLD
            c.border = TOP_BORDER
    row += 1
    return row, total_row, data_start, data_end


def build_sheet(wb: openpyxl.Workbook, reg: str, pipeline_name: str,
                source_sheet: str, reports: list[dict],
                sheet_name: str | None = None) -> None:
    periods, data = aggregate(reports)
    summary = data.pop("_summary")

    title = (sheet_name or f"Vol_{reg}")[:31]
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title)

    if not periods:
        ws.cell(1, 2, "Pipeline Name").font = BOLD
        ws.cell(1, 3, "Registration Number").font = BOLD
        ws.cell(2, 2, pipeline_name)
        ws.cell(2, 3, reg)
        ws.cell(4, 2, "No filings in window").font = BOLD
        return

    n_months = len(periods)

    # ---- Row 1: labels + days-in-month per month in Bopd column --------
    ws.cell(1, 2, "Pipeline Name").font = BOLD
    ws.cell(1, 3, "Registration Number").font = BOLD
    for i, (y, m) in enumerate(periods):
        days = calendar.monthrange(y, m)[1]
        c = ws.cell(1, _bopd_col(i), days)
        c.alignment = CENTER

    # ---- Row 2: values ------------------------------------------------
    ws.cell(2, 2, pipeline_name)
    ws.cell(2, 3, reg)

    # ---- Districts ----------------------------------------------------
    district_order = sorted(data.keys(), key=lambda s: (len(s), s))
    district_order = [d for d in district_order
                      if data[d]["receipts"] or data[d]["deliveries"]]

    if not district_order:
        # All filings were scanned (image-only) or parser couldn't extract
        # district-level rows. Note it and still lay down month-date headers
        # + Build/Draw / Ending Balance rows so the sheet matches the
        # original format.
        c = ws.cell(4, 2, "No district-level data available (scanned filings)")
        c.font = BOLD
        for i, (y, m) in enumerate(periods):
            c = ws.cell(5, _oil_col(i), datetime(y, m, 1))
            c.font = BOLD
            c.alignment = CENTER
            c.number_format = "m/d/yyyy"
            ws.merge_cells(start_row=5, start_column=_oil_col(i),
                           end_row=5, end_column=_oil_col(i) + 1)
        row = 8  # leave space for Build/Draw + Balance rows below

    row = 5
    first_district = True
    receipt_totals: list[int] = []
    delivery_totals: list[int] = []

    for dkey in district_order:
        dd = data[dkey]
        display = dkey.lstrip("0") or dkey
        district_label = f"District {display}"

        row, tr_row, _, _ = _emit_section(
            ws, row, "receipts", dd["receipts"], periods,
            district_label=district_label,
            include_dates=first_district,
            include_subheaders=first_district)
        receipt_totals.append(tr_row)

        if dd["deliveries"]:
            row += 1
            row, td_row, _, _ = _emit_section(
                ws, row, "deliveries", dd["deliveries"], periods,
                district_label=None,
                include_dates=False,
                include_subheaders=False)
            delivery_totals.append(td_row)
        row += 2
        first_district = False

    # ---- Build/(Draw) row --------------------------------------------
    # Total Oil Receipts - Total Oil Deliveries per month, placed in Bopd column
    # (matches original convention).
    c = ws.cell(row, 2, "Build/(Draw)")
    c.font = BOLD
    for i in range(n_months):
        oil_c = _oil_col(i)
        oil_letter = get_column_letter(oil_c)
        parts_r = [f"{oil_letter}{r}" for r in receipt_totals]
        parts_d = [f"{oil_letter}{r}" for r in delivery_totals]
        if parts_r and parts_d:
            formula = f"=({'+'.join(parts_r)})-({'+'.join(parts_d)})"
            c = ws.cell(row, oil_c + 1, formula)
            c.number_format = NUM_FMT
            c.font = BOLD
    row += 2

    # ---- Ending Pipeline Balance row ---------------------------------
    c = ws.cell(row, 2, "Ending Pipeline Balance")
    c.font = BOLD
    for i, p in enumerate(periods):
        v = summary["balance_end"].get(p)
        if v is None:
            continue
        c = ws.cell(row, _bopd_col(i), v)
        c.number_format = NUM_FMT
        c.font = BOLD

    # ---- Column widths -----------------------------------------------
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 38
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 2
    for i in range(n_months):
        ws.column_dimensions[get_column_letter(_oil_col(i))].width = 11
        ws.column_dimensions[get_column_letter(_bopd_col(i))].width = 10
        ws.column_dimensions[get_column_letter(_oil_col(i) + 2)].width = 1.5

    ws.freeze_panes = "E7"


# ---- main -----------------------------------------------------------------


_BAD_SHEET_CHARS = re.compile(r"[:\\/?*\[\]]")


def _safe_name(name: str) -> str:
    return _BAD_SHEET_CHARS.sub("-", name).strip()[:31]


def _pick_pipeline_for_reg(reg: str, sheet_to_info: dict) -> tuple[str, str]:
    """Return (source_sheet_name, pipeline_name).

    Prefers the source sheet in which `reg` is the most uniquely associated
    (fewest co-registrations). Falls back to first match.
    """
    candidates = [(sn, info) for sn, info in sheet_to_info.items()
                  if reg in info.get("registrations", [])]
    if not candidates:
        return "", ""
    candidates.sort(key=lambda x: len(x[1].get("registrations", [])))
    sn, info = candidates[0]
    return sn, info.get("pipeline_name") or sn


def _allocate_sheet_name(pipeline_name: str, reg: str,
                         existing: set[str], used: set[str]) -> str:
    """Generate a sheet name using the pipeline name. Adds ' T-1' suffix when
    the pipeline name collides with an existing workbook sheet; appends the
    registration when multiple new sheets share the same pipeline name."""
    base = _safe_name(pipeline_name or reg)
    candidate = base
    # Avoid collision with existing sheets in the workbook (the user's original
    # pipeline tabs) by adding a "T-1" suffix.
    if candidate in existing:
        candidate = _safe_name(f"{base} T-1")
    # Avoid collision with other new sheets (multi-reg pipelines)
    if candidate in used:
        candidate = _safe_name(f"{candidate} {reg}")
    # Last-resort fallback
    i = 2
    while candidate in used or candidate in existing:
        candidate = _safe_name(f"{base} {reg} #{i}")
        i += 1
    return candidate


def main(target: Path | None = None) -> None:
    target = target or WORKBOOK
    if not target.exists():
        raise SystemExit(f"{target.name} not found.")
    regs_payload = json.loads(REGS_FILE.read_text())
    sheet_to_info = regs_payload["sheets"]

    wb = openpyxl.load_workbook(target)
    print(f"Loaded {target.name} ({len(wb.sheetnames)} sheets)")

    # Remove any legacy Vol_* sheets from previous runs so we don't end up
    # with both old- and new-format tabs.
    for sn in list(wb.sheetnames):
        if sn.startswith("Vol_"):
            del wb[sn]

    # Existing sheets from the original workbook (after Vol_ purge) are
    # protected — we won't overwrite them.
    existing = set(wb.sheetnames)
    used: set[str] = set()

    regs = sorted(regs_payload["unique_registrations"])
    built = 0
    for reg in regs:
        reports = load_reports(reg)
        if not reports:
            print(f"  {reg}: no parsed data, skip")
            continue
        src_sheet, pipeline = _pick_pipeline_for_reg(reg, sheet_to_info)
        if not pipeline:
            pipeline = reg
        name = _allocate_sheet_name(pipeline, reg, existing, used)
        used.add(name)
        build_sheet(wb, reg, pipeline, src_sheet, reports, sheet_name=name)
        built += 1
        print(f"  {name}: {len(reports)} filings (reg={reg}, pipeline={pipeline})")

    wb.save(target)
    print(f"\nSaved {target.name} — {built} volume sheets added.")


if __name__ == "__main__":
    tgt = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else None
    main(tgt)
