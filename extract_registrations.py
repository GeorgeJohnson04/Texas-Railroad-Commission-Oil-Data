"""
Reads the source T-1 workbook and emits registrations.json — a mapping of
pipeline sheet name to the registration numbers found on that sheet.

Run once whenever the source workbook changes.
"""
from __future__ import annotations

import json
import re
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
SOURCE = HERE / "Latest Rail Road Commision T-1 Filing.xlsx -6.18.2025.xlsx"
OUTPUT = HERE / "registrations.json"

REG_RE = re.compile(r"^\s*\d{1,2}[A-Z]?-\d{4}\s*$", re.IGNORECASE)


def extract_pipeline_name(ws) -> str | None:
    for row in ws.iter_rows(min_row=1, max_row=5, max_col=15, values_only=True):
        for cell in row:
            if not isinstance(cell, str):
                continue
            s = cell.strip()
            if not s or REG_RE.match(s):
                continue
            if s.lower() in {"pipeline name", "registration number", "district 1", "district 8"}:
                continue
            if len(s) < 40:
                return s
    return None


def extract_regs(ws) -> list[str]:
    seen: list[str] = []
    for row in ws.iter_rows(max_row=100, max_col=30, values_only=True):
        for cell in row:
            if cell is None:
                continue
            s = str(cell).strip()
            if REG_RE.match(s) and s not in seen:
                seen.append(s.upper())
    return seen


def main() -> None:
    if not SOURCE.exists():
        raise SystemExit(f"Source workbook not found: {SOURCE}")

    wb = openpyxl.load_workbook(SOURCE, read_only=True, data_only=True)
    result: dict[str, dict] = {}

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        regs = extract_regs(ws)
        if not regs:
            continue
        result[sheet] = {
            "pipeline_name": extract_pipeline_name(ws),
            "registrations": regs,
        }

    unique = sorted({r for v in result.values() for r in v["registrations"]})
    payload = {"sheets": result, "unique_registrations": unique}
    OUTPUT.write_text(json.dumps(payload, indent=2))

    print(f"Wrote {OUTPUT.name}: {len(result)} sheets, {len(unique)} unique registrations")
    for sheet, info in result.items():
        print(f"  [{sheet}] {info['pipeline_name']} -> {len(info['registrations'])} reg(s)")


if __name__ == "__main__":
    main()
