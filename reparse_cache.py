"""
Re-parse every cached PDF under pdfs/ using the latest parse_t1.py, and
overwrite parsed/<reg>/<YYYY-MM>.json. Does not hit the network.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

from parse_t1 import parse_t1

HERE = Path(__file__).resolve().parent
PDF_DIR = HERE / "pdfs"
PARSED_DIR = HERE / "parsed"


def main(filter_regs: list[str] | None = None) -> None:
    regs = sorted(d.name for d in PDF_DIR.iterdir() if d.is_dir())
    if filter_regs:
        regs = [r for r in regs if r in filter_regs]

    totals = {"ok": 0, "scanned": 0, "error": 0}
    for reg in regs:
        reg_dir = PDF_DIR / reg
        out_dir = PARSED_DIR / reg
        out_dir.mkdir(parents=True, exist_ok=True)
        pdfs = sorted(reg_dir.glob("*.pdf"))
        print(f"\n[{reg}] {len(pdfs)} pdfs")
        for pdf in pdfs:
            period = pdf.stem  # YYYY-MM
            rpt = parse_t1(pdf)
            # Preserve search_meta from existing json if present
            existing = out_dir / f"{period}.json"
            prev = {}
            if existing.exists():
                try:
                    prev = json.loads(existing.read_text())
                except Exception:
                    prev = {}
            rpt["source_registration"] = reg
            rpt["search_meta"] = prev.get("search_meta", {})
            # Fall back to filename for year/month if parser didn't get them
            if not rpt.get("year"):
                try:
                    rpt["year"] = int(period[:4])
                except Exception:
                    pass
            if not rpt.get("month"):
                try:
                    rpt["month"] = int(period[5:])
                except Exception:
                    pass
            existing.write_text(json.dumps(rpt, indent=2, default=str))
            status = rpt["status"]
            totals[status] = totals.get(status, 0) + 1
            ds = len(rpt.get("districts", []))
            print(f"  {period} {status} districts={ds}")

    print("\n=== totals ===")
    for k, v in totals.items():
        print(f"  {k}: {v}")


if __name__ == "__main__":
    main(sys.argv[1:] or None)
