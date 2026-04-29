#!/usr/bin/env python3
"""
Normalize selected cells in gold_standard workbooks while preserving the
3-row preamble (lineage / column names / variable dictionary) on tender_level
and bid_level sheets.

Edits (data rows only, procurement_id is an integer):
  - tender_level.award_method_type: strip whitespace
  - bid_level.Bidder_Origin: non-LV spellings -> NON_LV; trim ';' spacing;
    placeholder legend text -> None
"""
from __future__ import annotations

import argparse
import math
import re
import shutil
from pathlib import Path

from openpyxl import load_workbook

_PLACEHOLDER_ORIGINS = frozenset(
    {
        "country of origin for the main bidder",
        "integer from eis",
    }
)


def _is_data_pid(val) -> bool:
    if val is None:
        return False
    if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
        return False
    if isinstance(val, int):
        return True
    if isinstance(val, float) and val.is_integer():
        return True
    if isinstance(val, str) and val.strip().isdigit():
        return True
    return False


def normalize_bidder_origin_cell(val):
    if val is None:
        return None
    if isinstance(val, float) and math.isnan(val):
        return None
    t = str(val).strip()
    if not t:
        return None
    low = t.lower()
    if low in _PLACEHOLDER_ORIGINS:
        return None
    parts = [p.strip() for p in re.split(r"\s*;\s*", t) if p.strip()]
    out: list[str] = []
    for p in parts:
        pl = p.lower().replace(" ", "")
        if pl in ("non-lv", "non_lv"):
            out.append("NON_LV")
        elif pl == "lv":
            out.append("LV")
        elif len(p) == 2 and p.isalpha():
            out.append(p.upper())
        else:
            out.append(p.strip())
    return ";".join(out)


def process_tender_sheet(ws, header_row: int) -> int:
    headers = [c.value for c in ws[header_row]]
    col_map = {h: i + 1 for i, h in enumerate(headers) if h}
    pid_col = col_map.get("procurement_id")
    am_col = col_map.get("award_method_type")
    if not pid_col or not am_col:
        return 0
    changed = 0
    for r in range(header_row + 1, ws.max_row + 1):
        if not _is_data_pid(ws.cell(row=r, column=pid_col).value):
            continue
        old = ws.cell(row=r, column=am_col).value
        if isinstance(old, str):
            new = old.strip()
            if new != old:
                ws.cell(row=r, column=am_col).value = new
                changed += 1
    return changed


def process_bid_sheet(ws, header_row: int) -> int:
    headers = [c.value for c in ws[header_row]]
    col_map = {h: i + 1 for i, h in enumerate(headers) if h}
    pid_col = col_map.get("procurement_id")
    bo_col = col_map.get("Bidder_Origin")
    if not pid_col or not bo_col:
        return 0
    changed = 0
    for r in range(header_row + 1, ws.max_row + 1):
        if not _is_data_pid(ws.cell(row=r, column=pid_col).value):
            continue
        old = ws.cell(row=r, column=bo_col).value
        new = normalize_bidder_origin_cell(old)
        if new != old:
            ws.cell(row=r, column=bo_col).value = new
            changed += 1
    return changed


def main() -> None:
    ap = argparse.ArgumentParser(description="Normalize gold workbook cells (in-place, with backup).")
    ap.add_argument(
        "workbook",
        nargs="?",
        default=str(Path(__file__).resolve().parents[3] / "gold_standard_v9.xlsx"),
        help="Path to gold_standard_*.xlsx",
    )
    args = ap.parse_args()
    path = Path(args.workbook).resolve()
    if not path.exists():
        raise SystemExit(f"Not found: {path}")
    backup = path.with_name(path.stem + "_pre_cell_norm_backup.xlsx")
    shutil.copy2(path, backup)
    print(f"Backup: {backup}")

    wb = load_workbook(path)
    n = 0
    if "tender_level" in wb.sheetnames:
        n += process_tender_sheet(wb["tender_level"], header_row=2)
    if "bid_level" in wb.sheetnames:
        n += process_bid_sheet(wb["bid_level"], header_row=2)
    wb.save(path)
    wb.close()
    print(f"Updated {path.name} ({n} cell changes).")


if __name__ == "__main__":
    main()
