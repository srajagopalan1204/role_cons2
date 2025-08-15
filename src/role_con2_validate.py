#!/usr/bin/env python3
"""
Validation helper for the comparison pipeline outputs.
Checks presence of tabs, role suffixes (no timestamps), and Log -> Role Sources.
"""

import re
import argparse
from pathlib import Path
from typing import List
from openpyxl import load_workbook

TS_RE = re.compile(r"_(\d{8})_(\d{2})_(\d{2})$")

def fg_code(name: str) -> str:
    up = name.lower()
    if up.startswith("sale"): return "SLS"
    if up.startswith("op"):   return "OPS"
    if up.startswith("pco"):  return "PCO"
    if up.startswith("pma"):  return "PMA"
    return name[:3].upper()

def find_latest_output(reps_dir: Path, code: str) -> Path | None:
    cands = sorted(reps_dir.glob(f"{code}_Comp_*.xlsx"))
    return cands[-1] if cands else None

def role_cols_no_ts(ws) -> list[str]:
    bad = []
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=c).value
        if isinstance(val, str) and TS_RE.search(val):
            bad.append(val)
    return bad

def check_log(ws_log, input_dir: Path) -> list[str]:
    errors = []
    # locate "Role Sources" header row
    start = None
    for r in range(1, ws_log.max_row + 1):
        v = ws_log.cell(row=r, column=1).value
        if isinstance(v, str) and v.strip().lower() == "role sources":
            start = r + 1
            break
    if not start:
        return ["Log tab missing 'Role Sources' section"]
    # headers: File | Has Security | Has Functions | Has Auth_Pts
    files_listed = set()
    for r in range(start + 1, ws_log.max_row + 1):
        fname = ws_log.cell(row=r, column=1).value
        if not fname: 
            continue
        files_listed.add(str(fname))
    actual = {p.name for p in sorted(input_dir.glob("*.xlsx"))}
    missing = actual - files_listed
    if missing:
        errors.append(f"Missing in Log->Role Sources: {sorted(missing)}")
    return errors

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", type=str, required=True)
    ap.add_argument("--fg", action="append", help="FG names to validate")
    args = ap.parse_args()

    root = Path(args.root)
    inputs = root / "Inputs"
    fg_dirs = [p for p in inputs.iterdir() if p.is_dir() and p.name.lower() != "master_files"]
    if args.fg:
        want = {x.lower() for x in args.fg}
        fg_dirs = [d for d in fg_dirs if d.name.lower() in want]

    any_err = 0
    for fg in fg_dirs:
        code = fg_code(fg.name)
        reps = fg / "reps"
        outf = find_latest_output(reps, code)
        if not outf:
            print(f"[{fg.name}] No output found in {reps}")
            any_err = 1
            continue
        print(f"[{fg.name}] Validating {outf.name}")
        wb = load_workbook(outf)
        for tab in ("Cons_Sec", "Cons_Func", "Cons_Auth_Pts", "Log"):
            if tab not in wb.sheetnames:
                print(f"  - Missing tab: {tab}")
                any_err = 1
        # timestamp suffix scan on headers
        for tab in ("Cons_Sec", "Cons_Func", "Cons_Auth_Pts"):
            ws = wb[tab]
            bad = role_cols_no_ts(ws)
            if bad:
                print(f"  - Columns still contain timestamp suffixes: {bad}")
                any_err = 1
        # log check
        errs = check_log(wb["Log"], fg / "Input")
        for e in errs:
            print(f"  - {e}")
            any_err = 1

    if any_err:
        print("VALIDATION: FAIL")
        exit(1)
    print("VALIDATION: PASS")

if __name__ == "__main__":
    main()
