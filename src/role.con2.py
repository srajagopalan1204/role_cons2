#!/usr/bin/env python3
"""
User Roles Master vs Input Comparison Pipeline
Final (2025-08-12)

- Picks ONLY the latest master from Inputs/Master_files by *_Master_MMDDYYYY_HHMM.xlsx (fallback: mtime)
- Builds FG-specific comparison workbooks (Security / Functions / Auth_Pts)
- Groups columns into clusters with blank, colored separator columns filled to row max(2000, data rows)
- Highlights role-cell diffs vs master per cluster
- Logs all role input files for the FG with sheet presence flags
- Removes timestamps from role column names (e.g., Inc_Updt_M_STR_TST_CS)

Run examples:
  python role_con2.py --root /workspaces/role_cons2
  python role_con2.py --root /workspaces/role_cons2 --fg Sales --fg Ops
"""

import re
import argparse
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

try:
    import pytz
    NY = pytz.timezone("America/New_York")
except Exception:
    NY = None

# ---------- Colors ----------
FILL_LGREEN = PatternFill("solid", fgColor="CCFFCC")
FILL_PINK   = PatternFill("solid", fgColor="FFCCDD")
FILL_LBLUE  = PatternFill("solid", fgColor="CCE5FF")
FILL_ORANGE = PatternFill("solid", fgColor="FFD9B3")
FILL_GREY   = PatternFill("solid", fgColor="E0E0E0")
FILL_BLACK  = PatternFill("solid", fgColor="000000")
FILL_YELLOW = PatternFill("solid", fgColor="FFF2CC")

# ---------- Helpers ----------
def ny_ts() -> str:
    """NY-local DDMMYY_HH_MM stamp."""
    if NY:
        return datetime.now(NY).strftime("%d%m%y_%H_%M")
    return datetime.now().strftime("%d%m%y_%H_%M")

def read_sheet_xl(path: Path, targets: List[str]) -> pd.DataFrame:
    """Open an Excel file and return the first sheet whose name loosely matches any of `targets`."""
    try:
        xl = pd.ExcelFile(path)
    except Exception:
        return pd.DataFrame()
    def norm(s: str) -> str:
        return str(s).strip().lower().replace(" ", "").replace("-", "").replace("_", "")
    tnorm = [norm(t) for t in targets]
    pick = None
    for s in xl.sheet_names:
        if any(t in norm(s) for t in tnorm):
            pick = s
            break
    if pick is None:
        return pd.DataFrame()
    try:
        return xl.parse(pick)
    except Exception:
        return pd.DataFrame()

def normalize_cols(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df

def find_fg_col(df: pd.DataFrame, fg_label: str) -> Optional[str]:
    """Locate the FG column in master (handles variants like 'Sales', 'SLS ONLY')."""
    fg_label = fg_label.strip().upper()
    for c in df.columns:
        key = str(c).strip().upper().replace("SALES", "SLS").replace("OPERATIONS", "OPS")
        if key in {fg_label, f"{fg_label} ONLY", f"{fg_label}ONLY"}:
            return c
        if key == fg_label:
            return c
    return None

# ---------- Master builders ----------
def build_sec_master(df_m: pd.DataFrame, fg_label: str) -> pd.DataFrame:
    df = normalize_cols(df_m)
    df["Sec_Mstr"] = df["Table Name"].astype(str).str.strip() + "_" + df["Column Name"].astype(str).str.strip()
    out = df[["Sec_Mstr"]].copy()
    fg_col = find_fg_col(df, fg_label)
    out[fg_label] = df[fg_col] if fg_col else ""
    out["Inc_Updt_Mstr"] = df.get("Include In Updates", "")
    out["Updt_Val_Mstr"] = df.get("Update Value", "")
    out["Alw_Val_Mstr"]  = df.get("Allowed Values", "")
    out["Lbl_Mstr"]      = df.get("Label", "")
    return out

def build_func_master(df_m: pd.DataFrame, fg_label: str) -> pd.DataFrame:
    df = normalize_cols(df_m)
    df["Func_Mstr"] = df["Function Name"].astype(str).str.strip()
    out = df[["Func_Mstr"]].copy()
    fg_col = find_fg_col(df, fg_label)
    out[fg_label] = df[fg_col] if fg_col else ""
    out["Inc_Updt_Mstr"] = df.get("Include In Updates", "")
    out["Lvl_Mstr"]      = df.get("Level", "")
    out["SubLvl1_Mstr"]  = df.get("SubLevel1", "")
    out["SubLvl2_Mstr"]  = df.get("SubLevel2", "")
    return out

def build_auth_master(df_m: pd.DataFrame, fg_label: str) -> pd.DataFrame:
    df = normalize_cols(df_m)
    df["AuthP_Mstr"] = (
        df["Function"].astype(str).str.strip() + "|" +
        df["Key 1"].astype(str).str.strip() + "|" +
        df["Key 2"].astype(str).str.strip() + "|" +
        df["Mode"].astype(str).str.strip() + "|" +
        df["Transaction Type"].astype(str).str.strip()
    )
    out = df[["AuthP_Mstr"]].copy()
    fg_col = find_fg_col(df, fg_label)
    out[fg_label] = df[fg_col] if fg_col else ""
    out["Inc_Updt_Mstr"] = df.get("Include In Updates", "")
    out["TrnTyp_Mstr"]   = df.get("Transaction Type", "")
    out["Sec_Lvl_Mstr"]  = df.get("Security Level", "")
    out["Auth_Mstr"]     = df.get("Auth", "") if "Auth" in df.columns else ""
    return out

# ---------- Role suffix cleaner (remove trailing timestamp) ----------
TS_SUFFIX_RE = re.compile(r"_(\d{8})_(\d{2})_(\d{2})$")
def role_suffix_from_path(path: Path) -> str:
    stem = path.stem
    parts = stem.split("_", 1)
    suffix = parts[1] if len(parts) == 2 else stem
    suffix = TS_SUFFIX_RE.sub("", suffix)        # drop _MMDDYYYY_HH_MM
    suffix = re.sub(r"_+", "_", suffix).strip("_")
    return suffix

# ---------- Role builders ----------
def build_sec_role(df_r: pd.DataFrame, suffix: str) -> pd.DataFrame:
    df = normalize_cols(df_r)
    df["Sec_Mstr"] = df["Table Name"].astype(str).str.strip() + "_" + df["Column Name"].astype(str).str.strip()
    out = df[["Sec_Mstr"]].copy()
    out[f"Inc_Updt_{suffix}"] = df.get("Include In Updates", "")
    out[f"Updt_Val_{suffix}"] = df.get("Update Value", "")
    out[f"Alw_Val_{suffix}"]  = df.get("Allowed Values", "")
    out[f"Lbl_{suffix}"]      = df.get("Label", "")
    out[f"DtaTyp_{suffix}"]   = df.get("Data Type", "") if "Data Type" in df.columns else ""
    out[f"Fmt_{suffix}"]      = df.get("Format", "") if "Format" in df.columns else ""
    return out

def build_func_role(df_r: pd.DataFrame, suffix: str) -> pd.DataFrame:
    df = normalize_cols(df_r)
    df["Func_Mstr"] = df["Function Name"].astype(str).str.strip()
    out = df[["Func_Mstr"]].copy()
    out[f"Inc_Updt_{suffix}"] = df.get("Include In Updates", "")
    out[f"SecLvl_{suffix}"]   = df.get("Security Level", "")
    out[f"MinSecLvl_{suffix}"]= df.get("Minimum Security Level", "")
    out[f"ParMen_{suffix}"]   = df.get("Parent Menu", "")
    out[f"ButnPos_{suffix}"]  = df.get("Button Position", "")
    out[f"FuncSec_{suffix}"]  = df.get("Function Security", "")
    out[f"RecTyp_{suffix}"]   = df.get("Record Type", "")
    out[f"WndTtl_{suffix}"]   = df.get("Window Title", "")
    return out

def build_auth_role(df_r: pd.DataFrame, suffix: str) -> pd.DataFrame:
    df = normalize_cols(df_r)
    df["AuthP_Mstr"] = (
        df["Function"].astype(str).str.strip() + "|" +
        df["Key 1"].astype(str).str.strip() + "|" +
        df["Key 2"].astype(str).str.strip() + "|" +
        df["Mode"].astype(str).str.strip() + "|" +
        df["Transaction Type"].astype(str).str.strip()
    )
    out = df[["AuthP_Mstr"]].copy()
    out[f"Inc_Upt_{suffix}"] = df.get("Include In Updates", "")
    out[f"TranTyp_{suffix}"] = df.get("Transaction Type", "")
    out[f"SecLvl_{suffix}"]  = df.get("Security Level", "")
    out[f"Auth_{suffix}"]    = df.get("Auth", "") if "Auth" in df.columns else ""
    return out

def merge_on_key(base_df: pd.DataFrame, add_df: pd.DataFrame, key: str) -> pd.DataFrame:
    if add_df.empty:
        return base_df
    return base_df.merge(add_df, on=key, how="outer")

# ---------- Frames ----------
def build_fg_frames(master_path: Path, fg_label: str, role_paths: List[Path]):
    m_sec  = read_sheet_xl(master_path, ["Security"])
    m_func = read_sheet_xl(master_path, ["Functions", "Function"])
    m_auth = read_sheet_xl(master_path, ["Auth", "Auth_Pts", "AuthPts"])

    def empty(cols): return pd.DataFrame(columns=cols)

    sec_master  = build_sec_master(m_sec, fg_label)  if not m_sec.empty  else empty(["Sec_Mstr", fg_label, "Inc_Updt_Mstr", "Updt_Val_Mstr", "Alw_Val_Mstr", "Lbl_Mstr"])
    func_master = build_func_master(m_func, fg_label) if not m_func.empty else empty(["Func_Mstr", fg_label, "Inc_Updt_Mstr", "Lvl_Mstr", "SubLvl1_Mstr", "SubLvl2_Mstr"])
    auth_master = build_auth_master(m_auth, fg_label) if not m_auth.empty else empty(["AuthP_Mstr", fg_label, "Inc_Updt_Mstr", "TrnTyp_Mstr", "Sec_Lvl_Mstr", "Auth_Mstr"])

    sec_all, func_all, auth_all = sec_master.copy(), func_master.copy(), auth_master.copy()

    for rp in role_paths:
        suffix = role_suffix_from_path(rp)
        r_sec  = read_sheet_xl(rp, ["Security"])
        r_func = read_sheet_xl(rp, ["Functions", "Function"])
        r_auth = read_sheet_xl(rp, ["Auth", "Auth_Pts", "AuthPts"])
        if not r_sec.empty:
            sec_all  = merge_on_key(sec_all,  build_sec_role(r_sec,  suffix), "Sec_Mstr")
        if not r_func.empty:
            func_all = merge_on_key(func_all, build_func_role(r_func, suffix), "Func_Mstr")
        if not r_auth.empty:
            auth_all = merge_on_key(auth_all, build_auth_role(r_auth, suffix), "AuthP_Mstr")

    if "Sec_Mstr" in sec_all.columns:   sec_all  = sec_all.sort_values("Sec_Mstr")
    if "Func_Mstr" in func_all.columns: func_all = func_all.sort_values("Func_Mstr")
    if "AuthP_Mstr" in auth_all.columns: auth_all = auth_all.sort_values("AuthP_Mstr")
    return sec_all, func_all, auth_all

# ---------- Write helpers ----------
def autosize(ws):
    for col in range(1, ws.max_column + 1):
        max_len = max(
            len(str(ws.cell(row=r, column=col).value)) if ws.cell(row=r, column=col).value else 0
            for r in range(1, ws.max_row + 1)
        )
        ws.column_dimensions[get_column_letter(col)].width = min(max(10, max_len + 2), 60)

def role_suffixes_from_df(df: pd.DataFrame, prefix: str) -> List[str]:
    """Extract unique role suffixes from dataframe columns with a given prefix, excluding 'Mstr'."""
    suffixes = []
    for c in df.columns:
        c = str(c)
        if c.startswith(prefix):
            sfx = c[len(prefix):]
            if sfx and sfx != "Mstr" and sfx not in suffixes:
                suffixes.append(sfx)
    return sorted(suffixes)

def color_separators(ws, header, fills):
    blanks = [i+1 for i, v in enumerate(header) if v == ""]
    rows_to = max(2000, ws.max_row)  # fill AFTER writing data
    for i, col in enumerate(blanks):
        fill = fills[i] if i < len(fills) else FILL_GREY
        for r in range(1, rows_to + 1):
            ws.cell(row=r, column=col).fill = fill
            if fill == FILL_BLACK:
                ws.cell(row=r, column=col).font = Font(color="FFFFFF")

def write_cons_sec(wb: Workbook, fg_label: str, df: pd.DataFrame):
    ws = wb.create_sheet("Cons_Sec")
    role_suffixes = role_suffixes_from_df(df, "Inc_Updt_")
    header = ["Sec_Mstr", fg_label]
    header += ["Inc_Updt_Mstr"] + [f"Inc_Updt_{s}" for s in role_suffixes] + [""]
    header += ["Updt_Val_Mstr"] + [f"Updt_Val_{s}" for s in role_suffixes] + [""]
    header += ["Alw_Val_Mstr"]  + [f"Alw_Val_{s}" for s in role_suffixes] + [""]
    header += ["Lbl_Mstr"]      + [f"Lbl_{s}" for s in role_suffixes]         + [""]
    header += [f"DtaTyp_{s}" for s in role_suffixes] + [""]
    header += [f"Fmt_{s}" for s in role_suffixes]    + [""]
    ws.append(header)
    for _, row in df.iterrows():
        ws.append([row.get(col, "") for col in header])
    color_separators(ws, header, [FILL_LGREEN, FILL_PINK, FILL_LBLUE, FILL_ORANGE, FILL_GREY, FILL_BLACK])
    # Diff highlight
    def diff_cluster(master_col, role_prefix):
        col_idx_map = {header[i]: i+1 for i in range(len(header)) if header[i]}
        m_idx = col_idx_map.get(master_col)
        if not m_idx: return
        for s in role_suffixes:
            col = f"{role_prefix}_{s}"
            if col in col_idx_map:
                cidx = col_idx_map[col]
                for ridx in range(2, ws.max_row + 1):
                    mval = ws.cell(row=ridx, column=m_idx).value
                    rval = ws.cell(row=ridx, column=cidx).value
                    if (mval in (None, "")) and (rval in (None, "")): continue
                    if str(mval).strip() != str(rval).strip():
                        ws.cell(row=ridx, column=cidx).fill = FILL_YELLOW
    diff_cluster("Inc_Updt_Mstr", "Inc_Updt")
    diff_cluster("Updt_Val_Mstr", "Updt_Val")
    diff_cluster("Alw_Val_Mstr",  "Alw_Val")
    diff_cluster("Lbl_Mstr",      "Lbl")
    autosize(ws)

def write_cons_func(wb: Workbook, fg_label: str, df: pd.DataFrame):
    ws = wb.create_sheet("Cons_Func")
    role_suffixes = role_suffixes_from_df(df, "Inc_Updt_")
    header = ["Func_Mstr", fg_label]
    header += ["Inc_Updt_Mstr"] + [f"Inc_Updt_{s}" for s in role_suffixes] + [""]
    header += ["Lvl_Mstr"] + [f"SecLvl_{s}" for s in role_suffixes] + [f"MinSecLvl_{s}" for s in role_suffixes] + [""]
    header += [f"ParMen_{s}" for s in role_suffixes] + [""]
    header += [f"ButnPos_{s}" for s in role_suffixes] + [""]
    header += [f"FuncSec_{s}" for s in role_suffixes] + [""]
    header += [f"RecTyp_{s}" for s in role_suffixes] + [""]
    header += [f"WndTtl_{s}" for s in role_suffixes] + [""]
    ws.append(header)
    for _, row in df.iterrows():
        ws.append([row.get(col, "") for col in header])
    color_separators(ws, header, [FILL_LGREEN, FILL_YELLOW, FILL_PINK, FILL_LBLUE, FILL_GREY, FILL_GREY, FILL_GREY])
    # Diffs
    col_idx_map = {header[i]: i+1 for i in range(len(header)) if header[i]}
    def diff_vs(master_col, role_prefix):
        m_idx = col_idx_map.get(master_col)
        if not m_idx: return
        for s in role_suffixes:
            col = f"{role_prefix}_{s}"
            if col in col_idx_map:
                cidx = col_idx_map[col]
                for ridx in range(2, ws.max_row + 1):
                    mval = ws.cell(row=ridx, column=m_idx).value
                    rval = ws.cell(row=ridx, column=cidx).value
                    if (mval in (None, "")) and (rval in (None, "")): continue
                    if str(mval).strip() != str(rval).strip():
                        ws.cell(row=ridx, column=cidx).fill = FILL_YELLOW
    diff_vs("Inc_Updt_Mstr", "Inc_Updt")
    for s in role_suffixes:
        for role_col in (f"SecLvl_{s}", f"MinSecLvl_{s}"):
            if "Lvl_Mstr" in col_idx_map and role_col in col_idx_map:
                m_idx = col_idx_map["Lvl_Mstr"]; cidx = col_idx_map[role_col]
                for ridx in range(2, ws.max_row + 1):
                    mval = ws.cell(row=ridx, column=m_idx).value
                    rval = ws.cell(row=ridx, column=cidx).value
                    if (mval in (None, "")) and (rval in (None, "")): continue
                    if str(mval).strip() != str(rval).strip():
                        ws.cell(row=ridx, column=cidx).fill = FILL_YELLOW
    autosize(ws)

def write_cons_auth_pts(wb: Workbook, fg_label: str, df: pd.DataFrame):
    ws = wb.create_sheet("Cons_Auth_Pts")
    role_suffixes = role_suffixes_from_df(df, "Inc_Upt_")
    header = ["AuthP_Mstr", fg_label, "Inc_Updt_Mstr"] + [f"Inc_Upt_{s}" for s in role_suffixes] + [""]
    header += ["TrnTyp_Mstr"] + [f"TranTyp_{s}" for s in role_suffixes] + [""]
    header += ["Sec_Lvl_Mstr"] + [f"SecLvl_{s}" for s in role_suffixes] + [""]
    header += ["Auth_Mstr"] + [f"Auth_{s}" for s in role_suffixes] + [""]
    ws.append(header)
    for _, row in df.iterrows():
        ws.append([row.get(col, "") for col in header])
    color_separators(ws, header, [FILL_LGREEN, FILL_YELLOW, FILL_LBLUE, FILL_PINK])
    # Diffs
    col_idx_map = {header[i]: i+1 for i in range(len(header)) if header[i]}
    def diff_vs(master_col, role_prefix):
        m_idx = col_idx_map.get(master_col)
        if not m_idx: return
        for s in role_suffixes:
            col = f"{role_prefix}_{s}"
            if col in col_idx_map:
                cidx = col_idx_map[col]
                for ridx in range(2, ws.max_row + 1):
                    mval = ws.cell(row=ridx, column=m_idx).value
                    rval = ws.cell(row=ridx, column=cidx).value
                    if (mval in (None, "")) and (rval in (None, "")): continue
                    if str(mval).strip() != str(rval).strip():
                        ws.cell(row=ridx, column=cidx).fill = FILL_YELLOW
    diff_vs("Inc_Updt_Mstr", "Inc_Upt")
    diff_vs("TrnTyp_Mstr",   "TranTyp")
    diff_vs("Sec_Lvl_Mstr",  "SecLvl")
    diff_vs("Auth_Mstr",     "Auth")
    autosize(ws)

# ---------- Log & write ----------
def write_workbook(master_path: Path, fg_name: str, fg_label: str, frames, out_dir: Path, role_paths: List[Path]) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"{fg_label}_Comp_{ny_ts()}.xlsx"

    wb = Workbook()
    wb.remove(wb.active)

    sec_df, func_df, auth_df = frames
    write_cons_sec(wb, fg_label, sec_df)
    write_cons_func(wb, fg_label, func_df)
    write_cons_auth_pts(wb, fg_label, auth_df)

    # Log tab: list role sources
    from datetime import datetime as dt
    now_str = dt.now(NY).strftime("%Y-%m-%d %H:%M:%S") if NY else dt.now().strftime("%Y-%m-%d %H:%M:%S")
    log_ws = wb.create_sheet("Log")
    log_ws.append(["Generated (NY)", now_str])
    log_ws.append(["Master", master_path.name])
    log_ws.append(["FG", fg_name])
    log_ws.append([])
    log_ws.append(["Role Sources"])
    log_ws.append(["File", "Has Security", "Has Functions", "Has Auth_Pts"])
    for rp in role_paths:
        sec = "Y" if not read_sheet_xl(rp, ["Security"]).empty else ""
        fun = "Y" if not read_sheet_xl(rp, ["Functions", "Function"]).empty else ""
        aut = "Y" if not read_sheet_xl(rp, ["Auth", "Auth_Pts", "AuthPts"]).empty else ""
        log_ws.append([rp.name, sec, fun, aut])

    wb.save(out_path)
    return out_path

# ---------- Discovery ----------
def find_latest_master(master_dir: Path) -> Optional[Path]:
    """Pick latest *Master* by filename timestamp; fallback to newest mtime."""
    candidates = list(master_dir.glob("*.xlsx"))
    if not candidates:
        return None
    ts_re = re.compile(r"_Master_(\d{8})_(\d{4})\.xlsx$", re.IGNORECASE)
    def pick_dt(p: Path):
        m = ts_re.search(p.name)
        if m:
            try:
                return datetime.strptime(m.group(1)+m.group(2), "%m%d%Y%H%M")
            except Exception:
                return None
        return None
    dated = [(p, pick_dt(p)) for p in candidates]
    dated = [x for x in dated if x[1] is not None]
    if dated:
        dated.sort(key=lambda x: x[1], reverse=True)
        return dated[0][0]
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0]

def list_fg_dirs(inputs_dir: Path) -> List[Path]:
    return [p for p in inputs_dir.iterdir() if p.is_dir() and p.name.lower() != "master_files"]

# ---------- Orchestrator ----------
def run(root: Path, only_fgs: Optional[List[str]] = None) -> List[Path]:
    inputs_dir = root / "Inputs"
    master_dir = inputs_dir / "Master_files"
    master = find_latest_master(master_dir)
    if not master:
        raise FileNotFoundError(f"No master workbook in {master_dir}")
    fg_dirs = list_fg_dirs(inputs_dir)
    if only_fgs:
        want = {x.lower() for x in only_fgs}
        fg_dirs = [d for d in fg_dirs if d.name.lower() in want]
    outs = []
    for fg in fg_dirs:
        fg_name = fg.name
        fg_label = ("SLS" if fg_name.lower().startswith("sale")
                    else "OPS" if fg_name.lower().startswith("op")
                    else "PCO" if fg_name.lower().startswith("pco")
                    else "PMA" if fg_name.lower().startswith("pma")
                    else fg_name[:3].upper())
        role_paths = sorted((fg / "Input").glob("*.xlsx"))
        frames = build_fg_frames(master, fg_label, role_paths)
        out = write_workbook(master, fg_name, fg_label, frames, fg / "reps", role_paths)
        outs.append(out)
    return outs

def main():
    ap = argparse.ArgumentParser(description="User Roles Master vs Input Comparison Pipeline")
    ap.add_argument("--root", type=str, default="/workspaces/role_cons2")
    ap.add_argument("--fg", action="append", help="Limit to specific FG names (e.g., Sales, Ops)")
    args = ap.parse_args()
    outs = run(Path(args.root), args.fg)
    print("=== OUTPUT FILES ===")
    for p in outs:
        print(p)

if __name__ == "__main__":
    main()
