# User Roles — Master vs Input Comparison Pipeline

Generates FG-specific Excel comparison workbooks by comparing the latest Master workbook to all role files in each FG’s `Input/` folder.

## Quick Start

```bash
pip install -r requirements.txt

# run all FGs (except Master_files)
python src/role_con2.py --root /workspaces/role_cons2 
#  files moved to /src python role_con2.py --root /workspaces/role_cons2

# run a subset
## python role_con2.py --root /workspaces/role_cons2 --fg Sales --fg Ops
```
python src/role_con2.py --root /workspaces/role_cons2 --fg Sales --OPS 

## Directory Layout
```
Inputs/
  Master_files/
  Sales/
    Input/      # put role xlsx here
    reps/       # outputs go here
  Ops/
    Input/
    reps/
  PCo/
    Input/
    reps/
  PMa/
    Input/
    reps/
trnsl/
logs/
reps/
config.json (optional)
```

## What the Script Does
- Selects the **newest master** in `Inputs/Master_files` by `*_Master_MMDDYYYY_HHMM.xlsx` (fallback: file mtime).
- For each FG folder (`Sales`, `Ops`, …), reads **every** `.xlsx` in `Input/`.
- Builds one output workbook per FG: `FGCODE_Comp_DDMMYY_HH_MM.xlsx` (NY time), with tabs:
  - `Cons_Sec` (Security)
  - `Cons_Func` (Functions)
  - `Cons_Auth_Pts` (Auth_Pts)
  - `Log` (timestamp, master, FG, and **Role Sources** listing with sheet presence flags)

## Keys
- `Cons_Sec`: `Sec_Mstr = Table Name + "_" + Column Name`
- `Cons_Func`: `Func_Mstr = Function Name`
- `Cons_Auth_Pts`: `AuthP_Mstr = Function|Key 1|Key 2|Mode|Transaction Type`

## Column Grouping & Highlighting
- Master columns appear first, then role columns grouped by cluster, with a **blank colored column** between clusters.
- Clusters:
  - **Security**: `Inc_Updt`, `Updt_Val`, `Alw_Val`, `Lbl`, `DtaTyp`, `Fmt`
  - **Functions**: `Inc_Updt`, `Lvl` vs `SecLvl/MinSecLvl`, `ParMen`, `ButnPos`, `FuncSec`, `RecTyp`, `WndTtl`
  - **Auth_Pts**: `Inc_Upt`, `TrnTyp`, `Sec_Lvl`, `Auth`
- **Color fills** on the blank columns extend from row 1 to `max(2000, data rows)`.
- **Yellow highlighting** on any role cell that differs from the corresponding master field for the same key row.

## Naming
- Role field columns **do not include timestamps**. Example: `Inc_Updt_M_STR_TST_CS` (no `_08112025_09_50`).
- Output filenames include run timestamp in **NY (America/New_York)** as `DDMMYY_HH_MM`.

## Notes
- You may see `openpyxl` warnings like _“Data Validation extension is not supported and will be removed”_. Harmless.
- Sheet name matching is **fuzzy**: `Security`, `Functions`/`Function`, `Auth`/`Auth_Pts`/`AuthPts`.
- Master FG columns are matched via variants, e.g., `Sales`~`SLS`, `Operations`~`OPS`.

## Validation
After running, validate outputs:

```bash
python role_con2_validate.py --root /workspaces/role_cons2 --fg Sales --fg Ops
```

The validator checks:
- Output file exists per FG under `Inputs/<FG>/reps/`.
- Tabs are present.
- Role columns don’t carry timestamp suffixes.
- `Log` contains **Role Sources** enumerating each file in `Inputs/<FG>/Input/` with sheet flags.
