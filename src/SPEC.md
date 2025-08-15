# Final Specification — User Roles Master vs Input Comparison Pipeline

Owner: S. Rajagopalan
Target Runtime: GitHub Codespaces (Python 3.12.1)
Desktop Companion: Excel 2019
Timezone for Timestamps: America/New_York (DST-aware)

---

1) Objective
Create a reliable, repeatable Python workflow to harvest role/profile Excel exports, standardize names, combine them into category workbooks, compare them with the latest master workbook, and generate FG-specific comparison reports with color-coded clusters and diff highlighting.

2) Scope
In scope: File discovery, selecting the latest master, tab name normalization, key construction, merging per-tab data, FG-specific output, colored blank separators, diff highlighting, logging, and summary validation.
Out of scope: Writing back to source systems, databases, or automating downloads.

3) Environment & Dependencies
- Python 3.12.1 (Codespaces)
- Excel 2019 (review only)
- Libraries: pandas, openpyxl, XlsxWriter, python-dateutil, pytz/zoneinfo

4) Directory Layout
Inputs/
  Master_files/
  Sales/
    Input/
    reps/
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
config.json
src/ (optional)

5) Naming Standards
- Master workbook: *_Master_MMDDYYYY_HHMM.xlsx (e.g., JM_Master_08112025_13_25.xlsx)
- Role input files: free-form; FG indicated by containing folder; tab names normalized.
- Report workbooks: FGCODE_Comp_DDMMYY_HH_MM.xlsx (NY time, 24h).
- Log file: embedded as a Log sheet per output.
- Column names (roles): timestamps are removed. Example: Inc_Updt_M_STR_TST_CS (no _08112025_09_50).

6) Sheets, Keys, and Fields

6.1 Security
- Key: Sec_Mstr = Table Name + "_" + Column Name
- Master fields: FG column (SLS/OPS/...), Inc_Updt_Mstr, Updt_Val_Mstr, Alw_Val_Mstr, Lbl_Mstr
- Role fields (per role): Inc_Updt_<role>, Updt_Val_<role>, Alw_Val_<role>, Lbl_<role>, DtaTyp_<role>, Fmt_<role>

6.2 Functions
- Key: Func_Mstr = Function Name
- Master fields: FG column, Inc_Updt_Mstr, Lvl_Mstr, SubLvl1_Mstr, SubLvl2_Mstr
- Role fields: Inc_Updt_<role>, SecLvl_<role>, MinSecLvl_<role>, ParMen_<role>, ButnPos_<role>, FuncSec_<role>, RecTyp_<role>, WndTtl_<role>

6.3 Auth_Pts
- Key: AuthP_Mstr = Function|Key 1|Key 2|Mode|Transaction Type
- Master fields: FG column, Inc_Updt_Mstr, TrnTyp_Mstr, Sec_Lvl_Mstr, Auth_Mstr
- Role fields: Inc_Upt_<role>, TranTyp_<role>, SecLvl_<role>, Auth_<role>

7) Output Tabs & Column Grouping

7.1 Cons_Sec
1. Sec_Mstr | FG column
2. Cluster: Inc_Updt_Mstr, then role Inc_Updt_* columns, then blank (Light Green)
3. Cluster: Updt_Val_Mstr + role columns, then blank (Pink)
4. Cluster: Alw_Val_Mstr + role columns, then blank (Light Blue)
5. Cluster: Lbl_Mstr + role columns, then blank (Orange)
6. Cluster: role DtaTyp_* then blank (Grey)
7. Cluster: role Fmt_* then blank (Black)

7.2 Cons_Func
1. Func_Mstr | FG column
2. Cluster: Inc_Updt_Mstr + role Inc_Updt_* then blank (Light Green)
3. Cluster: Lvl_Mstr + role SecLvl_* + MinSecLvl_* then blank (Yellow)
4. Cluster: role ParMen_* then blank (Pink)
5. Cluster: role ButnPos_* then blank (Light Blue)
6. Cluster: role FuncSec_* then blank (Grey)
7. Cluster: role RecTyp_* then blank (Grey)
8. Cluster: role WndTtl_* then blank (Grey)

7.3 Cons_Auth_Pts
1. AuthP_Mstr | FG column
2. Cluster: Inc_Updt_Mstr + role Inc_Upt_* then blank (Light Green)
3. Cluster: TrnTyp_Mstr + role TranTyp_* then blank (Yellow)
4. Cluster: Sec_Lvl_Mstr + role SecLvl_* then blank (Light Blue)
5. Cluster: Auth_Mstr + role Auth_* then blank (Pink)

Blank columns are colored from row 1 to max(2000, data rows) and applied after writing data.

8) Diff Highlighting
- For each cluster that has a master field, role cells are highlighted Yellow when str(role) != str(master) for the same row key.
- No diff applied where there is no master counterpart (e.g., DtaTyp_*, Fmt_*).

9) Master & FG Column Normalization
- Master tab matching is fuzzy: Security; Functions/Function; Auth/Auth_Pts/AuthPts.
- FG column lookup accepts variants: Sales -> SLS, Operations -> OPS, and SLS ONLY.

10) Processing Flow
1. Identify latest master in Inputs/Master_files by filename timestamp.
2. For each FG (folders under Inputs/ excluding Master_files):
   a. Read all Input/*.xlsx role files.
   b. Build keys and select fields per section 6.
   c. Merge master + roles by key for each tab.
   d. Write FG workbook with clustering, coloring, diffs, autosizing.
   e. Write Log tab with timestamp, master, FG, and Role Sources table.

11) Logging
- Log tab columns: Generated (NY), Master, FG, then a Role Sources grid:
  File | Has Security | Has Functions | Has Auth_Pts

12) Validation
Run role_con2_validate.py to confirm:
- Tabs exist.
- No role columns with timestamp suffixes.
- Log -> Role Sources enumerates all files from Inputs/<FG>/Input.

13) Deliverables
- role_con2.py (main pipeline)
- role_con2_validate.py (validator)
- requirements.txt
- README.md
- config.json (template)
- .gitignore

14) Notes & Constraints
- String-based comparisons after trimming; different textual forms of numbers may highlight.
- openpyxl may warn about unsupported Data Validation; safe to ignore.
- Pipeline is file-based only; no DB writes.
