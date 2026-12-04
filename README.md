# Vendor / liveness cross-check – how to run

Everything runs on your own laptop. No data is sent anywhere.

## 1. Extract (SE16N → export to Excel or text), save into ONE folder with these names
| File name | Table | Columns needed | Filter |
|---|---|---|---|
| `liveness.tsv` | ZHUM_LIVENESS | all columns (incl. Start/End Date) | none (an older copy is already here as liveness.txt – replace it) |
| `lfb1.xlsx` | LFB1 | Vendor (LIFNR), Company Code (BUKRS), Personnel Number (PERNR) | Vendor = `EV*` |
| `pa0001.tsv` | PA0001 | PERNR, Company Code, Personnel Area, Pers. Subarea, EE Group, EE Subgroup, Payroll Area, Business Area, Start Date, End Date | Start Date ≤ today AND End Date ≥ today |
| `pa0000.tsv` *(optional)* | PA0000 | PERNR, Employment Status (STAT2), Start Date, End Date | Start ≤ today, End ≥ today (all statuses – leavers are flagged, not removed) |
| `errors.xlsx` *(optional)* | your error list | anything – the "EV… is not defined in …" text is read automatically | – |
| `pa0006.xlsx` *(optional)* | PA0006 | PERNR, Subtype, Start Date, End Date | Subtype = 1, End Date ≥ today |

Technical names (LIFNR, BUKRS…) or SE16N descriptions both work. Leading zeros, dd.mm.yyyy or yyyymmdd dates, and 31.12.9999 are all handled.
If LFB1-PERNR is empty, the PERNR is taken from the vendor number (EV80019146 → 80019146).

## 2. Run
```
pip install pandas openpyxl        (once)
python3 vendor_liveness_check.py "/path/to/the/folder"
```

## 3. Result: `Vendor_Liveness_Check_<date>.xlsx` in the same folder
- **Summary** – counts
- **At risk** – active employees in a Live ITT company code with **no vendor in that company code** (errors that will happen), with vendor found elsewhere and permanent-address check
- **Error check** – each existing error: is the CoCd in the liveness table / Live ITT, is the vendor there now (already fixed → reprocess), employee's current CoCd (company-code change?), address check
- **CoCd not in table** – company codes with active employees that are missing from the liveness table
- **Liveness (as read)** – how the table was interpreted (check this once)

To use another liveness column, change `LIVE_COLUMN = "Live ITT"` at the top of the script.

## How liveness is decided
ZHUM_LIVENESS can be keyed on company code and also on personnel area, subarea, EE group/subgroup, payroll area and business area. A blank field in the table means "any value".
For each employee the script takes the **most specific valid rule** (valid today, most non-blank fields) that matches their PA0001 values, and uses its Live ITT flag.
If a rule uses a field your PA0001 extract doesn't have, the Summary shows a WARNING – re-extract PA0001 with that column.

## v7 (25 Nov 2026) – what changed
Run: `python3 vendor_check_v7.py ~/Documents/VendorData`
- **Employee vendors live in E1P.** LFB1 is only used from files with `e1p` in the name (e.g. `E1P_LFB1_employee_vendors`). `H1P_LFB1.tsv` is ignored with a note. Several E1P LFB1 files (split extracts) are combined.
- **No E1P LFB1 → errors-only mode:** the Error check tab still works (liveness, current company code, address, E1P copy); the At risk tab stays empty.
- **E1P PA0001 (optional, name with `e1p` + `pa0001`):** new column "E1P PA0001 vs H1P" = Same / DIFFERENT / NOT in E1P → tells whether the gap is the IDoc/ALE (HR data never reached E1P) or the vendor job (S01/S02/SM35).
- **PA0017 (optional):** IT0017 company code overrides IT0001 for the vendor check, as RPRAPA00 does.
- Vendor number fallback accepts `EV<pernr>` and `E<pernr>`; an empty PERNR (`00000000`) counts as blank.
- SE16/spool list exports (`|` separated, heading repeated on every page) are read directly.
- File names: `pa0001` no longer matches `pa0017`.
