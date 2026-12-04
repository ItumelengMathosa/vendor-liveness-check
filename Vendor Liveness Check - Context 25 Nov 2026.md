# Vendor / liveness cross-check – context handoff (25 Nov 2026)

Context from a separate chat, for continuing the work. No production data is included: only structure, counts and one example ID from the error list.

## 1. The problem
- Errors like **`EV80019146 is not defined in NO01`**. The comment column says "Permanent address missing in PC" (PC = PeopleConnect, the EC system).
- Read as: the employee vendor isn't defined in company code NO01, so the ITT posting fails.
- **Ask from the team** (Teams chat, Omkar Avinash Bhat):
  1. Take a company-code dump from **ZHUM_LIVENESS** with **ITT live**.
  2. Take the **active PERNR and GIN list** for those company codes.
  3. Compare the **vendor ID and the company code tagged to the vendor**.
  - "Local pernrs for IS – BMHR and BM51, skip IS pernr."
  - "Check if all vendors are created and also validate the assigned cocodes to vendors."
- **Punmesh Kumar added:** compare **H1P and E1P**. Data sometimes replicates to H1P but not to E1P. For example, after a **cross-country transfer** H1P has the new company code but E1P doesn't, possibly because a batch job failed.

## 2. Systems
- **H1P** (client 140) = the HR system. All SE16N extracts so far came from here.
- **E1P** = most likely the finance/ERP system that ITT posts into, where the "not defined in company code" error is raised. **Not yet confirmed.**

## 3. ZHUM_LIVENESS ("HUM ITT – Liveness Table", H1P)
- **Fields:**
  - keys: MANDT, LAND1, BUKRS
  - optional finer keys: WERKS, BTRTL, PERSG, PERSK, ABKRS, GSBER
  - validity: ENDDA, BEGDA
  - flags: LIVE_ITT, LIVE_EC, LIVE_PY
  - DESCRIPTION
- A **blank key field means "any value"**. Liveness can be set below company-code level; for example, CO06 is live only for personnel area 3821.
- **Extract (full table):** 870 company codes, 454 of them Live ITT, 871 rules valid today.
- BMHR and BM51 are country "98" (international). They are probably the IS (international staff) company codes.

## 4. Extracts done (H1P, SE16N, .tsv, stored locally in ~/Documents/VendorData, outside the folders shared with Claude)
| File | Table | Filter | Notes |
|---|---|---|---|
| zhum_liveness.tsv | ZHUM_LIVENESS | none | as above |
| H1P_PA001.tsv | PA0001 | BEGDA ≤ 25.11.2026, ENDDA ≥ 25.11.2026 | 516,848 employees. Short headings: PersNo., CoCd, PA, Subarea, EEGrp, ESgrp, PArea, BusA… |
| H1P_PA0000.tsv | PA0000 | same date filter, no STAT2 filter | STAT1/2/3 are all headed "S"; STAT2 = the 2nd "S" after "ActR". STAT2 counts: 0 = 393,852, 1 = 1,149, 3 = 121,868 |
| H1P_PA0709 | PA0709 (Person ID / GIN) | – | for GIN and IS ↔ local PERNR linking. Column not yet confirmed |
| H1P_LFB1.tsv | LFB1 | – | **12,262 rows, NO vendors start with EV, PERNR empty on every row.** Mostly 7-digit numeric suppliers. These are ordinary suppliers, not employee vendors |

## 5. Key findings so far
- **The vendor ID looks like EV + PERNR:** PERNR 80019146 exists in H1P PA0001.
- **H1P LFB1 holds no employee vendors**, so a cross-check against H1P LFB1 matches nothing. That's a data-source problem, not a result.
- **LFB1 structure:** it has its own **PERNR field (NUMC 8, with DB index "PER")**, plus SPERR (posting block per company code) and LOEVM (deletion flag per company code). In a system with employee vendors, filter LFB1 on **PERNR ≠ blank**.
- **LFA1 structure:** general vendor data with no PERNR or company code. Useful for "is the vendor created": LIFNR, KTOKK (account group), LOEVM, SPERR, SORTL.
- **Lookup of `EV80019146` → no results** (system/table still to confirm with the user).
- **Lookups still to do:**
  - E1P LFB1 with PERNR = 80019146
  - E1P LFA1 with LIFNR = `*80019146*`
  - E1P LFA1 with SORTL = EV80019146
- If nothing is found anywhere, "EV80019146" may be an ID built by the ITT interface or middleware, not an SAP vendor number.

## 6. Open questions
1. **Which system raises the errors** (E1P? the ITT interface log? middleware?) and where do the EV employee vendors actually live?
2. **Does E1P hold all the data**, meaning employee vendors (LFB1 with PERNR) and an HR mini-master (PA0001) for the H1P vs E1P company-code comparison? This links to the data-migration / SM35 work in the other chat.
3. **What is the GIN field** (PA0709 PERSONID_EXT or a custom field)?
4. **IS rule:** exclude PERNRs in BMHR/BM51 and use the local PERNR instead, or the reverse?

## 7. The script (runs locally on the user's Mac; nothing is sent anywhere)
- **Folder:** `~/Desktop/Vendor Liveness Check/`. Latest version: **`vendor_check_v6.py`**. An older copy kept getting saved back over updated files on the Mac, so each update now gets a new file name.
- **Run:** `python3 vendor_check_v6.py ~/Documents/VendorData` (Python 3.9, pandas and openpyxl installed with `python3 -m pip install --user`).
- **Reading the files:**
  - finds files by a name fragment (liveness, lfb1, pa0001/pa001, pa0000, pa0709, pa0006, error); the newest wins
  - reads .tsv, .txt, .csv and .xlsx in UTF-8, UTF-16 or cp1252
  - accepts SAP technical names, long or short headings, and repeated headings
- **Logic:**
  - **Liveness:** uses the most specific valid rule that matches the employee's PA0001 fields, with blank = any.
  - **At risk:** employee in a Live ITT rule AND (no vendor for their PERNR in their company code OR that vendor has a posting block or deletion flag).
  - **PERNR:** taken from LFB1-PERNR, falling back to EV<pernr> from the vendor number.
  - **Leavers:** flagged from PA0000 STAT2, not removed.
  - **GIN and IS (from PA0709):** adds GIN, an IS (BMHR/BM51) flag, and the person's other PERNRs.
  - **Error check tab:** reads "X is not defined in Y" messages from an errors file.
- **Output:** `Vendor_Liveness_Check_<date>.xlsx`, with tabs Summary, At risk, Error check, Not live or not in table, Liveness (as read).
- **Diagnostics printed** (counts and formats only, no values): LFB1 columns used, PERNR-filled counts, number formats, and "PERNRs in both LFB1 and PA0001".
- **Last run with H1P LFB1:** PERNRs in both = 0, so every live employee showed "no vendor". As expected, given H1P LFB1 has no employee vendors.

## 8. Next steps
1. Confirm where the employee vendors live: do the E1P lookups in section 5.
2. Extract **E1P LFB1** with PERNR ≠ blank, outputting LIFNR, BUKRS, PERNR, SPERR, LOEVM. Save as `E1P_LFB1.tsv` and move `H1P_LFB1.tsv` out of the folder.
3. Optionally extract **E1P PA0001** (same date filter; PERNR and BUKRS) for the H1P vs E1P company-code comparison. That comparison isn't built yet.
4. Confirm the IS rule and the GIN field, then add automatic IS skipping.
