"""
precreate_checks.py  –  used by vendor_check_v22.py (runs locally, nothing is sent anywhere)

Question answered: for an employee who still has NO vendor in their company code, will the vendor
create (RPRAPA00 -> RFBIKR00 -> XK01 as BATCH-HR) be rejected because of the data?

Three kinds of evidence, each labelled in the output ('Basis'):
  E1P config  – the employee's E1P PA0006 / PA0009 values checked against E1P tables
                (T005 postal code / bank account rules, T005S regions, BNKA bank keys,
                T042Z payment methods, T012 house banks, template vendors in LFB1)
  LFB1/LFA1   – the vendor number EV<PERNR> already exists but RPRAPA00 cannot find it by PERNR
  Seen in SM35 – the same value / company code already failed in the team's findings
                ('Vendor Creation Status' / 'Reason For Failure' columns on 'Active in scope')
  HR data pattern – placeholder values (postal code 1111111, bank key empty, gaps in the account)

No account numbers, names or postal codes are printed or written – only lengths and patterns.
"""
import re
from pathlib import Path

import pandas as pd

# column aliases added to the main script's ALIASES (technical name first, then SE16N headings)
ALIASES = {
    "land1":  ["land1", "ctr", "cty.", "country key", "cntry", "ctry", "country"],
    "pstlz":  ["pstlz", "postal code", "postl code", "postalcode", "post code", "zip code", "zip", "pcode"],
    "region": ["state", "bland", "region", "rg", "rgn", "reg", "region (state)"],
    "banks":  ["banks", "bank ctry", "bank country", "bank cntry", "bnk ctry", "bank country key", "bkcty"],
    "bankl":  ["bankl", "bank key", "bank keys", "bank number", "bank no."],
    "bankn":  ["bankn", "bank account", "bank acct", "bank acct no.", "bank account number", "account number",
               "acct no.", "account no."],
    "zlsch":  ["zlsch", "payment method", "pymt meth", "pymt meth.", "pmt meth", "paymt meth", "pm"],
    "lnplz":  ["lnplz", "postal code length", "pcode length", "pstl cde lngth", "lngth postal code"],
    "prplz":  ["prplz", "chk rule postal code", "check rule postal code", "rule pcode", "postal code check rule"],
    "lnbkn":  ["lnbkn", "bank acct length", "bank account length", "bank acct no length", "bank acct.length"],
    "prbkn":  ["prbkn", "chk rule bank acct", "check rule bank account", "rule bank acct", "bank acct check rule"],
    "hbkid":  ["hbkid", "house bank", "house bk", "hsebk"],
    "zwels":  ["zwels", "payment methods", "pymt meths", "payt meths", "list of payment methods", "pmnt meths"],
    "vstat":  ["vendor creation status"],
    "vreason": ["reason for failure"],
}
FILE_KEYS = {"t005": [r"t005(?![a-z0-9])"], "t005s": [r"t005s(?![a-z0-9])"], "bnka": [r"bnka"],
             "t012": [r"t012(?![a-z0-9])"], "t042z": [r"t042z"], "lfa1": [r"lfa1"]}
TEMPLATE_RX = re.compile(r"^E9999\d{4}$")          # template vendors E9999999x / E999999xx
RULES = {"1": (True, False, False), "2": (True, True, False), "3": (True, False, True), "4": (True, True, True),
         "5": (False, False, False), "6": (False, True, False), "7": (False, False, True), "8": (False, True, True)}
#        T005 check rule -> (no gaps, numeric, exact length)   rules 0/9/blank: not checked


def rule_problem(value, length, rule):
    """T005 postal code / bank account check rule. Returns a masked description or None."""
    v = str(value).strip()
    r = str(rule).strip()
    if not v or r not in RULES:
        return None
    nogap, numeric, exact = RULES[r]
    try:
        n = int(str(length).strip() or 0)
    except ValueError:
        n = 0
    if nogap and " " in v:
        return "contains a space (rule forbids gaps)"
    if numeric and not re.fullmatch(r"[0-9 ]*", v):
        return "not numeric (rule needs digits only)"
    if n and exact and len(v) != n:
        return f"{len(v)} characters, needs exactly {n}"
    if n and not exact and len(v) > n:
        return f"{len(v)} characters, max {n}"
    return None


def _placeholder(v):
    s = re.sub(r"[\s\-]", "", str(v))
    return len(s) >= 4 and len(set(s)) == 1


def _col(df, key, pick):
    return pick(df, key, required=False, aliases=ALIASES[key] + [key])


def _files(folder, key, h1_ok=False):
    keys = FILE_KEYS[key]
    hits = [p for p in folder.iterdir()
            if p.is_file() and not p.name.startswith(("~$", "Vendor_Liveness_Check_", "."))
            and p.suffix.lower() in (".xlsx", ".xls", ".csv", ".txt", ".tsv", "")
            and any(re.search(k, p.stem.lower()) for k in keys)
            and (h1_ok or not re.search(r"h1[pq]", p.stem.lower()))]
    hits.sort(key=lambda p: ("e1p" not in p.stem.lower(), -p.stat().st_mtime))
    return hits


def find_team_findings(folder: Path):
    """Newest workbook / text file in the folder with a 'Reason For Failure' column (the team's findings)."""
    cands = []
    for p in folder.iterdir():
        if not p.is_file() or p.name.startswith(("~$", ".")) or re.search(r"_v2[2-9]\.xlsx$", p.name):
            continue
        suf = p.suffix.lower()
        try:
            if suf in (".xlsx", ".xlsm"):
                from openpyxl import load_workbook
                wb = load_workbook(p, read_only=True)
                for ws in wb.worksheets:
                    hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
                    if any(re.sub(r"[^a-z]", "", str(h or "").lower()) == "reasonforfailure" for h in hdr):
                        cands.append((p.stat().st_mtime, p, ws.title))
                        break
                wb.close()
            elif suf in (".txt", ".tsv", ".csv"):
                head = p.read_bytes()[:20000].decode("utf-8", errors="ignore").lower()
                if "reason for failure" in head:
                    cands.append((p.stat().st_mtime, p, None))
        except Exception:
            continue
    if not cands:
        return None, None
    cands.sort(key=lambda x: x[0], reverse=True)
    return cands[0][1], cands[0][2]


def run_checks(folder, people, addr_now, bank_now, ven, tmpl, cocd_country, read_table, pick, norm_pernr,
               norm_cocd, note=print):
    """people: DataFrame PERNR, CoCd (employees without a usable vendor).
    addr_now / bank_now: E1P PA0006 sub 1 / PA0009 rows valid today, with a '_P' column (PERNR).
    ven: LFB1 frame of the main script (Vendor, CoCd, PERNR, PERNR_source).
    tmpl: LFB1 rows of template vendors (Vendor, CoCd + optional zwels / hbkid columns).
    Returns (risks, team, info): risks = one row per PERNR + CoCd + check; team = carried-over findings;
    info = list of (check, status) lines for the sheet and terminal."""
    info, risks = [], []

    def add(p, c, check, detail, basis):
        risks.append((p, c, check, detail, basis))

    # ---------------------------------------------------------------- team findings (Active in scope + 2 columns)
    team = pd.DataFrame(columns=["PERNR", "CoCd", "Team status", "Team reason"])
    f_team, sheet = find_team_findings(folder)
    if f_team is not None:
        if f_team.suffix.lower() in (".xlsx", ".xlsm"):
            t = pd.read_excel(f_team, sheet_name=sheet, dtype=str).fillna("")
        else:
            t = read_table(f_team)
            if not _col(t, "vreason", pick):            # pasted text: header may follow a sentence on line 1
                raw = f_team.read_text(encoding="utf-8", errors="replace").split("\n")
                i = raw[0].find("PERNR\t")
                raw[0] = raw[0][i:] if i >= 0 else raw[0]
                rows = [r.split("\t") for r in raw if r.strip()]
                w = len(rows[0])
                t = pd.DataFrame([r[:w] + [""] * (w - len(r)) for r in rows[1:]], columns=rows[0])
        cp, cc = pick(t, "pernr", required=False), pick(t, "cocd", required=False)
        cs, cr = _col(t, "vstat", pick), _col(t, "vreason", pick)
        if cp and cc and (cs or cr):
            team = pd.DataFrame({"PERNR": t[cp].map(norm_pernr), "CoCd": t[cc].map(norm_cocd),
                                 "Team status": t[cs].astype(str).str.strip() if cs else "",
                                 "Team reason": t[cr].astype(str).str.strip() if cr else ""})
            team = team[(team["PERNR"] != "") & ((team["Team status"] != "") | (team["Team reason"] != ""))]
            team = team.drop_duplicates(["PERNR", "CoCd"], keep="last")
            info.append(("Team findings", f"{f_team.name}{' / ' + sheet if sheet else ''}: {len(team)} rows with a "
                                          f"status or reason ({team['Team status'].value_counts().to_dict()})"))
        else:
            info.append(("Team findings", f"{f_team.name}: PERNR / company code / reason columns not recognised"))
    else:
        info.append(("Team findings", "not found – put the workbook with 'Vendor Creation Status' / "
                                      "'Reason For Failure' in the folder"))

    # ---------------------------------------------------------------- current HR values per PERNR (masked use only)
    def per_pernr(df, keys):
        if df is None or not len(df):
            return {}, {}
        cols = {k: _col(df, k, pick) for k in keys}
        d = df.drop_duplicates("_P", keep="last")

        def _last(c):                     # same value to_dict('records') gives when a column name repeats: the last
            x = d.loc[:, c]
            return (x.iloc[:, -1] if isinstance(x, pd.DataFrame) else x).tolist()
        # v29: column-wise instead of d.to_dict('records') over the whole (wide) table – same values, much faster
        arrs = {k: _last(c) for k, c in cols.items() if c}
        pl = d["_P"].tolist()
        vals = {}
        for i, p in enumerate(pl):
            vals[p] = {k: (str(arrs[k][i]).strip() if c else None) for k, c in cols.items()}
        return vals, cols
    addr, acols = per_pernr(addr_now, ["land1", "pstlz", "region"])
    bank, bcols = per_pernr(bank_now, ["banks", "bankl", "bankn", "zlsch"])
    for k, c in list(acols.items()) + list(bcols.items()):
        if c is None:
            info.append((f"Column {k.upper()}", "not in the PA0006/PA0009 extract – checks using it are skipped "
                                                "(re-pull with this field)"))

    # ---------------------------------------------------------------- learn from the team's SM35 findings
    bad_region, bad_pm, bad_bankkey = {}, {}, {}
    pc_exact, pc_max, acct_max, acct_nogap = {}, {}, {}, set()
    cc_fail, juris_cc = {}, set()
    for p, c, r in zip(team["PERNR"], team["CoCd"], team["Team reason"]):
        lr = r.lower()
        a, b = addr.get(p, {}), bank.get(p, {})
        if m := re.search(r"region\s+(\S+)\s+is\s+not\s+defined\s+for\s+country\s+([a-z]{2})", lr):
            bad_region.setdefault((m.group(2).upper(), m.group(1).upper()), r)
        elif m := re.search(r"payment\s+method\s+(\S+)\s+is\s+not\s+defined\s+for\s+country\s+([a-z]{2})", lr):
            bad_pm.setdefault((m.group(2).upper(), m.group(1).upper()), r)
        elif m := re.search(r"bank\s+data\s+does\s+not\s+exist\s+for\s+bank\s+country\s+([a-z]{2})\s+bank\s+key\s+(\S+)", lr):
            bad_bankkey.setdefault((m.group(1).upper(), m.group(2).upper()), r)
        elif m := re.search(r"reference\s+vendor\s+(\S+?)\s*,?\s*company\s+code\s+(\w+)", lr):
            cc_fail.setdefault(m.group(2).upper(), set()).add(f"template vendor {m.group(1).upper()} not in "
                                                              f"{m.group(2).upper()}")
        elif m := re.search(r"entry\s+(\w{4})\s+(\w+)\s+does\s+not\s+exist\s+in\s+t012", lr):
            cc_fail.setdefault(m.group(1).upper(), set()).add(f"house bank {m.group(2).upper()} not in T012")
        elif "payment method" in lr and "required" in lr:
            cc_fail.setdefault(c, set()).add("XK01 asks for payment methods (template / company code data)")
        elif "address information" in lr:
            cc_fail.setdefault(c, set()).add("XK01 asks for more address fields (which field: see SM35 log)")
        elif "house ba" in lr and "required" in lr:
            cc_fail.setdefault(c, set()).add("XK01 asks for org. assignment / bank / house bank data")
        elif "jurisdiction" in lr:
            juris_cc.add(c)
        elif m := re.search(r"postal\s+code\s+.*must\s+have\s+the\s+length\s+(\d+)", lr):
            if a.get("land1"):
                pc_exact[a["land1"].upper()] = int(m.group(1))
        elif m := re.search(r"postal\s+code\s+.*exceeds\s+(\d+)\s+characters", lr):
            if a.get("land1"):
                pc_max[a["land1"].upper()] = int(m.group(1))
        elif m := re.search(r"bank\s+acct\.?\s*no\..*longer\s+than\s+(\d+)\s+characters", lr):
            if b.get("banks"):
                acct_max[b["banks"].upper()] = int(m.group(1))
        elif "gaps" in lr and "bank" in lr:
            if b.get("banks"):
                acct_nogap.add(b["banks"].upper())
    info.append(("Learned from team findings",
                 f"{len(bad_region)} bad regions, {len(bad_pm)} bad payment methods, {len(bad_bankkey)} bad bank keys, "
                 f"postal code length for {sorted(set(pc_exact) | set(pc_max))}, bank account rules for "
                 f"{sorted(set(acct_max) | acct_nogap)}, company codes with config failures: {sorted(cc_fail)}, "
                 f"jurisdiction failures in: {sorted(juris_cc)}"))

    # ---------------------------------------------------------------- E1P config tables (optional)
    def load(key, cols, h1_ok=False):
        fs = _files(folder, key, h1_ok)
        if not fs:
            return None, None
        df = read_table(fs[0])
        got = {k: _col(df, k, pick) if k in ALIASES else pick(df, k, required=False) for k in cols}
        if any(v is None for v in got.values()):
            info.append((key.upper(), f"{fs[0].name}: columns not recognised {[k for k, v in got.items() if v is None]}"
                                      f" – found {list(df.columns)[:12]}"))
            return None, None
        out = pd.DataFrame({k: df[v].astype(str).str.strip().str.upper() for k, v in got.items()})
        info.append((key.upper(), f"{fs[0].name}: {len(out)} rows"))
        return out, fs[0]

    t005, _ = load("t005", ["land1", "lnplz", "prplz", "lnbkn", "prbkn"])
    t005s, _ = load("t005s", ["land1", "region"])
    bnka, _ = load("bnka", ["banks", "bankl"])
    t042z, _ = load("t042z", ["land1", "zlsch"])
    t012, _ = load("t012", ["cocd", "hbkid"])
    lfa1, _ = load("lfa1", ["vendor"])
    for key, df, what in (("t005", t005, "postal code and bank account length / format rules"),
                          ("t005s", t005s, "regions per country"), ("bnka", bnka, "bank keys"),
                          ("t042z", t042z, "payment methods per country"), ("t012", t012, "house banks")):
        if df is None and not any(k == key.upper() for k, _ in info):
            info.append((key.upper(), f"not in folder – {what} not checked against E1P "
                                      f"(only values already seen failing are caught)"))
    t005_of = t005.drop_duplicates("land1").set_index("land1").to_dict("index") if t005 is not None else {}
    regions = set(zip(t005s["land1"], t005s["region"])) if t005s is not None else None
    bnka_keys = set(zip(bnka["banks"], bnka["bankl"])) if bnka is not None else None
    bnka_ctry = set(bnka["banks"]) if bnka is not None else set()
    pm_ok = set(zip(t042z["land1"], t042z["zlsch"])) if t042z is not None else None
    pm_ctry = set(t042z["land1"]) if t042z is not None else set()
    hb_ok = set(zip(t012["cocd"], t012["hbkid"])) if t012 is not None else None

    # ---------------------------------------------------------------- company code level: template vendor data
    tmpl_cc = {}
    if tmpl is not None and len(tmpl):
        for r in tmpl.to_dict("records"):
            tmpl_cc.setdefault(r["CoCd"], []).append(r)
        info.append(("Template vendors (LFB1)", f"{tmpl['Vendor'].nunique()} template vendors in "
                                                f"{len(tmpl_cc)} company codes"))
    else:
        info.append(("Template vendors (LFB1)", "no E9999xxxx vendors in the LFB1 extract – template checks skipped "
                                                "(add LFB1 rows for LIFNR E9999* with ZWELS and HBKID)"))

    # ---------------------------------------------------------------- vendor numbers that already exist
    ev_rows = ven[ven["Vendor"].astype(str).str.match(r"^EV\d+$")]
    ev_where = {}
    for v, c, pn, src in zip(ev_rows["Vendor"], ev_rows["CoCd"], ev_rows["PERNR"], ev_rows.get("PERNR_source", "")):
        ev_where.setdefault(v, []).append((c, pn if src == "LFB1-PERNR" else ""))
    lfa1_set = set(lfa1["vendor"]) if lfa1 is not None else set()

    # ---------------------------------------------------------------- per employee
    for p, c in zip(people["PERNR"], people["CoCd"]):
        a, b = addr.get(p, {}), bank.get(p, {})
        cctry = (cocd_country.get(c) or "").upper()
        actry = (a.get("land1") or "").upper()
        # company code level
        for msg in sorted(cc_fail.get(c, ())):
            add(p, c, "Company code set-up", msg, "Seen in SM35 (team findings, same company code)")
        if tmpl_cc:
            if c not in tmpl_cc:
                add(p, c, "Template vendor", f"no template vendor E9999xxxx in {c}", "E1P config (LFB1)")
            else:
                rows = tmpl_cc[c]
                if all("zwels" in r and not str(r["zwels"]).strip() for r in rows):
                    add(p, c, "Template payment methods", f"template vendor(s) in {c} have no payment methods (ZWELS)",
                        "E1P config (LFB1)")
                if hb_ok is not None:
                    bad = sorted({str(r["hbkid"]).strip() for r in rows if str(r.get("hbkid", "")).strip()
                                  and (c, str(r["hbkid"]).strip().upper()) not in hb_ok})
                    if bad:
                        add(p, c, "House bank", f"template house bank {', '.join(bad)} not in T012 for {c}",
                            "E1P config (T012)")
        # vendor number already taken
        v = "EV" + p.zfill(8)
        for vc, vp in ev_where.get(v, []):
            if vc == c and vp != p:
                add(p, c, "Vendor number already exists",
                    f"{v} exists in {c} linked to {'PERNR ' + vp if vp else 'no PERNR'} – RPRAPA00 can't find it, "
                    f"XK01 create fails", "LFB1/LFA1")
        if v in lfa1_set and v not in ev_where:
            add(p, c, "Vendor number already exists",
                f"{v} exists in LFA1 but in no company code with this PERNR – create fails like the US07 case",
                "LFB1/LFA1")
        # address
        if a:
            pc, rg = a.get("pstlz") or "", (a.get("region") or "").upper()
            if pc and _placeholder(pc):
                add(p, c, "Postal code", f"placeholder value ({len(pc)} identical characters)", "HR data pattern")
            if pc and actry in t005_of:
                prob = rule_problem(pc, t005_of[actry].get("lnplz"), t005_of[actry].get("prplz"))
                if prob:
                    add(p, c, "Postal code", f"{actry}: {prob}", "E1P config (T005)")
            elif pc and actry:
                s = re.sub(r"\s", "", pc)
                if actry in pc_exact and len(pc) != pc_exact[actry]:
                    add(p, c, "Postal code", f"{actry}: {len(pc)} characters, needs exactly {pc_exact[actry]}",
                        "Seen in SM35 (team findings, same country)")
                elif actry in pc_max and len(s) > pc_max[actry]:
                    add(p, c, "Postal code", f"{actry}: {len(s)} characters, max {pc_max[actry]}",
                        "Seen in SM35 (team findings, same country)")
            if rg and actry:
                if regions is not None and actry in {x for x, _ in regions} and (actry, rg) not in regions:
                    add(p, c, "Region", f"region {rg} not defined for {actry}", "E1P config (T005S)")
                elif (actry, rg) in bad_region:
                    add(p, c, "Region", f"region {rg} not defined for {actry}",
                        "Seen in SM35 (team findings, same value)")
            if c in juris_cc and actry and cctry and actry != cctry:
                add(p, c, "Jurisdiction code", f"address country {actry} ≠ company code country {cctry}",
                    "Seen in SM35 (jurisdiction errors in this company code)")
        # bank
        if b:
            bks, bkl, acct = (b.get("banks") or "").upper(), (b.get("bankl") or "").upper(), b.get("bankn") or ""
            pm = (b.get("zlsch") or "").upper()
            if bcols.get("bankl") and not bkl:
                add(p, c, "Bank key", "bank key empty (XK01: 'Enter Bank Key')", "HR data pattern")
            elif bkl and bnka_keys is not None and bks in bnka_ctry and (bks, bkl) not in bnka_keys:
                add(p, c, "Bank key", f"bank key {bkl} not in BNKA for {bks}", "E1P config (BNKA)")
            elif (bks, bkl) in bad_bankkey:
                add(p, c, "Bank key", f"bank key {bkl} not in BNKA for {bks}", "Seen in SM35 (team findings, same value)")
            if acct and bks in t005_of:
                prob = rule_problem(acct, t005_of[bks].get("lnbkn"), t005_of[bks].get("prbkn"))
                if prob:
                    add(p, c, "Bank account", f"{bks}: {prob}", "E1P config (T005)")
            elif acct and bks:
                if bks in acct_max and len(acct) > acct_max[bks]:
                    add(p, c, "Bank account", f"{bks}: {len(acct)} characters, max {acct_max[bks]}",
                        "Seen in SM35 (team findings, same country)")
                elif bks in acct_nogap and " " in acct.strip():
                    add(p, c, "Bank account", f"{bks}: contains a space", "Seen in SM35 (team findings, same country)")
            if pm and cctry:
                if pm_ok is not None and cctry in pm_ctry and (cctry, pm) not in pm_ok:
                    add(p, c, "Payment method", f"IT0009 payment method {pm} not defined for {cctry} in E1P T042Z",
                        "E1P config (T042Z)")
                elif (cctry, pm) in bad_pm:
                    add(p, c, "Payment method", f"payment method {pm} not defined for {cctry}",
                        "Seen in SM35 (team findings, same value)")

    risks = pd.DataFrame(risks, columns=["PERNR", "CoCd", "Check", "Detail", "Basis"]).drop_duplicates()
    info.append(("Pre-create risks found", f"{risks['PERNR'].nunique()} employees, {len(risks)} findings"))
    return risks, team, info


def validate(risks, team, people):
    """How many of the team's 'Unsuccessful' cases (still without a vendor) the checks catch."""
    if not len(team):
        return []
    uns = team[team["Team status"].str.lower().str.startswith("unsucc")]
    still = uns.merge(people[["PERNR", "CoCd"]], on=["PERNR", "CoCd"])
    key = set(zip(risks["PERNR"], risks["CoCd"]))
    indep = set(zip(risks.loc[~risks["Basis"].str.startswith("Seen in SM35"), "PERNR"],
                    risks.loc[~risks["Basis"].str.startswith("Seen in SM35"), "CoCd"]))
    pairs = set(zip(still["PERNR"], still["CoCd"]))
    return [("Team 'Unsuccessful' cases", f"{len(uns)} in findings, {len(pairs)} still without a vendor"),
            ("   caught by any check", f"{len(pairs & key)} of {len(pairs)}"),
            ("   caught without the team's findings", f"{len(pairs & indep)} of {len(pairs)} (E1P config / LFB1 / "
                                                      f"HR data pattern only – the fair test)")]
