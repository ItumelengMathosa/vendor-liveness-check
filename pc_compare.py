#!/usr/bin/env python3
"""People Connect -> H1P -> E1P comparison (one row per PC person + company code).

Each PC person is counted ONCE, at the first place the chain breaks
(match: PC 'worker' = H1P PERNR; PC 'Person Id' is PC's own number, tried as GIN only as a fall-back):
  0  Out of scope                  PC company code has no employees in H1P        -> other HR system, not compared
  1  Not in H1P                    the PC worker ID is not an H1P PERNR            -> replication (BIB), not a vendor issue
  1x Can't be linked               no worker ID on the person's PC rows            -> not a finding (export limitation)
  2  No current H1P assignment     PERNR(s) exist but no PA0001 record valid today
  3  Company code differs          no PERNR of the person has the PC company code in H1P PA0001 today
  4  EE group differs              PC employee group <> H1P PA0001-PERSG (same company code)
  5  Expense bank: not in H1P      PC has an EXPENSES payment record, H1P has no IT0009 subtype 2 valid today
  6  Expense bank: different       account / bank key / IBAN / bank country / payee differ (values masked)
  7  No expense bank in PC         PC has no EXPENSES payment record -> source data gap (cause 6b later)
  OK Same                          PC and H1P agree
An extra column says whether E1P IT0009 subtype 2 matches H1P (if an E1P PA0009 file is in the folder).

Population (same rules as vendor_check_v28): PC employee group 9 (External/Contract) and H1P controlling
area SLB8 are flagged 'Excluded' and left out of the counts; EE groups 1/2 are flagged 'Known'.

Files (in the folder): the PC export (name contains 'bankrecon' or 'pc_', or pass --pc <file>),
H1P_PA0709, H1P_PA0001, H1P_PA0009 (and optionally E1P_PA0009). No account number, IBAN or name is
written out: only 'same / differs', and for differences the last 4 characters + length.

Run:  python3 pc_compare.py ~/Documents/VendorData [--pc <file name>] [--no-cache]
Out:  PC_vs_H1P_<date>.xlsx (every row) and PC_vs_H1P_<date>_LIGHT.xlsx (only rows that differ – to share).
      --full-only / --light-only to write just one.
"""
import re
import sys
from pathlib import Path

import pandas as pd

import vendor_check_v28 as V

TODAY = V.TODAY
EXPENSE_PAY_TYPE = "EXPENSES"     # PC Standard Pay Type that feeds IT0009 subtype 2 (travel expenses)
H1P_SUBTY = "2"
EXCL_PC_EEG = {"9"}
KNOWN_EEG = set(V.KNOWN_PERSG)
V.ALIASES.setdefault("iban", ["iban", "iban number"])

# PC columns (exact headings of the PC report), with fall-backs
PC_COLS = {
    "gin": ["Person Id", "Person ID", "personIdExternal"],
    "cocd": ["Company (Company Code ID)", "Company"],
    "eeg": ["Employee Group (externalCode)"],
    "paytype": ["Standard Pay Type"],
    "begda": ["effectiveStartDate"],
    "endda": ["effectiveEndDate"],
    "bankn": ["Account Number"],
    "bankl": ["Routing Number", "Bank (externalCode)"],
    "bankl2": ["Bank (externalCode)"],
    "iban": ["iban", "IBAN"],
    "banks": ["bankCountry (code)"],
    "emftx": ["Payee Name"],
    "worker": ["worker"],
}

ISO3_TO_2 = dict(p.split(":") for p in (
    "AFG:AF ALB:AL DZA:DZ AND:AD AGO:AO ARG:AR ARM:AM AUS:AU AUT:AT AZE:AZ BHS:BS BHR:BH BGD:BD BRB:BB BLR:BY "
    "BEL:BE BLZ:BZ BEN:BJ BTN:BT BOL:BO BIH:BA BWA:BW BRA:BR BRN:BN BGR:BG BFA:BF BDI:BI KHM:KH CMR:CM CAN:CA "
    "CPV:CV CAF:CF TCD:TD CHL:CL CHN:CN COL:CO COM:KM COG:CG COD:CD CRI:CR CIV:CI HRV:HR CUB:CU CYP:CY CZE:CZ "
    "DNK:DK DJI:DJ DOM:DO ECU:EC EGY:EG SLV:SV GNQ:GQ ERI:ER EST:EE SWZ:SZ ETH:ET FJI:FJ FIN:FI FRA:FR GAB:GA "
    "GMB:GM GEO:GE DEU:DE GHA:GH GRC:GR GTM:GT GIN:GN GNB:GW GUY:GY HTI:HT HND:HN HKG:HK HUN:HU ISL:IS IND:IN "
    "IDN:ID IRN:IR IRQ:IQ IRL:IE ISR:IL ITA:IT JAM:JM JPN:JP JOR:JO KAZ:KZ KEN:KE KWT:KW KGZ:KG LAO:LA LVA:LV "
    "LBN:LB LSO:LS LBR:LR LBY:LY LIE:LI LTU:LT LUX:LU MAC:MO MDG:MG MWI:MW MYS:MY MDV:MV MLI:ML MLT:MT MRT:MR "
    "MUS:MU MEX:MX MDA:MD MCO:MC MNG:MN MNE:ME MAR:MA MOZ:MZ MMR:MM NAM:NA NPL:NP NLD:NL NZL:NZ NIC:NI NER:NE "
    "NGA:NG MKD:MK NOR:NO OMN:OM PAK:PK PAN:PA PNG:PG PRY:PY PER:PE PHL:PH POL:PL PRT:PT PRI:PR QAT:QA ROU:RO "
    "RUS:RU RWA:RW SAU:SA SEN:SN SRB:RS SYC:SC SLE:SL SGP:SG SVK:SK SVN:SI SOM:SO ZAF:ZA KOR:KR SSD:SS ESP:ES "
    "LKA:LK SDN:SD SUR:SR SWE:SE CHE:CH SYR:SY TWN:TW TJK:TJ TZA:TZ THA:TH TGO:TG TTO:TT TUN:TN TUR:TR TKM:TM "
    "UGA:UG UKR:UA ARE:AE GBR:GB USA:US URY:UY UZB:UZ VEN:VE VNM:VN YEM:YE ZMB:ZM ZWE:ZW BMU:BM CYM:KY GIB:GI "
    "GRL:GL GUM:GU JEY:JE GGY:GG IMN:IM NCL:NC PYF:PF REU:RE MTQ:MQ GLP:GP GUF:GF PSE:PS XKX:XK TLS:TL SXM:SX "
    "CUW:CW ABW:AW VGB:VG").split())


def col(df, names):
    low = {str(c).strip().lower(): c for c in df.columns}
    for n in names:
        if n.lower() in low:
            return low[n.lower()]
    return None


def norm(x, key):
    t = re.sub(r"\s+", " ", str(x).strip().upper())
    if t in ("", "NAN", "NONE"):
        return ""
    if re.fullmatch(r"\d+\.0", t):
        t = t[:-2]
    if key in ("bankn", "bankl", "iban"):
        t = t.replace(" ", "").replace("-", "").lstrip("0")
    if key == "banks" and len(t) == 3:
        t = ISO3_TO_2.get(t, t)
    if key == "emftx":
        t = re.sub(r"[^A-Z0-9 ]", "", t)
    return t


def mask(v):
    v = str(v).strip()
    if v.lower() in ("", "nan"):
        return ""
    return ("…" + v[-4:] if len(v) > 4 else "…") + f" ({len(v)})"


PC_CACHE_VERSION = 1


def read_pc_raw(path):
    """The PC Excel as text, cached in <folder>/.vendor_check_cache while the file is unchanged (big Excel files
    take minutes to read; the cache takes seconds). --no-cache forces a fresh read."""
    import pickle
    st = path.stat()
    stamp = ("pc", str(path.resolve()), st.st_size, st.st_mtime_ns, PC_CACHE_VERSION, pd.__version__)
    cf = V._cache_file(path)
    if V.USE_CACHE and cf.exists():
        try:
            with open(cf, "rb") as fh:
                saved, raw = pickle.load(fh)
            if saved == stamp:
                print(f"Reading PC export {path.name}: from cache (file unchanged)")
                return raw
        except Exception:                                                  # noqa: BLE001
            pass
    print(f"Reading PC export {path.name} (large Excel files take a few minutes the first time)…", flush=True)
    raw = pd.read_excel(path, header=None, dtype=str).fillna("")
    if V.USE_CACHE:
        try:
            cf.parent.mkdir(exist_ok=True)
            tmp = cf.with_suffix(".tmp")
            with open(tmp, "wb") as fh:
                pickle.dump((stamp, raw), fh, protocol=pickle.HIGHEST_PROTOCOL)
            tmp.replace(cf)
        except Exception:                                                  # noqa: BLE001
            pass
    return raw


def read_pc(path):
    raw = read_pc_raw(path)
    top = raw.head(15)
    hdr = int(top.apply(lambda r: (r.str.strip() != "").sum(), axis=1).idxmax())
    df = raw.iloc[hdr + 1:].copy()
    df.columns = [str(c).strip() for c in raw.iloc[hdr]]
    print(f"   header on row {hdr + 1}, {len(df):,} data rows, {df.shape[1]} columns")
    out = {}
    for k, names in PC_COLS.items():
        c = col(df, names)
        out[k] = df[c].astype(str).str.strip() if c else pd.Series("", index=df.index)
        if c is None and k not in ("bankl2", "worker"):
            print(f"   WARNING: PC column for '{k}' not found ({names})")
    pc = pd.DataFrame(out)
    pc["GIN"] = pc["gin"].map(V.norm_pernr)
    pc = pc[pc["GIN"] != ""]
    return pc


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args:
        sys.exit(__doc__)
    folder = Path(args[0]).expanduser()
    pc_name = sys.argv[sys.argv.index("--pc") + 1] if "--pc" in sys.argv else None
    if pc_name:
        f_pc = folder / pc_name
    else:
        hits = [p for p in folder.iterdir() if p.is_file() and not p.name.startswith(("~$", ".", "PC_vs_H1P_"))
                and re.search(r"bankrecon|^pc_|people.?connect", p.name, re.I)]
        if not hits:
            sys.exit("No PC export found – name it with 'pc_' / 'bankrecon' or pass --pc <file name>")
        f_pc = max(hits, key=lambda p: p.stat().st_mtime)
    f709 = V.find_file(folder, "pa0709", True, e1p=False)
    f1 = V.find_file(folder, "pa0001", True, e1p=False)
    f9 = V.find_file(folder, "pa0009", False, e1p=False)
    f9e = V.find_file(folder, "pa0009", False, e1p=True)
    f1e = V.find_file(folder, "pa0001", False, e1p=True)

    # ---------------- PC
    pc = read_pc(f_pc)
    print(f"   PC persons: {pc['GIN'].nunique():,}")
    # job data per person + company code (EE group may sit on another row of the same person)
    eeg_of = (pc[pc["eeg"] != ""].groupby(["GIN", "cocd"])["eeg"].agg(lambda x: "/".join(sorted(set(x)))).to_dict())
    eeg_any = pc[pc["eeg"] != ""].groupby("GIN")["eeg"].agg(lambda x: "/".join(sorted(set(x)))).to_dict()
    # expense bank record valid today (fall back to the latest one)
    ex = pc[pc["paytype"].str.upper() == EXPENSE_PAY_TYPE].copy()
    ex["Begin"], ex["End"] = ex["begda"].map(V.to_date), ex["endda"].map(V.to_date)
    cur = ex[(ex["Begin"].isna() | (ex["Begin"] <= TODAY)) & (ex["End"].isna() | (ex["End"] >= TODAY))]
    cur = cur.sort_values("Begin").drop_duplicates(["GIN", "cocd"], keep="last")
    pc_bank = {(g, c): r for g, c, r in zip(cur["GIN"], cur["cocd"], cur.to_dict("records"))}
    persons = pc[["GIN", "cocd"]].drop_duplicates()
    print(f"   PC person + company code combinations: {len(persons):,} | with an EXPENSES bank record valid today: "
          f"{len(pc_bank):,}")

    # ---------------- H1P
    p7 = V.read_table(f709)
    c7p, c7g = V.pick(p7, "pernr"), V.pick(p7, "gin")
    g = pd.DataFrame({"PERNR": p7[c7p].map(V.norm_pernr), "GIN": p7[c7g].map(V.norm_pernr)})
    g = g[(g["PERNR"] != "") & (g["GIN"] != "")].drop_duplicates()
    pernrs_of = g.groupby("GIN")["PERNR"].agg(list).to_dict()
    p1 = V.read_table(f1)
    c1p, c1b = V.pick(p1, "pernr"), V.pick(p1, "cocd")
    c1s, c1e = V.pick(p1, "begda", required=False), V.pick(p1, "endda", required=False)
    c1g = V.pick(p1, "PERSG", required=False, aliases=V.ORG_ALIASES["PERSG"])
    c1k = V.pick(p1, "kokrs", required=False)
    a = pd.DataFrame({"PERNR": p1[c1p].map(V.norm_pernr), "CoCd": p1[c1b].astype(str).str.strip().str.upper(),
                      "EEG": p1[c1g].astype(str).str.strip() if c1g else "",
                      "KOKRS": p1[c1k].astype(str).str.strip().str.upper() if c1k else ""})
    if c1s and c1e:
        b, e = p1[c1s].map(V.to_date), p1[c1e].map(V.to_date)
        a = a[(b <= TODAY) & (e >= TODAY)]
    a = a[a["PERNR"] != ""].drop_duplicates("PERNR", keep="last")
    asg = {p: (c, eg, k) for p, c, eg, k in zip(a["PERNR"], a["CoCd"], a["EEG"], a["KOKRS"])}
    # v4: E1P company code today (third step of the chain)
    e1p_cc = {}
    if f1e:
        pe = V.read_table(f1e)
        cep, ceb = V.pick(pe, "pernr"), V.pick(pe, "cocd")
        ces, cee = V.pick(pe, "begda", required=False), V.pick(pe, "endda", required=False)
        ea = pd.DataFrame({"PERNR": pe[cep].map(V.norm_pernr), "CoCd": pe[ceb].astype(str).str.strip().str.upper()})
        if ces and cee:
            ea = ea[(pe[ces].map(V.to_date) <= TODAY) & (pe[cee].map(V.to_date) >= TODAY)]
        ea = ea[ea["PERNR"] != ""].drop_duplicates("PERNR", keep="last")
        e1p_cc = dict(zip(ea["PERNR"], ea["CoCd"]))
        print(f"   E1P PA0001: {len(e1p_cc):,} PERNRs with a company code valid today")
    # v2: People Connect 'Person Id' is NOT the GIN; 'worker' is the PERNR of the employment (checked on real data:
    # most worker values are H1P PERNRs). Link each PC person to H1P through the worker IDs on its own rows.
    pc["W"] = pc["worker"].map(V.norm_pernr)
    h1p_pernrs = set(g["PERNR"]) | set(asg)
    wrows = pc[pc["W"].isin(h1p_pernrs)]
    worker_of, via_gin = {}, set()
    for gn, w in zip(wrows["GIN"].tolist(), wrows["W"].tolist()):
        worker_of.setdefault(gn, set()).add(w)
    # v3: for part of PC the 'worker' value is the GIN, not the PERNR (proven: 36,040 of 36,508 unmatched worker
    # IDs are H1P PA0709 GINs). Link those through PA0709 GIN -> PERNRs.
    grows = pc[(pc["W"] != "") & ~pc["W"].isin(h1p_pernrs) & pc["W"].isin(set(pernrs_of))]
    for gn, w in zip(grows["GIN"].tolist(), grows["W"].tolist()):
        worker_of.setdefault(gn, set()).update(pernrs_of[w])
        via_gin.add(gn)
    print(f"   PC persons linked via worker = PERNR: {wrows['GIN'].nunique():,} | via worker = GIN (PA0709): "
          f"{len(via_gin):,}")
    any_worker = set(pc.loc[pc["W"] != "", "GIN"])
    gin_of_pernr = dict(zip(g["PERNR"], g["GIN"]))
    h1p_cocds = set(a["CoCd"]) - {""}                    # company codes H1P has employees in today
    wk = set(pc.loc[pc["W"] != "", "W"])
    if wk:
        print(f"   check: PC 'worker' values that are H1P PERNRs: {len(wk & set(g['PERNR'])):,} of {len(wk):,} "
              "(if most match, 'worker' is the PERNR of the employment)")

    def bank_today(path, label):
        t = V.read_table(path)
        cp, cs = V.pick(t, "pernr"), V.pick(t, "subty", required=False)
        cb, ce = V.pick(t, "begda", required=False), V.pick(t, "endda", required=False)
        cols = {k: V.pick(t, k, required=False) for k in ("banks", "bankl", "bankn", "iban", "emftx")}
        d = pd.DataFrame({"PERNR": t[cp].map(V.norm_pernr),
                          "SUBTY": t[cs].astype(str).str.strip().str.lstrip("0").replace("", "0") if cs else H1P_SUBTY})
        for k, c in cols.items():
            d[k] = t[c].astype(str) if c else ""
        if cb and ce:
            d["Begin"], d["End"] = t[cb].map(V.to_date), t[ce].map(V.to_date)
            d = d[(d["Begin"] <= TODAY) & (d["End"] >= TODAY)].sort_values("Begin")
        d = d[(d["SUBTY"] == H1P_SUBTY) & (d["PERNR"] != "")].drop_duplicates("PERNR", keep="last")
        found = [k for k, c in cols.items() if c]
        print(f"   {label}: {len(d):,} PERNRs with IT0009 subtype {H1P_SUBTY} valid today; fields: {', '.join(found)}")
        return {p: r for p, r in zip(d["PERNR"], d.to_dict("records"))}, set(found)

    h9, h9f = bank_today(f9, "H1P PA0009") if f9 else ({}, set())
    e9, e9f = bank_today(f9e, "E1P PA0009") if f9e else ({}, set())
    names = {"bankn": "Account number", "bankl": "Bank key", "iban": "IBAN", "banks": "Bank country",
             "emftx": "Payee"}

    # ---------------- compare
    rows = []
    for gin, cocd in persons.itertuples(index=False):
        wp = sorted(worker_of.get(gin, ()))
        pern = wp or pernrs_of.get(gin, [])
        how = (("PC worker = H1P GIN (PA0709)" if gin in via_gin else "PC worker = H1P PERNR") if wp
               else ("PC Person Id = H1P GIN" if pern else ""))
        cur_asg = {p: asg[p] for p in pern if p in asg}
        same_cc = [p for p, (c, _, _) in cur_asg.items() if c == cocd.upper()]
        pernr = same_cc[0] if same_cc else (next(iter(cur_asg)) if cur_asg else "")
        h_cc, h_eeg, h_kokrs = cur_asg.get(pernr, ("", "", ""))
        pc_eeg = eeg_of.get((gin, cocd), eeg_any.get(gin, ""))
        pb = pc_bank.get((gin, cocd))
        hb = h9.get(pernr) if pernr else None
        diffs, detail = [], ""
        if cocd.upper() not in h1p_cocds:
            res = "0 Company code not in H1P (other HR system) – out of scope"
        elif not pern and gin in any_worker:
            res = "1 Not in H1P – PC worker ID is not an H1P PERNR (replication – BIB)"
        elif not pern:
            res = "1x Can't be linked – no worker ID on the PC rows (no payment info in the export)"
        elif not cur_asg:
            res = "2 No current H1P assignment (PA0001 valid today)"
        elif not same_cc and h_cc == "NONL":
            res = "3n H1P company code is NONL (PC has a real company code)"
        elif not same_cc:
            res = "3 Company code differs PC vs H1P"
        elif pc_eeg and h_eeg and h_eeg not in pc_eeg.split("/"):
            res = "4 EE group differs PC vs H1P"
        elif pb is None:
            res = "7 No expense bank details in PC (source data gap)"
        elif not f9:
            res = "– Bank not compared (no H1P PA0009 file)"
        elif hb is None:
            res = f"5 Expense bank in PC, no IT0009 subtype {H1P_SUBTY} in H1P"
        else:
            for k in ("bankn", "bankl", "iban", "banks", "emftx"):
                if k not in h9f:
                    continue
                pv = pb.get(k, "")
                if k == "bankl":
                    pvs = {norm(pb.get("bankl", ""), k), norm(pb.get("bankl2", ""), k)} - {""}
                    if pvs and norm(hb.get(k, ""), k) not in pvs:
                        diffs.append(names[k])
                    continue
                if norm(pv, k) and norm(pv, k) != norm(hb.get(k, ""), k):
                    diffs.append(names[k])
            res = ("6 Expense bank differs: " + ", ".join(diffs)) if diffs else "OK Same"
            if diffs and "Account number" in diffs:
                detail = f"PC {mask(pb.get('bankn'))} / H1P {mask(hb.get('bankn'))}"
        if e9 and pernr and hb is not None:
            eb = e9.get(pernr)
            if eb is None:
                e_res = "Missing in E1P"
            else:
                ed = [names[k] for k in ("bankn", "bankl", "iban", "banks", "emftx")
                      if k in h9f and k in e9f and norm(hb.get(k, ""), k) != norm(eb.get(k, ""), k)]
                e_res = ("Different: " + ", ".join(ed)) if ed else "Same"
        else:
            e_res = "" if not e9 else "n/a"
        eeg_for_pop = pc_eeg or h_eeg
        if res.startswith("0 "):
            grp = "Out of scope – company code not in H1P"
        elif set(eeg_for_pop.split("/")) & EXCL_PC_EEG or h_kokrs in V.EXCLUDE_KOKRS:
            grp = "Excluded – EE group 9 / controlling area SLB8"
        elif set(eeg_for_pop.split("/")) & KNOWN_EEG:
            grp = "Known – EE group 1 / 2"
        else:
            grp = "Main – other EE groups"
        # v4: where does the chain PC -> H1P -> E1P first break?
        e_cc = e1p_cc.get(pernr, "") if pernr else ""
        if res.startswith(("0 ", "1x ")):
            stage, h_e = "Not assessed (out of scope / can't be linked)", ""
        else:
            if not pernr or not cur_asg:
                h_e = ""
            elif not e1p_cc:
                h_e = "n/a (no E1P PA0001 file)"
            elif not e_cc:
                h_e = "Not in E1P"
            elif e_cc != h_cc:
                h_e = "Company code differs H1P vs E1P"
            elif e_res.startswith(("Missing", "Different")):
                h_e = "Bank: " + e_res
            else:
                h_e = "Same"
            if res.startswith("3n "):
                stage = "H1P company code NONL (to confirm)"
            elif res.startswith(("1 ", "2 ", "3 ", "4 ", "5 ", "6 ")):
                stage = "PC → H1P differs"
            elif h_e not in ("Same", "", "n/a (no E1P PA0001 file)"):
                stage = "H1P → E1P differs"
            elif res.startswith("7 "):
                stage = "PC has no expense bank (rest agrees)"
            else:
                stage = "All agree (PC = H1P = E1P)"
        rows.append({"Where it differs": stage, "H1P vs E1P": h_e,
                     "E1P company code": e_cc,
                     "PC Person Id": gin, "Matched via": how,
                     "H1P GIN": gin_of_pernr.get(pernr, "") if pernr else "", "Requirement group": grp, "PC company code": cocd,
                     "PC EE group": pc_eeg, "H1P PERNR(s)": ", ".join(pern),
                     "H1P PERNR used": pernr, "H1P company code": h_cc, "H1P EE group": h_eeg,
                     "H1P controlling area": h_kokrs, "Result (first break)": res,
                     "Account number (masked)": detail, "E1P IT0009 sub 2 vs H1P": e_res})
    out = pd.DataFrame(rows).sort_values(["Requirement group", "Result (first break)", "PC company code"])

    # ---------------- summary
    main_ = out[out["Requirement group"] == "Main – other EE groups"]
    by = (out.groupby(["Result (first break)", "Requirement group"]).size().unstack(fill_value=0)
          .reset_index())
    pop = pd.DataFrame([
        ("Run date", f"{TODAY:%d.%m.%Y}"),
        ("PC export", f_pc.name),
        ("PC persons / person + company code rows", f"{out['PC Person Id'].nunique():,} / {len(out):,}"),
        ("Population – main", f"{len(main_):,} rows (EE groups other than 1, 2, 9; H1P controlling area not SLB8)"),
        ("Population – known (EE group 1/2)", int((out['Requirement group'] == 'Known – EE group 1 / 2').sum())),
        ("Population – excluded (EE group 9 / SLB8)", int(out['Requirement group'].str.startswith('Excluded').sum())),
        ("Out of scope – company code not in H1P", int(out['Requirement group'].str.startswith('Out of scope').sum())),
        ("Match key", "PC worker ID = H1P PERNR, or PC worker ID = H1P GIN (PA0709) – both occur in PC; "
                      "if a person has no worker ID, PC Person Id = H1P PA0709 GIN is tried. Neither: result 1x."),
        ("Bank compared", f"PC Standard Pay Type = {EXPENSE_PAY_TYPE}, record valid today, vs H1P IT0009 subtype "
                          f"{H1P_SUBTY} valid today. Fields: account number, bank key (PC Routing Number or Bank "
                          f"external code), IBAN, bank country, payee. Values never shown – only same / differs."),
        ("Counting rule", "Each row is counted once, at the FIRST break (1 → 7). Results 1–2 are replication "
                          "(People Connect → H1P), not vendor issues."),
        ("Files used", ", ".join(p.name for p in (f_pc, f709, f1, f9, f1e, f9e) if p)),
    ], columns=["Item", "Value"])

    # ---------------- v3 diagnostics: facts behind the two big results (codes / shapes only, no personal data)
    diag = []
    r3 = main_[main_["Result (first break)"].str.match(r"^3n? ")]
    if len(r3):
        ok_ids = set(out.loc[~out["Result (first break)"].str.match(r"^(1|1x|2|3|3n) "), "PC Person Id"])
        diag.append(("Result 3: rows whose person ALSO has a matching PC row (other company code = history / "
                     "second employment in PC)", int(r3["PC Person Id"].isin(ok_ids).sum())))
        diag.append(("Result 3: rows whose person has NO matching PC row", int((~r3["PC Person Id"].isin(ok_ids)).sum())))
        hist = {}
        for p_, c_ in zip(p1[c1p].map(V.norm_pernr), p1[c1b].astype(str).str.strip().str.upper()):
            hist.setdefault(p_, set()).add(c_)
        had = sum(1 for cc, pp in zip(r3["PC company code"], r3["H1P PERNR(s)"])
                  if any(cc.upper() in hist.get(x.strip(), ()) for x in pp.split(",")))
        diag.append(("Result 3: PC company code found in the person's H1P PA0001 history (any date in the file)", had))
        for k, v in (r3["PC company code"] + " → " + r3["H1P company code"]).value_counts().head(15).items():
            diag.append((f"   Result 3 pair (PC → H1P company code): {k}", int(v)))
    r1 = main_[main_["Result (first break)"].str.startswith("1 ")]
    if len(r1):
        ids1 = set(r1["PC Person Id"])
        w1 = pc.loc[pc["GIN"].isin(ids1) & (pc["W"] != ""), "W"]
        gins = set(g["GIN"])
        diag.append(("Result 1: worker IDs on these rows / of which an H1P GIN (PA0709) instead of a PERNR",
                     f"{w1.nunique():,} / {len(set(w1) & gins):,}"))
        shape = w1.drop_duplicates().map(lambda x: f"{len(x)} digits, starts {x[:1]}")
        for k, v in shape.value_counts().head(8).items():
            diag.append((f"   Result 1 worker ID shape: {k}", int(v)))
        for k, v in r1["PC company code"].value_counts().head(10).items():
            diag.append((f"   Result 1 PC company code: {k}", int(v)))
    print("\nDiagnostics (MAIN group):")
    for k, v in diag:
        print(f"   {k:<105} {v}")
    # v4: the chain PC -> H1P -> E1P in one filterable sheet + stage counts
    chain_cols = ["Where it differs", "Result (first break)", "H1P vs E1P", "Requirement group", "PC Person Id",
                  "H1P PERNR used", "PC company code", "H1P company code", "E1P company code", "PC EE group",
                  "H1P EE group", "H1P controlling area", "E1P IT0009 sub 2 vs H1P", "Account number (masked)",
                  "Matched via", "H1P PERNR(s)", "H1P GIN"]
    chain = out[chain_cols].rename(columns={"Result (first break)": "PC vs H1P",
                                            "E1P IT0009 sub 2 vs H1P": "Bank H1P vs E1P (IT0009 sub 2)"})
    order = ["PC → H1P differs", "H1P company code NONL (to confirm)", "H1P → E1P differs", "PC has no expense bank (rest agrees)",
             "All agree (PC = H1P = E1P)", "Not assessed (out of scope / can't be linked)"]
    chain = chain.assign(_o=chain["Where it differs"].map({k: i for i, k in enumerate(order)})) \
                 .sort_values(["_o", "Requirement group", "PC vs H1P", "PC company code"]).drop(columns="_o")
    stages = (main_["Where it differs"].value_counts().reindex(order, fill_value=0).reset_index())
    stages.columns = ["Where it differs (MAIN group)", "Rows"]
    about = pd.DataFrame([
        ("Data sources", "People Connect (PC) export → H1P extracts (PA0709, PA0001, PA0009) → E1P extracts "
                         "(PA0001, PA0009). PC is the source system; H1P is fed from PC (BIB); E1P from H1P (ALE)."),
        ("What is compared", "PC → H1P: person found, company code, EE group, expense bank (PC EXPENSES = IT0009 "
                             "subtype 2). H1P → E1P: person found, company code, IT0009 subtype 2."),
        ("How to use", "Sheet 'PC → H1P → E1P': filter 'Where it differs' for the step, then the column 'PC vs H1P' "
                       "or 'H1P vs E1P' for the detail. Account numbers are masked."),
    ], columns=["About this comparison", ""])
    print("\nWhere the chain differs – MAIN group:")
    print(stages.to_string(index=False))
    # v5: one detail sheet (the chain); FULL = every row, LIGHT = only rows that differ (to share)
    chain_full = chain
    for light in [m for m, on in ((False, "--light-only" not in sys.argv), (True, "--full-only" not in sys.argv)) if on]:
        chain = chain_full[chain_full["Where it differs"].isin(["PC → H1P differs", "H1P → E1P differs"])] \
            if light else chain_full
        about_ = about if not light else pd.concat([about, pd.DataFrame([("LIGHT VERSION", "Only rows where PC → H1P "
            "or H1P → E1P differs. NONL, no-bank-in-PC, all-agree and not-assessed rows are counted below but "
            "not listed – see the workbook without _LIGHT.")], columns=about.columns)], ignore_index=True)
        outf = folder / f"PC_vs_H1P_{TODAY:%Y%m%d}{'_LIGHT' if light else ''}.xlsx"
        with pd.ExcelWriter(outf, engine="openpyxl") as xw:
            about_.to_excel(xw, sheet_name="Summary", index=False)
            stages.to_excel(xw, sheet_name="Summary", index=False, startrow=len(about_) + 2)
            r0 = len(about_) + len(stages) + 5
            pop.to_excel(xw, sheet_name="Summary", index=False, startrow=r0)
            by.to_excel(xw, sheet_name="Summary", index=False, startrow=r0 + len(pop) + 3)
            if diag:
                pd.DataFrame(diag, columns=["Diagnostic (main group)", "Value"]).to_excel(
                    xw, sheet_name="Summary", index=False, startrow=r0 + len(pop) + len(by) + 7)
            chain.to_excel(xw, sheet_name="PC → H1P → E1P", index=False)
            legend = pd.DataFrame([
                ("0 Company code not in H1P", "The PC company code has no employees in H1P today – it is run in another "
                                              "HR system. Out of scope for this comparison."),
                ("1 Not in H1P", "The person's PC worker ID is not a PERNR in H1P. Replication (BIB) – fix in the "
                                 "People Connect → H1P integration, not a vendor issue."),
                ("1x Can't be linked", "No worker ID on any of the person's PC rows (rows without payment info carry none) "
                                       "and the PC Person Id is not an H1P GIN, so they can't be matched from this export. "
                                       "Not a finding – needs a PC export with the worker / user ID on every row."),
                ("2 No current H1P assignment", "PERNR exists but no PA0001 record valid today (hire / transfer not "
                                                "replicated yet, or ended in H1P)."),
                ("3n H1P company code NONL", "The person's H1P PA0001 today has company code NONL while PC has a real "
                                             "company code. Shown separately because it is one pattern."),
                ("3 Company code differs", "None of the person's PERNRs has the PC company code in H1P PA0001 today "
                                           "(and H1P is not NONL)."),
                ("4 EE group differs", "PC Employee Group <> H1P PA0001-PERSG."),
                ("5 Expense bank in PC, not in H1P", f"PC has a {EXPENSE_PAY_TYPE} payment record, H1P has no IT0009 "
                                                      f"subtype {H1P_SUBTY} valid today – no vendor will be created (6b)."),
                ("6 Expense bank differs", "Listed fields differ between PC and H1P (masked). Usually a PC change not "
                                           "yet replicated."),
                ("7 No expense bank details in PC", "Source gap – the employee has no expense bank details in People "
                                                    "Connect, so H1P/E1P can't have them either."),
                ("OK Same", "PC and H1P agree on all compared fields."),
                ("E1P IT0009 sub 2 vs H1P", "Next step of the chain: does E1P's copy match H1P (HRMD_A replication)."),
            ], columns=["Result", "Meaning"])
            legend.to_excel(xw, sheet_name="Legend", index=False)
            for ws in xw.book.worksheets:
                ws.freeze_panes = "A2"
                if ws.title == "PC → H1P → E1P":
                    ws.auto_filter.ref = ws.dimensions
                for c in ws.columns:
                    ws.column_dimensions[c[0].column_letter].width = 28
            xw.book["Summary"].column_dimensions["B"].width = 110
            xw.book["Legend"].column_dimensions["B"].width = 110
        print(f"Saved: {outf.name}  ({len(chain):,} detail rows)")
    print("\nRequirement groups:")
    print(out["Requirement group"].value_counts().to_string())
    print("\nResult (first break) – MAIN group only (the numbers to report):")
    print(main_["Result (first break)"].value_counts().to_string())
    print("\nResult (first break) – all groups:")
    print(out["Result (first break)"].value_counts().to_string())
    print(f"\nDone: {folder}")


if __name__ == "__main__":
    main()
