"""
incident_checks.py – extra checks run by case_lookup.py after the lookup.

Every function whose name starts with 'check_' is called with:
    ids    – the IDs typed on the command line
    keys   – normalised keys searched (digits without zeros / EV prefix, GINs, related PERNRs)
    found  – {table label: DataFrame of matching rows}
    data   – {table label: full DataFrame}
    out    – print function (also writes to the case_*.txt file)
Add a new function for a new incident type; keep the old ones – they are reusable.
"""
import re

ID_RX = re.compile(r"^(?:EV?)?0*(\d+)$")


def _col(df, *names):
    low = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in df.columns}
    for n in names:
        c = low.get(re.sub(r"[^a-z0-9]", "", n.lower()))
        if c is not None:
            return c
    return None


def _with_header(df):
    """read_table only finds a header it knows; for other tables (LFBK) use the first row."""
    if len(df) and list(df.columns[:2]) == ["col1", "col2"]:
        df = df.iloc[1:].copy().set_axis([str(c).strip() for c in df.iloc[0]], axis=1)
    # SAP exports can repeat a column heading: make every name unique so df[col] is one column
    seen, cols = {}, []
    for c in map(str, df.columns):
        seen[c] = seen.get(c, 0) + 1
        cols.append(c if seen[c] == 1 else f"{c} ({seen[c]})")
    return df.set_axis(cols, axis=1)


def check_vendor_vs_pernr(ids, keys, found, data, out, **_):
    """RFBIKR00 'Acct already exists' (FB104/FB125): is the vendor linked to the PERNR in LFB1?

    RPRAPA00 (S01) finds a vendor via LFB1-PERNR + company code; RFBIKR00 (S02) checks the vendor
    number. If a vendor EV<pernr> exists but no LFB1 row carries that PERNR, S01 writes a create
    and S02 aborts."""
    vendors = [i.upper() for i in ids if i.upper().startswith("E")]
    # PERNRs: plain numbers, or the digits of an EV<pernr> vendor (E + 8 digits is a running number, not a PERNR)
    pernrs = {ID_RX.match(i.upper()).group(1) for i in ids
              if ID_RX.match(i.upper()) and not (i.upper().startswith("E") and not i.upper().startswith("EV"))}
    lfb1 = [(n, df) for n, df in data.items() if "lfb1" in n.lower() and "e1p" in n.lower()]
    if not lfb1:
        out("   no E1P LFB1 extract in the folder")
        return
    for name, df in lfb1:
        cv, cb, cp = _col(df, "LIFNR", "Vendor"), _col(df, "BUKRS", "CoCd"), _col(df, "PERNR", "Personnel No.")
        if not (cv and cp):
            out(f"   {name}: vendor / PERNR column not found")
            continue
        for v in vendors:
            rows = df[df[cv].astype(str).str.strip().str.upper() == v]
            if rows.empty:
                out(f"   {v}: NOT in {name}. This extract only holds vendors with LFB1-PERNR filled, so "
                    f"{v} either has no company code data or no PERNR in LFB1 (as of the extract date) – "
                    f"RPRAPA00 cannot find it via the PERNR. Confirm in SE16 LFB1 / CDHDR.")
            for _, r in rows.iterrows():
                p = ID_RX.match(str(r[cp]).strip().upper())
                p = p.group(1) if p else ""
                if v.startswith("EV"):
                    exp = ID_RX.match(v).group(1) if ID_RX.match(v) else ""
                    ok = "matches the vendor number" if p == exp else f"DIFFERS from the vendor number ({exp})"
                else:
                    ok = "old E-numbered vendor – number is not a PERNR"
                out(f"   {v} / {r[cb] if cb else '?'}: LFB1-PERNR = {p or '(empty)'} – {ok}")
        for p in pernrs:
            rows = df[df[cp].astype(str).str.strip().str.lstrip("0") == p]
            if not rows.empty and cv:
                lst = ", ".join(f"{a} ({b})" for a, b in zip(rows[cv], rows[cb] if cb else ["?"] * len(rows)))
                out(f"   PERNR {p}: vendors found via LFB1-PERNR (what RPRAPA00 sees): {lst}")
            else:
                out(f"   PERNR {p}: no vendor carries this PERNR in {name} – RPRAPA00 would CREATE a new one")


def check_vendor_in_lfb1_but_recreated(ids, keys, found, data, out, **_):
    """Vendor exists in LFB1, yet RPRAPA00 keeps writing a create (stuck in SM35 every run).

    Per vendor / PERNR: LFB1 company code, PERNR, created on/by, deletion flag and block, and the
    E1P HR company code (PA0001) – then names the likely cause."""
    pernrs = set()
    for i in ids:
        m = ID_RX.match(i.upper())
        if m and not (i.upper().startswith("E") and not i.upper().startswith("EV")):
            pernrs.add(m.group(1))
    lfb1 = [(n, df) for n, df in data.items() if "lfb1" in n.lower() and "e1p" in n.lower()]
    pa1 = [(n, df) for n, df in data.items() if "pa0001" in n.lower() and "e1p" in n.lower()]
    if not lfb1:
        out("   no E1P LFB1 extract in the folder")
        return
    name, df = lfb1[0]
    cv, cb, cp = _col(df, "LIFNR", "Vendor"), _col(df, "BUKRS", "CoCd"), _col(df, "PERNR", "Personnel No.")
    extra = [(lbl, _col(df, *alts)) for lbl, alts in (
        ("created", ("ERDAT", "Created on")), ("by", ("ERNAM", "Created by")),
        ("deletion flag", ("LOEVM", "Deletion flag")), ("posting block", ("SPERR", "Posting block")))]
    out(f"   source: {name}")
    for p in sorted(pernrs):
        v = f"EV{p}"
        out(f"   PERNR {p} / vendor {v}:")
        by_v = df[df[cv].astype(str).str.strip().str.upper() == v] if cv else df.iloc[0:0]
        by_p = df[df[cp].astype(str).str.strip().str.lstrip("0") == p] if cp else df.iloc[0:0]
        hr_cc = set()
        for n2, d2 in pa1:
            cp2, cb2 = _col(d2, "PERNR", "Personnel No.", "PersNo", "PersNo."), _col(d2, "BUKRS", "CoCd", "Company Code")
            ce2 = _col(d2, "ENDDA", "End Date")
            if cp2 and cb2:
                r2 = d2[d2[cp2].astype(str).str.strip().str.lstrip("0") == p]
                if ce2 is not None and not r2.empty:
                    cur = r2[r2[ce2].astype(str).str.contains("9999")]
                    r2 = cur if not cur.empty else r2
                hr_cc |= {str(x).strip() for x in r2[cb2] if str(x).strip()}
        out(f"      E1P HR company code (PA0001): {', '.join(sorted(hr_cc)) or 'not found in extract'}")
        if by_v.empty:
            out(f"      {v} NOT in {name} (extract only holds LFB1 rows with PERNR filled → vendor may exist "
                f"with PERNR empty: cause 1 – check SE16 LFB1 LIFNR={v})")
        for _, r in by_v.iterrows():
            info = ", ".join(f"{lbl} {str(r[c]).strip() or '–'}" for lbl, c in extra if c)
            lp = ID_RX.match(str(r[cp]).strip().upper()) if cp else None
            lp = lp.group(1) if lp else ""
            cc = str(r[cb]).strip() if cb else "?"
            out(f"      LFB1 {v} / {cc}: PERNR {lp or '(empty)'}; {info}")
            causes = []
            if lp != p:
                causes.append("cause 1/2: LFB1-PERNR empty or different – RPRAPA00 cannot link it")
            if hr_cc and cc not in hr_cc:
                causes.append(f"cause 3/6: vendor in {cc} but HR company code is {', '.join(sorted(hr_cc))}")
            for lbl, c in extra[2:]:
                if c and str(r[c]).strip():
                    causes.append(f"cause 4: {lbl} set")
            out("      → " + ("; ".join(causes) if causes else
                             "linked correctly in this company code – RPRAPA00 should skip it; "
                             "check created date (cause 5) and the SM35 log"))
        others = by_p[by_p[cv].astype(str).str.strip().str.upper() != v] if cv else by_p
        if not others.empty:
            out("      other vendors with this PERNR (cause 7): " +
                ", ".join(f"{a} ({b})" for a, b in zip(others[cv], others[cb] if cb else ["?"] * len(others))))


def check_bank_reference(ids, keys, found, data, out, **_):
    """'Missing reference field in FK03': compare the bank reference (IT0009 Reference / PA0009-BKREF)
    in HR with the vendor's bank details (LFBK-BKREF), plus the bank keys, for the PERNR / EV vendor.
    Needs PA0009 extracts that include the Reference (BKREF) column, and an E1P LFBK extract."""
    pernrs, vendors = set(), set()
    for i in ids:
        u = i.upper()
        m = ID_RX.match(u)
        if not m:
            continue
        if u.startswith("EV") or not u.startswith("E"):
            pernrs.add(m.group(1))
        if u.startswith("E"):
            vendors.add(u)
    vendors |= {f"EV{p}" for p in pernrs}

    def ref_col(df):
        return _col(df, "BKREF", "Reference", "Reference details", "Ref. details", "Reference Details for Bank Details")

    # HR side: every PA0009 extract (E1P and H1P), subtype 2
    pa9 = [(n, df) for n, df in data.items() if "0009" in n]
    if not pa9:
        out("   no PA0009 extract in the folder")
    for name, df in pa9:
        df = _with_header(df)
        cp = _col(df, "PERNR", "Personnel No.", "PersNo", "PersNo.", "Pers.No.")
        cs = _col(df, "SUBTY", "STy.", "Subtype", "STy")
        cr = ref_col(df)
        cb = _col(df, "BANKL", "Bank Key", "Bank Keys")
        ca = _col(df, "BANKN", "Bank Account", "Bank Account Number")
        ce = _col(df, "ENDDA", "End Date")
        if not cp:
            out(f"   {name}: PERNR column not found")
            continue
        if not cr:
            out(f"   {name}: NO Reference/BKREF column in this extract - re-pull PA0009 with field BKREF to check it")
        for p in sorted(pernrs):
            rows = df[df[cp].astype(str).str.strip().str.lstrip("0") == p]
            if cs is not None:
                rows = rows[rows[cs].astype(str).str.strip().isin(["2", "02"])]
            if rows.empty:
                out(f"   {name}: PERNR {p} has no IT0009 subtype 2 row")
                continue
            for _, r in rows.iterrows():
                ref = str(r[cr]).strip() if cr else "(column not extracted)"
                out(f"   {name}: PERNR {p} sub 2"
                    + (f", valid to {str(r[ce]).strip()}" if ce else "")
                    + (f", bank key {str(r[cb]).strip()}" if cb else "")
                    + (f", account {_mask(r[ca])}" if ca else "")
                    + f", Reference (BKREF) = {ref or '(empty)'}")

    # Vendor side: LFBK
    lfbk = [(n, df) for n, df in data.items() if "lfbk" in n.lower()]
    if not lfbk:
        out("   no LFBK extract in the folder - pull SE16 LFBK (LIFNR = the vendor) incl. BANKS, BANKL, BANKN, BKREF")
    for name, df in lfbk:
        df = _with_header(df)
        cv = _col(df, "LIFNR", "Vendor", "Supplier") or _vendor_col(df)
        cr = ref_col(df)
        cb = _col(df, "BANKL", "Bank Key", "Bank Keys")
        ca = _col(df, "BANKN", "Bank Account", "Bank Account Number")
        if not cv:
            out(f"   {name}: vendor column not found")
            continue
        for v in sorted(vendors):
            rows = df[df[cv].astype(str).str.strip().str.upper() == v]
            if rows.empty:
                out(f"   {name}: {v} has no bank details row")
            for _, r in rows.iterrows():
                ref = str(r[cr]).strip() if cr else "(column not extracted)"
                out(f"   {name}: {v}"
                    + (f", bank key {str(r[cb]).strip()}" if cb else "")
                    + (f", account {_mask(r[ca])}" if ca else "")
                    + f", Reference (BKREF) = {ref or '(empty)'}")
    out("   Read: HR filled + vendor empty -> lost between HR and the vendor (mapping / change run);"
        " both empty -> missing at source (IT0009 / SuccessFactors). Compare bank key/account too: a"
        " mismatch means the vendor's bank row is not the IT0009 one.")


# ---------------------------------------------------------------- PRB0069474: masked comparisons
_VEND_RX = re.compile(r"^EV?\d{6,10}$")


def _mask(v):
    s = re.sub(r"\s", "", str(v))
    return ("…" + s[-4:]) if len(s) > 4 else (s or "(empty)")


def _vendor_col(df):
    """Column whose values look like vendor numbers (E… / EV…), found by content, not by header."""
    best, hits = None, 0
    for c in df.columns:
        n = df[c].astype(str).str.strip().str.upper().str.match(_VEND_RX).sum()
        if n > hits:
            best, hits = c, n
    return best


_GIN_CACHE = {}


def _gin_map(data):
    """PERNR -> GIN from every PA0709 extract (computed once per run)."""
    key = tuple(sorted((n, len(df)) for n, df in data.items() if "0709" in n))
    if key in _GIN_CACHE:
        return _GIN_CACHE[key]
    m = {}
    for n, df in data.items():
        if "0709" not in n:
            continue
        df = _with_header(df)
        cp = _col(df, "PERNR", "PersNo", "PersNo.", "Pers.No.", "Personnel No.")
        cg = _col(df, "Person ID", "PERSONID_EXT", "PERSONID", "GIN")
        if cp and cg:
            for p, g in zip(df[cp], df[cg]):
                p, g = str(p).strip().lstrip("0"), str(g).strip().lstrip("0")
                if p and g:
                    m[p] = g
    _GIN_CACHE[key] = m
    return m


def check_bank_match_masked(ids, keys, found, data, out, **_):
    """Per person (GIN): current IT0009 sub 2 bank vs each vendor's LFBK bank. Prints masked
    accounts (last 4) and MATCH / DIFFERENT only; account holder shown only as 'SAFE key
    BD000000C2LI present' yes/no (no names)."""
    gin_of = _gin_map(data)
    want = set()
    for i in ids:
        u = i.upper()
        m = ID_RX.match(u)
        if not m:
            continue
        if u.startswith("EV"):
            want.add(gin_of.get(m.group(1), "?" + m.group(1)))
        elif u.startswith("E"):
            want.add(m.group(1).lstrip("0"))
        else:
            want.add(gin_of.get(m.group(1), "?" + m.group(1)))
    # HR side: latest IT0009 sub 2 per PERNR
    hr = {}
    for n, df in data.items():
        if "pa0009" not in n.lower():
            continue
        df = _with_header(df)
        cp = _col(df, "PERNR", "PersNo", "PersNo.", "Pers.No.", "Personnel No.")
        cs = _col(df, "SUBTY", "STy.", "Subtype", "STy")
        ca = _col(df, "BANKN", "Bank Account", "Bank Account Number")
        ce = _col(df, "ENDDA", "End Date")
        if not (cp and ca):
            continue
        for _, r in df.iterrows():
            if cs is not None and str(r[cs]).strip() not in ("2", "02"):
                continue
            if ce is not None and "9999" not in str(r[ce]):
                continue
            p = str(r[cp]).strip().lstrip("0")
            hr.setdefault(gin_of.get(p, "?" + p), set()).add((p, re.sub(r"\s", "", str(r[ca])).lstrip("0")))
    # vendor side
    lf = [(n, _with_header(df)) for n, df in data.items() if "lfbk" in n.lower()]
    if not lf:
        out("   no LFBK extract in the folder")
        return
    name, df = lf[0]
    cv = _vendor_col(df)
    ca = _col(df, "BANKN", "Bank Account", "Bank Account Number", "Bank acct", "Account")
    ch = _col(df, "KOINH", "Account Holder", "Account holder", "Acct holder")
    if not cv or not ca:
        out(f"   {name}: columns found -> vendor: {cv or 'NOT FOUND'}, account: {ca or 'NOT FOUND'}; "
            f"headers present: {', '.join(map(str, df.columns))[:300]}")
        return
    vend = {}
    for _, r in df.iterrows():
        v = str(r[cv]).strip().upper()
        if not _VEND_RX.match(v):
            continue
        g = v[1:].lstrip("0") if not v.startswith("EV") else gin_of.get(v[2:].lstrip("0"), "?" + v[2:])
        holder = str(r[ch]).strip().upper() if ch else ""
        vend.setdefault(g, []).append((v, re.sub(r"\s", "", str(r[ca])).lstrip("0"), "BD000000C2LI" in holder))
    out(f"   source: {name} (vendor column found by content: '{cv}')")
    for g in sorted(want):
        accts = hr.get(g, set())
        out(f"   GIN {g}: current IT0009 sub 2 -> " +
            (", ".join(f"PERNR {p} acct {_mask(a)}" for p, a in sorted(accts)) or "none in extract"))
        hr_set = {a for _, a in accts}
        rows = vend.get(g, [])
        if not rows:
            out("      no LFBK row for this person's vendors")
        for v, a, safe in rows:
            verdict = "MATCH" if a in hr_set else "DIFFERENT"
            out(f"      {v}: acct {_mask(a)} -> {verdict} vs current HR bank"
                + (f"; SAFE key BD000000C2LI in account holder: {'yes' if safe else 'no'}" if ch else ""))


def check_payments_by_vendor(ids, keys, found, data, out, **_):
    """BSAK / BSIK: which vendor actually gets paid. Counts, last posting date and payment
    methods per vendor + company code only (no amounts, no texts)."""
    tabs = [(n, _with_header(df)) for n, df in data.items() if re.search(r"bsak|bsik", n, re.I)]
    if not tabs:
        out("   no BSAK / BSIK extract in the folder")
        return
    for name, df in tabs:
        cv = _vendor_col(df)
        cb = _col(df, "BUKRS", "CoCd", "Company Code")
        cd = _col(df, "BUDAT", "Posting Date", "Pstng Date")
        cz = _col(df, "ZLSCH", "Pmt Meth.", "Payment Method", "PM", "Pmt meth")
        ct = _col(df, "BLART", "Doc. Type", "Document Type", "Type")
        if not cv:
            out(f"   {name}: no vendor column found by content")
            continue
        out(f"   {name}:")
        sub = df[df[cv].astype(str).str.strip().str.upper().str.match(_VEND_RX)]
        grp = [cv] + ([cb] if cb else [])
        for keyv, g in sub.groupby(grp):
            keyv = keyv if isinstance(keyv, tuple) else (keyv,)
            last = max((str(x) for x in g[cd]), default="") if cd else ""
            meth = ",".join(sorted({str(x).strip() for x in g[cz] if str(x).strip()})) if cz else "?"
            types = ",".join(sorted({str(x).strip() for x in g[ct] if str(x).strip()})) if ct else "?"
            out(f"      {' / '.join(map(str, keyv))}: {len(g)} items, last posting {last or '?'}, "
                f"payment methods {meth or '-'}, doc types {types}")


def check_vendor_changes(ids, keys, found, data, out, **_):
    """CDHDR + CDPOS (object KRED): per vendor, each change with date, who (BATCH-HR / other user),
    tcode and the fields touched. Values are not printed, except: account numbers masked, and for the
    account holder only whether the SAFE key BD000000C2LI is in the old / new value."""
    hdrs = [(n, _with_header(df)) for n, df in data.items() if "cdhdr" in n.lower()]
    poss = [(n, _with_header(df)) for n, df in data.items() if "cdpos" in n.lower()]
    if not hdrs:
        out("   no CDHDR extract in the folder")
        return
    vendors = {i.upper() for i in ids if _VEND_RX.match(i.upper())}
    hn, h = hdrs[0]
    cobj = _vendor_col(h)
    cnr = _col(h, "CHANGENR", "Document Number", "Doc.number", "Change doc.", "Doc. No.")
    cus = _col(h, "USERNAME", "User", "User Name", "Changed by")
    cdt = _col(h, "UDATE", "Date", "Changed On")
    ctm = _col(h, "UTIME", "Time")
    ctc = _col(h, "TCODE", "Transaction Code", "Tcode")
    if not (cobj and cnr):
        out(f"   {hn}: vendor / change number column not found; headers: {', '.join(map(str, h.columns))[:300]}")
        return
    fields = {}
    if poss:
        pn, p = poss[0]
        pnr = _col(p, "CHANGENR", "Document Number", "Doc.number", "Change doc.", "Doc. No.")
        ptab = _col(p, "TABNAME", "Table Name", "Table")
        pfld = _col(p, "FNAME", "Field Name", "Field")
        pind = _col(p, "CHNGIND", "Change Indicator", "Chng.ind.", "Ind.")
        pold = _col(p, "VALUE_OLD", "Old value", "Old Value")
        pnew = _col(p, "VALUE_NEW", "New value", "New Value")
        if pnr:
            for _, r in p.iterrows():
                f = str(r[pfld]).strip() if pfld else "?"
                t = str(r[ptab]).strip() if ptab else "?"
                ind = str(r[pind]).strip() if pind else ""
                note = ""
                if f.upper() == "KOINH":
                    o = "SAFE key" if pold and "BD000000C2LI" in str(r[pold]).upper() else "other/empty"
                    nw = "SAFE key" if pnew and "BD000000C2LI" in str(r[pnew]).upper() else "other/empty"
                    note = f" [{o} -> {nw}]"
                elif f.upper() in ("BANKN", "IBAN"):
                    note = f" [{_mask(r[pold]) if pold else '?'} -> {_mask(r[pnew]) if pnew else '?'}]"
                elif f.upper() == "PERNR":
                    note = f" [{str(r[pold]).strip() if pold else '?'} -> {str(r[pnew]).strip() if pnew else '?'}]"
                fields.setdefault(str(r[pnr]).strip(), []).append(f"{t}-{f}{'(' + ind + ')' if ind else ''}{note}")
    else:
        out("   no CDPOS extract - only headers shown")
    sub = h[h[cobj].astype(str).str.strip().str.upper().isin(vendors)] if vendors else h
    for v, g in sub.groupby(cobj):
        out(f"   {str(v).strip()}: {len(g)} change document(s)")
        rows = sorted(g.itertuples(index=False), key=lambda r: (str(getattr(r, '_' + str(list(g.columns).index(cdt))) if False else ''),))
        for _, r in g.iterrows():
            u = str(r[cus]).strip() if cus else "?"
            who = "BATCH-HR" if u.upper() == "BATCH-HR" else ("FF id" if u.upper().startswith("FF_") else "user")
            f = fields.get(str(r[cnr]).strip(), [])
            out(f"      {str(r[cdt]).strip() if cdt else '?'} {str(r[ctm]).strip() if ctm else ''}  {who:8} "
                f"{str(r[ctc]).strip() if ctc else ''}: " + (", ".join(f[:8]) + (f" … +{len(f) - 8}" if len(f) > 8 else "") if f else "(no CDPOS rows)"))


# ---------------------------------------------------------------- robust raw loader for SAP list exports
CDHDR_POS = ["OBJECTCLAS", "OBJECTID", "CHANGENR", "USERNAME", "UDATE", "UTIME", "TCODE",
             "PLANCHNGNR", "ACT_CHNGNO", "WAS_PLANND", "CHANGE_IND", "LANGU", "VERSION"]
CDPOS_POS = ["OBJECTCLAS", "OBJECTID", "CHANGENR", "TABNAME", "TABKEY", "FNAME", "CHNGIND",
             "TEXT_CASE", "UNIT_OLD", "UNIT_NEW", "CUKY_OLD", "CUKY_NEW", "VALUE_NEW", "VALUE_OLD"]
LFBK_AFTER_VENDOR = ["BANKS", "BANKL", "BANKN", "BKONT", "BVTYP", "XEZER", "BKREF", "KOINH"]
_VCELL = re.compile(r"^EV?\d{6,10}$")


def _raw_rows(folder, pattern):
    """All files in folder whose name matches pattern -> list of (name, rows); rows = list of cell lists.
    Handles tab and '|' (list display) exports, UTF-16 / cp1252."""
    import pathlib, sys as _sys
    res = []
    if folder is None and len(_sys.argv) > 1:          # fallback: case_lookup.py <folder> ...
        cand = pathlib.Path(_sys.argv[1]).expanduser()
        folder = cand if cand.is_dir() else None
    if folder is None:
        return res
    for f in sorted(pathlib.Path(folder).iterdir()):
        if not f.is_file() or not re.search(pattern, f.name, re.I) or f.suffix.lower() in (".xlsx", ".xls"):
            continue
        b = f.read_bytes()
        if b[:2] in (b"\xff\xfe", b"\xfe\xff") or b[:200].count(b"\x00") > 20:
            t = b.decode("utf-16", errors="replace")
        else:
            try:
                t = b.decode("utf-8-sig")
            except UnicodeDecodeError:
                t = b.decode("cp1252", errors="replace")
        rows = []
        for ln in t.splitlines():
            if not ln.strip() or set(ln.strip()) <= set("-|+ "):
                continue
            cells = ln.split("\t") if "\t" in ln else ln.split("|")
            rows.append([c.strip() for c in cells])
        res.append((f.name, rows))
    return res


def _header_and_data(rows):
    """Header = last row before the first data row (a row with a vendor number) that has >= 3
    non-numeric labels; data = rows that contain a vendor number."""
    first = next((i for i, r in enumerate(rows) if any(_VCELL.match(c.upper()) for c in r)), None)
    if first is None:
        return None, []
    hdr = None
    for r in reversed(rows[:first]):
        labels = [c for c in r if c and not re.fullmatch(r"[\d./:, -]+", c)]
        if len(labels) >= 3:
            hdr = r
            break
    data = [r for r in rows[first:] if any(_VCELL.match(c.upper()) for c in r)]
    return hdr, data


def _find(hdr, *names):
    if not hdr:
        return None
    low = [re.sub(r"[^a-z0-9]", "", h.lower()) for h in hdr]
    for n in names:
        k = re.sub(r"[^a-z0-9]", "", n.lower())
        if k in low:
            return low.index(k)
    return None


def _people(ids, gin_of):
    """GINs and PERNRs of the people behind the IDs (E+GIN vendors, EV+PERNR vendors, PERNRs)."""
    gins = set()
    for i in ids:
        u = i.upper(); m = ID_RX.match(u)
        if not m:
            continue
        if u.startswith("E") and not u.startswith("EV"):
            gins.add(m.group(1).lstrip("0"))
        else:
            gins.add(gin_of.get(m.group(1).lstrip("0"), "?" + m.group(1).lstrip("0")))
    pernrs = {p for p, g in gin_of.items() if g in gins} | {g[1:] for g in gins if g.startswith("?")}
    return gins, pernrs


def _only(df, col, pernrs):
    return df[df[col].astype(str).str.strip().str.lstrip("0").isin(pernrs)]


def check_bank_match_masked(ids, keys, found, data, out, folder=None, **_):   # replaces the earlier version
    gin_of = _gin_map(data)
    _, pset = _people(ids, gin_of)
    hr = {}
    for n, df in data.items():
        if "pa0009" not in n.lower():
            continue
        df = _with_header(df)
        cp = _col(df, "PERNR", "PersNo", "PersNo.", "Pers.No.", "Personnel No.")
        cs = _col(df, "SUBTY", "STy.", "Subtype", "STy")
        ca = _col(df, "BANKN", "Bank Account", "Bank Account Number")
        ce = _col(df, "ENDDA", "End Date")
        if not (cp and ca):
            continue
        for _, r in _only(df, cp, pset).iterrows():
            if cs is not None and str(r[cs]).strip() not in ("2", "02"):
                continue
            if ce is not None and "9999" not in str(r[ce]):
                continue
            p = str(r[cp]).strip().lstrip("0")
            hr.setdefault(gin_of.get(p, "?" + p), set()).add((p, re.sub(r"\s", "", str(r[ca])).lstrip("0")))
    files = _raw_rows(folder, r"lfbk")
    if not files:
        out("   no LFBK extract found (or folder not passed)")
        return
    name, rows = files[0]
    hdr, rowsd = _header_and_data(rows)
    if not rowsd:
        out(f"   {name}: no vendor numbers found in the file")
        return
    vi = next(i for i, c in enumerate(rowsd[0]) if _VCELL.match(c.upper()))
    ai = _find(hdr, "BANKN", "Bank Account", "Bank Account Number", "Bank acct")
    hi = _find(hdr, "KOINH", "Account Holder", "Account holder", "Acct holder", "Acct Holder")
    how = "by header"
    if ai is None:
        ai, hi, how = vi + 3, vi + 8, "by standard LFBK field order (header not recognised)"
    out(f"   source: {name}; account/holder columns {how}" +
        (f"; header labels: {', '.join(c for c in hdr if c)[:200]}" if how != "by header" and hdr else ""))
    vend = {}
    for r in rowsd:
        v = r[vi].upper()
        a = re.sub(r"\s", "", r[ai]).lstrip("0") if ai < len(r) else ""
        h = " ".join(c.upper() for c in r)          # SAFE key searched in the whole row
        g = v[1:].lstrip("0") if not v.startswith("EV") else gin_of.get(v[2:].lstrip("0"), "?" + v[2:])
        vend.setdefault(g, []).append((v, a, "BD000000C2LI" in h))
    want = set()
    for i in ids:
        u = i.upper(); m = ID_RX.match(u)
        if m:
            want.add(m.group(1).lstrip("0") if (u.startswith("E") and not u.startswith("EV")) else gin_of.get(m.group(1), "?" + m.group(1)))
    for g in sorted(want):
        accts = hr.get(g, set())
        out(f"   GIN {g}: current IT0009 sub 2 -> " +
            (", ".join(f"PERNR {p} acct {_mask(a)}" for p, a in sorted(accts)) or "none in extract"))
        hs = {a for _, a in accts}
        for v, a, safe in vend.get(g, []) or [("(no LFBK row)", "", False)]:
            if v.startswith("("):
                out("      no LFBK row for this person's vendors"); continue
            out(f"      {v}: acct {_mask(a)} -> {'MATCH' if a in hs else 'DIFFERENT'} vs current HR bank; "
                f"SAFE key BD000000C2LI on the bank row: {'yes' if safe else 'no'}")


def check_payments_by_vendor(ids, keys, found, data, out, folder=None, **_):   # replaces the earlier version
    files = _raw_rows(folder, r"bsak|bsik")
    if not files:
        out("   no BSAK / BSIK extract found")
        return
    for name, rows in files:
        hdr, rowsd = _header_and_data(rows)
        if not rowsd:
            out(f"   {name}: no vendor numbers found"); continue
        vi = next(i for i, c in enumerate(rowsd[0]) if _VCELL.match(c.upper()))
        bi = _find(hdr, "BUKRS", "CoCd", "Company Code")
        di = _find(hdr, "BUDAT", "Posting Date", "Pstng Date", "Pstg Date", "Pst. Date", "PstngDate")
        zi = _find(hdr, "ZLSCH", "Payment Method", "Pmt Meth.", "Pmt Method", "Pymt Meth.", "PM", "Pmnt meth.")
        ti = _find(hdr, "BLART", "Doc. Type", "Document Type", "DocumentType", "Type", "Typ")
        out(f"   {name}:" + ("" if None not in (di, zi, ti) else
            f" (unrecognised columns -> header labels: {', '.join(c for c in (hdr or []) if c)[:300]})"))
        agg = {}
        for r in rowsd:
            k = (r[vi].upper(), r[bi] if bi is not None and bi < len(r) else "")
            a = agg.setdefault(k, {"n": 0, "dates": [], "m": set(), "t": set()})
            a["n"] += 1
            if di is not None and di < len(r) and r[di]:
                a["dates"].append(r[di])
            if zi is not None and zi < len(r) and r[zi]:
                a["m"].add(r[zi])
            if ti is not None and ti < len(r) and r[ti]:
                a["t"].add(r[ti])
        def key_date(d):
            m = re.match(r"(\d\d)[./](\d\d)[./](\d{4})", d)
            return (m.group(3), m.group(1), m.group(2)) if m else (d,)
        dre = re.compile(r"^(\d\d)[./](\d\d)[./](\d{4})$")
        rng = {}
        for r in rowsd:
            ds = [(m.group(3), m.group(1), m.group(2), c) for c in r for m in [dre.match(c)] if m]
            if ds:
                k = (r[vi].upper(), r[bi] if bi is not None and bi < len(r) else "")
                lo, hi_ = rng.get(k, (None, None))
                mn, mx = min(ds), max(ds)
                rng[k] = (mn if lo is None or mn < lo else lo, mx if hi_ is None or mx > hi_ else hi_)
        for (v, b), a in sorted(agg.items()):
            if a["dates"] == [] and (v, b) in rng:
                lo, hi_ = rng[(v, b)]
                a["dates"] = [hi_[3]]
                a["range"] = f" (dates in rows {lo[3]} – {hi_[3]})"
            last = max(a["dates"], key=key_date) if a["dates"] else "?"
            out(f"      {v}{' / ' + b if b else ''}: {a['n']} items, last date {last}{a.get('range', '')}, "
                f"payment methods {','.join(sorted(a['m'])) or '?'}, doc types {','.join(sorted(a['t'])) or '?'}")


def check_vendor_changes(ids, keys, found, data, out, folder=None, **_):   # replaces the earlier version
    hf = _raw_rows(folder, r"cdhdr")
    pf = _raw_rows(folder, r"cdpos")
    if not hf:
        out("   no CDHDR extract found"); return
    def table(rows, pos):
        if rows and rows[0] and rows[0][0].upper() == "KRED":          # no header line: standard field order
            return pos, rows
        hdr = next((r for r in rows if _find(r, "CHANGENR", "Document Number", "Doc.number") is not None), None)
        if hdr is None:
            return pos, [r for r in rows if r and r[0].upper() == "KRED"]
        names = []
        for h in hdr:
            k = re.sub(r"[^a-z0-9]", "", h.lower())
            names.append({"objectclass": "OBJECTCLAS", "objectclas": "OBJECTCLAS", "objectvalue": "OBJECTID",
                          "objectid": "OBJECTID", "documentnumber": "CHANGENR", "changenr": "CHANGENR",
                          "docnumber": "CHANGENR", "username": "USERNAME", "user": "USERNAME", "date": "UDATE",
                          "udate": "UDATE", "time": "UTIME", "utime": "UTIME", "transactioncode": "TCODE",
                          "tcode": "TCODE", "tablename": "TABNAME", "tabname": "TABNAME", "fieldname": "FNAME",
                          "fname": "FNAME", "changeindicator": "CHNGIND", "chngind": "CHNGIND",
                          "newvalue": "VALUE_NEW", "valuenew": "VALUE_NEW", "oldvalue": "VALUE_OLD",
                          "valueold": "VALUE_OLD"}.get(k, h))
        return names, [r for r in rows if r is not hdr and r and _VCELL.match((r[names.index('OBJECTID')] if 'OBJECTID' in names and names.index('OBJECTID') < len(r) else '').upper())]
    hn, hrows = table(hf[0][1], CDHDR_POS)
    get = lambda names, r, f: (r[names.index(f)] if f in names and names.index(f) < len(r) else "")
    fields = {}
    if pf:
        pn, prow = table(pf[0][1], CDPOS_POS)
        for r in prow:
            f = get(pn, r, "FNAME").upper(); t = get(pn, r, "TABNAME").upper(); ind = get(pn, r, "CHNGIND")
            o, nw = get(pn, r, "VALUE_OLD"), get(pn, r, "VALUE_NEW")
            note = ""
            if f == "KOINH":
                note = f" [{'SAFE key' if 'BD000000C2LI' in o.upper() else 'other/empty'} -> {'SAFE key' if 'BD000000C2LI' in nw.upper() else 'other/empty'}]"
            elif f in ("BANKN", "IBAN"):
                note = f" [{_mask(o)} -> {_mask(nw)}]"
            elif f == "PERNR":
                note = f" [{o or '(empty)'} -> {nw or '(empty)'}]"
            key = (get(pn, r, "OBJECTID").upper(), get(pn, r, "CHANGENR"))
            fields.setdefault(key, []).append(f"{t}-{f}({ind}){note}")
    else:
        out("   no CDPOS extract - change headers only")
    want = {i.upper() for i in ids if _VCELL.match(i.upper())}
    by_v = {}
    for r in hrows:
        v = get(hn, r, "OBJECTID").upper()
        if want and v not in want:
            continue
        by_v.setdefault(v, []).append(r)
    def dkey(r):
        d = get(hn, r, "UDATE"); m = re.match(r"(\d\d)[./](\d\d)[./](\d{4})", d)
        return ((m.group(3), m.group(1), m.group(2)) if m else (d,), get(hn, r, "UTIME"))
    for v in sorted(by_v):
        rs = sorted(by_v[v], key=dkey)
        out(f"   {v}: {len(rs)} change document(s)")
        for r in rs:
            u = get(hn, r, "USERNAME").upper()
            who = "BATCH-HR" if u == "BATCH-HR" else ("FF id" if u.startswith("FF_") else "user")
            fl = fields.get((v, get(hn, r, "CHANGENR")), [])
            out(f"      {get(hn, r, 'UDATE')} {get(hn, r, 'UTIME')}  {who:8} {get(hn, r, 'TCODE')}: " +
                (", ".join(fl[:8]) + (f" … +{len(fl) - 8}" if len(fl) > 8 else "") if fl else "(no CDPOS rows)"))
    missing = sorted(want - set(by_v))
    if missing:
        out(f"   no change documents in the extract for: {', '.join(missing)}")


def check_payee_vs_account_holder(ids, keys, found, data, out, folder=None, **_):
    """Is the vendor's Account Holder (LFBK-KOINH) the IT0009 Payee (PA0009-EMFTX)?
    Compares normalised text only and prints SAME / DIFFERENT / SAFE key - never the names.
    The payee is searched in the whole LFBK row, so the LFBK column order does not matter."""
    norm = lambda t: re.sub(r"[^A-Z0-9]", "", str(t).upper())
    gin_of = _gin_map(data)
    _, pset = _people(ids, gin_of)
    payee = {}                                   # GIN -> {PERNR: normalised payee}
    for n, df in data.items():
        if "pa0009" not in n.lower():
            continue
        df = _with_header(df)
        cp = _col(df, "PERNR", "PersNo", "PersNo.", "Pers.No.", "Personnel No.")
        cs = _col(df, "SUBTY", "STy.", "Subtype", "STy")
        ce = _col(df, "ENDDA", "End Date")
        cy = _col(df, "EMFTX", "Payee", "Payee Text", "Payee name")
        if not (cp and cy):
            out(f"   {n}: no Payee (EMFTX) column - re-pull PA0009 with EMFTX")
            continue
        for _, r in _only(df, cp, pset).iterrows():
            if cs is not None and str(r[cs]).strip() not in ("2", "02"):
                continue
            if ce is not None and "9999" not in str(r[ce]):
                continue
            p = str(r[cp]).strip().lstrip("0")
            payee.setdefault(gin_of.get(p, "?" + p), {})[p] = norm(r[cy])
    files = _raw_rows(folder, r"lfbk")
    if not files:
        out("   no LFBK extract found"); return
    _, rowsd = _header_and_data(files[0][1])
    want = {i.upper() for i in ids if _VCELL.match(i.upper())}
    for r in rowsd:
        vi = next(i for i, c in enumerate(r) if _VCELL.match(c.upper()))
        v = r[vi].upper()
        if want and v not in want:
            continue
        g = v[1:].lstrip("0") if not v.startswith("EV") else gin_of.get(v[2:].lstrip("0"), "?" + v[2:])
        cells = [norm(c) for c in r]
        safe = any("BD000000C2LI" in c for c in cells)
        res = []
        for p, py in sorted(payee.get(g, {}).items()):
            if not py:
                res.append(f"PERNR {p}: payee empty in IT0009")
            else:
                res.append(f"PERNR {p}: {'SAME' if py in cells else 'DIFFERENT'}")
        out(f"   {v}: account holder vs IT0009 payee -> " + ("; ".join(res) or "no current IT0009 sub 2")
            + ("  [bank row holds the SAFE key]" if safe else ""))
