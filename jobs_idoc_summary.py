#!/usr/bin/env python3
"""
Counts only (no employee data) from the E1P technical extracts:
  EDIDC*.tsv  – IDoc control records (HRMD_A): counts by status, month, sender
  *TBTCP*.tsv – Redwood job steps ZHUMD_E_RPRAPA00*: company codes with a vendor chain, steps, variants
  *WE02*.tsv  – WE02 IDoc list export: counts by status and by status text
  *APQI*.tsv  – batch input sessions: A/P_ACC_ / A/P_UPD_ per company code, status
Compares the company codes with jobs against the latest Vendor_Liveness_Check_*.xlsx (Coverage by CoCd), if present.

Run:  python3 jobs_idoc_summary.py ~/Documents/VendorData
Needs vendor_check_v17.py in the same folder as this script (re-uses its file reader).
"""
import re
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from vendor_check_v17 import read_table, nkey  # noqa: E402

STATUS_TEXT = {"50": "added", "51": "ERROR – not posted", "53": "posted OK", "56": "IDoc with errors added",
               "60": "syntax error", "62": "passed to application", "64": "READY – not yet processed",
               "65": "ALE error", "66": "waiting for predecessor", "68": "error – no further processing",
               "69": "edited", "70": "original of edited IDoc"}


def load(path, *needed):
    """read_table, then promote the first row that contains one of the needed headings (technical or text)."""
    df = read_table(path)
    want = {nkey(n) for n in needed}
    if not any(nkey(c) in want for c in df.columns):
        for i in range(min(40, len(df))):
            if any(nkey(v) in want for v in df.iloc[i]):
                df.columns = [str(v).strip() or f"col{j + 1}" for j, v in enumerate(df.iloc[i])]
                df = df.iloc[i + 1:].reset_index(drop=True)
                hdr = list(df.columns)
                df = df[~df.astype(str).apply(lambda r: [x.strip() for x in r] == hdr, axis=1)]
                break
    return df


def col(df, *names):
    keys = {nkey(c): c for c in df.columns}
    for n in names:
        if nkey(n) in keys:
            return keys[nkey(n)]
    return None


def newest(folder, pattern):
    hits = sorted((p for p in folder.iterdir() if re.search(pattern, p.name, re.I) and not p.name.startswith("~$")),
                  key=lambda p: p.stat().st_mtime, reverse=True)
    return hits[0] if hits else None


def main(folder: Path):
    out = []

    # ---------- EDIDC ----------
    f = newest(folder, r"edidc")
    if f:
        d = load(f, "STATUS", "MESTYP", "DOCNUM", "CREDAT")
        cs, cd, cm = col(d, "STATUS", "Status", "Stat"), col(d, "CREDAT", "Created on", "Created"), col(d, "MESTYP", "Message type")
        cdir, csnd = col(d, "DIRECT", "Direction", "Dir"), col(d, "SNDPRN", "Sender partner", "Partner number of sender")
        print(f"\nEDIDC ({f.name}): {len(d)} rows | columns: status={cs!r}, created={cd!r}, msg type={cm!r}, direction={cdir!r}, sender={csnd!r}")
        if cm:
            print("  message types:", d[cm].value_counts().to_dict())
        if cdir:
            print("  direction (1=out, 2=in):", d[cdir].value_counts().to_dict())
        if cs:
            st = d[cs].astype(str).str.strip().str.zfill(2)
            vc = st.value_counts()
            print("  by status:")
            for k, v in vc.items():
                print(f"    {k} {STATUS_TEXT.get(k, ''):28s} {v:8d}")
            out.append(("EDIDC by status", pd.DataFrame({"Status": vc.index, "Meaning": [STATUS_TEXT.get(k, "") for k in vc.index], "IDocs": vc.values})))
            if cd:
                month = d[cd].astype(str).str.extract(r"(\d{4})[.\-/]?(\d{2})")  # yyyymm or yyyy-mm
                alt = d[cd].astype(str).str.extract(r"(\d{2})[./](\d{2})[./](\d{4})")  # dd.mm.yyyy or mm/dd/yyyy
                m = month[0].fillna(alt[2]) + "-" + month[1].fillna(alt[0])
                pv = pd.crosstab(m.rename("Month (yyyy-xx)"), st.rename("Status"))
                print("  by month x status:\n" + pv.to_string())
                out.append(("EDIDC month x status", pv.reset_index()))
        if csnd:
            print("  senders:", d[csnd].value_counts().head(5).to_dict())

    # ---------- TBTCP ----------
    f = newest(folder, r"tbtcp")
    jobs_cocds = set()
    if f:
        t = load(f, "JOBNAME", "Job name", "PROGNAME")
        # make duplicate/blank column names unique (spool exports repeat headers)
        seen, cols = {}, []
        for c in t.columns:
            c = str(c).strip() or "col"
            n = seen.get(c, 0); seen[c] = n + 1
            cols.append(c if n == 0 else f"{c}.{n}")
        t.columns = cols
        cj, cv = col(t, "JOBNAME", "Job name", "Background Job Name"), col(t, "VARIANT", "Variant", "Variant name")
        cp = None
        for n in ("PROGNAME", "Rept Name", "Report", "Program", "Prog. name"):
            c = col(t, n)
            if c and t[c].astype(str).str.strip().replace("nan", "").ne("").mean() > 0.5:
                cp = c
                break
        cstep, cdate = col(t, "STEPCOUNT", "Step no."), col(t, "SDLDATE", "Schedule date")

        def by_values(rx):
            best, score = None, 0.0
            for c in t.columns:
                v = t[c].astype(str).str.strip()
                sc = v.str.match(rx).mean() if len(v) else 0
                if sc > score:
                    best, score = c, sc
            return best if score > 0.5 else None
        cj = cj or by_values(r"ZHUMD_")
        cv = cv or by_values(r"(EE|FL|A/P|EC|INC)[_ ]")
        print("  TBTCP columns in file:", list(t.columns))
        print(f"\nTBTCP ({f.name}): {len(t)} rows | columns: job={cj!r}, program={cp!r}, variant={cv!r}")
        if cj:
            jn = t[cj].astype(str).str.strip()
            parts = jn.str.extract(r"ZHUMD_E_(?:[A-Z0-9]+_)?(?P<chain>(?:EE|FL)_[A-Z]+)_(?P<cocd>[A-Z0-9]{2,4})_(?P<step>S\d+)$")
            t2 = pd.concat([t, parts], axis=1)
            jobs_cocds = set(parts["cocd"].dropna())
            print(f"  company codes with a vendor job chain: {len(jobs_cocds)}")
            print("  chain types:", parts["chain"].value_counts().to_dict())
            print("  job names not matching the pattern:", int(parts["cocd"].isna().sum()))
            g = (t2.dropna(subset=["cocd"])
                   .groupby(["cocd", "chain", "step"])
                   .agg(Runs=(cj, "size"),
                        Program=(cp, lambda x: ", ".join(sorted(set(map(str, x))))) if cp else (cj, "size"),
                        Variants=(cv, lambda x: ", ".join(sorted(set(map(str, x))))) if cv else (cj, "size"))
                   .reset_index().rename(columns={"cocd": "Company code", "chain": "Chain", "step": "Step"}))
            out.append(("Vendor job chains", g))
            us = t2[t2["cocd"].astype(str).str.startswith("US")] if "cocd" in t2 else t2.iloc[0:0]
            if len(us):
                print("  US job runs (for the US07 incident):")
                show = [c for c in (cj, cstep, cp, cv) if c]
                print(us[show].astype(str).value_counts().rename("Runs").reset_index().sort_values(show[0]).head(40).to_string(index=False))
            if cv:
                print("  variants (top 15):", t[cv].astype(str).value_counts().head(15).to_dict())
            if cp and cv:
                sub = t[t[cp].astype(str).str.upper().str.strip() == "RSBDCSUB"]
                print("  RSBDCSUB steps: %d | their variants: %s" % (len(sub), sub[cv].astype(str).value_counts().head(10).to_dict()))
                print("  programs by step:", t.groupby(t[cj].astype(str).str.extract(r"_(S\d+)$")[0])[cp].agg(lambda x: x.astype(str).value_counts().head(3).to_dict()).to_dict())

    # ---------- APQI ----------
    f = newest(folder, r"apqi")
    if f:
        a = load(f, "GROUPID", "QSTATE", "Session name")
        cg, cq = col(a, "GROUPID", "Session name", "Session"), col(a, "QSTATE", "Status", "Sta")
        ct, ce = col(a, "TRANSCNT", "Trans."), col(a, "TRANSCNTE")
        print(f"\nAPQI ({f.name}): {len(a)} sessions | columns: session={cg!r}, status={cq!r}, trans={ct!r}, errors={ce!r}")
        if cg:
            gid = a[cg].astype(str).str.strip()
            a["Type"] = gid.str.extract(r"^A/P_(ACC|UPD)_")[0].fillna("other")
            a["Company code"] = gid.str.extract(r"^A/P_(?:ACC|UPD)_([A-Z0-9]{4})$")[0].fillna("")
            agg = {"Sessions": (cg, "size")}
            if cq:
                a["_E"] = a[cq].astype(str).str.strip().eq("E")
                agg["With errors (QSTATE E)"] = ("_E", "sum")
            for c, n in ((ct, "Transactions"), (ce, "Failed transactions")):
                if c:
                    a[n] = pd.to_numeric(a[c].astype(str).str.replace(r"[.,\s]", "", regex=True), errors="coerce")
                    agg[n] = (n, "sum")
            s = a.groupby(["Company code", "Type"]).agg(**agg).reset_index().sort_values("Sessions", ascending=False)
            out.append(("Sessions by CoCd", s))
            print("  sessions by type:", a["Type"].value_counts().to_dict())
            if cq:
                print("  status (QSTATE):", a[cq].astype(str).str.strip().replace("", "(new)").value_counts().to_dict())
                ccd = col(a, "CREDATE", "Date", "Created on")
                if ccd:
                    yr = a[ccd].astype(str).str.extract(r"(\d{4})")[0]
                    print("  sessions with errors (E) by creation year:",
                          yr[a[cq].astype(str).str.strip() == "E"].value_counts().sort_index().to_dict())
            print("  company codes with sessions:", int((a["Company code"] != "").groupby(a["Company code"]).size().shape[0]))

    # ---------- WE02 list (HRMD_A 51/52 with status text) ----------
    f = newest(folder, r"we02")
    if f:
        w = load(f, "IDoc Number", "IDoc Status", "Status Text")
        seen, cols = {}, []
        for c in w.columns:
            c = str(c).strip() or "col"
            n = seen.get(c, 0); seen[c] = n + 1
            cols.append(c if n == 0 else f"{c}.{n}")
        w.columns = cols
        cst = col(w, "IDoc Status", "Status", "STATUS")
        cseg = col(w, "Segments", "Segment", "Segmen...", "Number of segments")
        if not cseg:
            cseg = next((c for c in w.columns if nkey(c).startswith("segmen")), None)
        ctx = [c for c in w.columns if re.search(r"text", str(c), re.I)]
        print(f"\nWE02 ({f.name}): {len(w)} IDocs | columns: {list(w.columns)}")
        if cst:
            print("  by status:", w[cst].astype(str).str.strip().value_counts().to_dict())
        if cseg:
            sg = pd.to_numeric(w[cseg].astype(str).str.replace(r"[.,\s]", "", regex=True), errors="coerce")
            print("  segments per IDoc: median %s, max %s, IDocs with >1000 segments: %d"
                  % (sg.median(), sg.max(), int((sg > 1000).sum())))
        for c in ctx:
            t = w[c].astype(str).str.strip()
            t = t[(t != "") & (t.str.lower() != "nan")]
            if t.empty:
                continue
            # group messages: replace numbers (PERNR, IDoc no., dates) with #
            g = t.str.replace(r"\d+", "#", regex=True).str.replace(r"\s+", " ", regex=True)
            by = pd.DataFrame({"Status": w.loc[t.index, cst].astype(str).str.strip() if cst else "",
                               "Message (numbers as #)": g, "Example": t})
            summ = (by.groupby(["Status", "Message (numbers as #)"])
                      .agg(IDocs=("Example", "size"), Example=("Example", "first"))
                      .reset_index().sort_values("IDocs", ascending=False))
            print(f"  top messages in {c!r}:")
            print(summ.head(15)[["Status", "IDocs", "Message (numbers as #)"]].to_string(index=False))
            out.append((f"WE02 {c}"[:31], summ))
        if not ctx:
            print("  (no status text column in this export - add 'Status Text'/'T100 Text' via Change Layout)")

    # ---------- EDIDS (status records: message + parameters) ----------
    f = newest(folder, r"edids")
    if f:
        e = load(f, "DOCNUM", "STATUS", "STAMID", "IDoc number", "IDoc no.")
        seen, cols = {}, []
        for c in e.columns:
            c = str(c).strip() or "col"
            n = seen.get(c, 0); seen[c] = n + 1
            cols.append(c if n == 0 else f"{c}.{n}")
        e.columns = cols
        cs = col(e, "STATUS", "Status")
        cid, cno = col(e, "STAMID", "Status ID", "Message ID", "Msg. ID", "Message Class"), col(e, "STAMNO", "Message no.", "Msg. no.", "Message Number")
        ctx = col(e, "STATXT", "Status text", "Text")
        cdoc = col(e, "DOCNUM", "IDoc no.", "IDoc number", "IDoc")
        pars = [c for c in (col(e, "STAPA1", "Parameter1", "Parameter 1"), col(e, "STAPA2", "Parameter2", "Parameter 2"),
                            col(e, "STAPA3", "Parameter3", "Parameter 3"), col(e, "STAPA4", "Parameter4", "Parameter 4")) if c]
        cmt = col(e, "STATYP", "MsgTyp")
        print(f"\nEDIDS ({f.name}): {len(e)} status records | columns: {list(e.columns)}")
        wf = newest(folder, r"we02")
        if wf and cdoc:
            w2 = load(wf, "IDoc Number", "IDoc Status")
            wc = col(w2, "IDoc Number", "IDoc number", "DOCNUM")
            if wc:
                hr = set(w2[wc].astype(str).str.strip().str.lstrip("0"))
                before = len(e)
                e = e[e[cdoc].astype(str).str.strip().str.lstrip("0").isin(hr)]
                print(f"  kept only HRMD_A IDocs from {wf.name}: {len(e)} of {before} records "
                      f"({e[cdoc].nunique()} of {len(hr)} HR IDocs have status records in this extract)")
        if cs:
            e = e[e[cs].astype(str).str.strip().isin(["51", "52"])]
            print("  records with status 51/52:", len(e), "| IDocs:", e[cdoc].nunique() if cdoc else "?")
        if cmt:
            print("  message types (E/W/I/S):", e[cmt].astype(str).str.strip().value_counts().to_dict())
        keys = [c for c in (cs, cmt, cid, cno) if c]
        if keys:
            g = e.copy()
            g["Text (numbers as #)"] = (g[ctx].astype(str).str.replace(r"\d+", "#", regex=True) if ctx else "")
            summ = (g.groupby(keys + ["Text (numbers as #)"])
                      .agg(Records=(keys[0], "size"), IDocs=(cdoc, "nunique") if cdoc else (keys[0], "size"))
                      .reset_index().sort_values("Records", ascending=False))
            print(summ.head(20).to_string(index=False))
            out.append(("EDIDS messages", summ))
        # per warning/error message: which object types / infotypes are in the parameters (IDs with 6+ digits are not printed)
        if cno and pars:
            mt = e[cmt].astype(str).str.strip() if cmt else pd.Series("", index=e.index)
            for no in e.loc[mt.isin(["W", "E", "A"]) | (not cmt), cno].astype(str).str.strip().unique():
                if not no:
                    continue
                sub = e[e[cno].astype(str).str.strip() == no]
                parts = []
                for c in pars:
                    v = sub[c].astype(str).str.strip()
                    v = v[(v != "") & (v.str.lower() != "nan") & ~v.str.fullmatch(r"\d{6,}")]
                    if len(v):
                        parts.append(f"{c}: {v.value_counts().head(8).to_dict()}")
                print(f"  msg {no} ({len(sub)} records) parameters -> " + " | ".join(parts))
        # parameters that look like infotypes (4 digits starting 0/2/9) – no PERNRs printed
        for c in pars:
            v = e[c].astype(str).str.strip()
            it = v[v.str.fullmatch(r"[0129]\d{3}")]
            if len(it) > len(v) * 0.2:
                print(f"  infotype-like values in {c}:", it.value_counts().head(15).to_dict())

    # ---------- compare with coverage ----------
    rep = newest(folder, r"^Vendor_Liveness_Check_.*\.xlsx$")
    if rep and jobs_cocds:
        try:
            cov = pd.read_excel(rep, sheet_name="Coverage by CoCd", dtype=str)
            cov["Has vendor job (TBTCP)"] = cov["Company code"].isin(jobs_cocds).map({True: "Yes", False: "NO"})
            no_ven = pd.to_numeric(cov["Employee-vendor rows in LFB1 (any status)"], errors="coerce").fillna(0) == 0
            print(f"\nCoverage vs jobs: company codes with live active employees: {len(cov)} | with a vendor job: "
                  f"{int((cov['Has vendor job (TBTCP)'] == 'Yes').sum())} | no vendors AND no job: "
                  f"{int((no_ven & (cov['Has vendor job (TBTCP)'] == 'NO')).sum())} | no vendors BUT a job: "
                  f"{int((no_ven & (cov['Has vendor job (TBTCP)'] == 'Yes')).sum())}")
            out.append(("Coverage vs jobs", cov))
        except Exception as e:  # noqa: BLE001
            print("Could not compare with", rep.name, ":", e)

    if out:
        xl = folder / "Jobs_IDoc_Summary.xlsx"
        with pd.ExcelWriter(xl, engine="openpyxl") as xw:
            for name, df in out:
                df.to_excel(xw, sheet_name=name[:31], index=False)
        print(f"\nDone: {xl}")
    else:
        print("No EDIDC / TBTCP / APQI files found in", folder)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(Path(sys.argv[1]).expanduser())
