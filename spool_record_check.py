#!/usr/bin/env python3
"""spool_record_check.py – structure check of RPRAPA00 spool lists (the printed work file), no personal data shown.

RPRAPA00 prints the batch input records it writes to the work file:
  0...        session header (e.g. 0A/P_ACC_SA01110BATCH-HR)
  1XK01 ...   transaction header (record type 1): vendor number + company code
  2BLFA1 ...  data records (record type 2): BLFA1, BLFBK, BLFB1, BLFB5, ...
Long records are wrapped over several lines in the spool; only the line that starts a record matters here.

For every spool file given, the script prints per transaction:
  position, transaction code, vendor, company code, record-type order, and flags anything unusual
  (first data record not BLFA1, record types missing that the other transactions have, a record type
  repeated, nothing after the header). Names, addresses, bank data and e-mails are never printed.

Run:
  python3 spool_record_check.py ~/Documents/VendorData/SPOOL_SA01_20261204_2100.txt
  python3 spool_record_check.py <spool1> <spool2> --find EV85067003      (compare position of one vendor)
Save a spool as text: SP01 -> tick the spool -> Spool request -> Forward -> Export as text,
or in the spool display: System -> List -> Save -> Local file -> Unconverted.
Nothing is changed in any file."""
import re
import sys
from collections import Counter
from pathlib import Path

MARK = re.compile(r"^[#\s|\t]*(?:COL\w\w)?[#\s|\t]*(?:COL\w\w)?[#\s|\t]*")   # ##, ###COL1H, |, tabs ...
HDR = re.compile(r"^1(XK0\d|FK0\d)(.*)$")
DATA = re.compile(r"^2(B[A-Z0-9]{3,5})\b")
SESS = re.compile(r"^0([A-Z0-9/_]+)")


def read(path):
    raw = Path(path).read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff") or raw[:400].count(b"\x00") > 20:
        return raw.decode("utf-16", errors="replace")            # SAP GUI "Unicode" save
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


def parse(path):
    sessions, trans, cur = [], [], None
    for ln in read(path).splitlines():
        s = MARK.sub("", ln).rstrip().rstrip("#").rstrip()
        m = SESS.match(s)
        if m and ("/" in m.group(1) or "BATCH" in s):
            sessions.append(m.group(1)[:20])
            continue
        m = HDR.match(s)
        if m:
            rest = m.group(2)
            body = rest.lstrip()
            vm = re.match(r"(EV\d{8}|E\d{8}|\d{1,10}|[A-Z0-9]+?)\s*([A-Z0-9]{4})/", body)
            vendor, cocd = (vm.group(1), vm.group(2)) if vm else (body[:10].strip(), body[10:14].strip().rstrip("/"))
            cur = {"n": len(trans) + 1, "tcode": m.group(1), "vendor": vendor, "cocd": cocd, "recs": []}
            trans.append(cur)
            continue
        m = DATA.match(s)
        if m and cur is not None:
            cur["recs"].append(m.group(1))
    return sessions, trans


def flags(t, usual):
    f = []
    if not t["recs"]:
        f.append("no data records")
    elif t["recs"][0] != "BLFA1" and t["tcode"] == "XK01":
        f.append(f"first record {t['recs'][0]} (expected BLFA1)")
    miss = [r for r in usual if r not in t["recs"]]
    if miss:
        f.append("missing " + ",".join(miss))
    dup = [r for r, n in Counter(t["recs"]).items() if n > 1 and r != "BLFBK"]
    if dup:
        f.append("repeated " + ",".join(dup))
    return f


def report(path, find=None):
    sessions, trans = parse(path)
    print(f"\n=== {Path(path).name}: {len(trans)} transactions, sessions: {', '.join(sessions) or 'none found'}")
    if not trans:
        print("   no 1XK0n lines found – is this an RPRAPA00 spool saved as text?")
        return {}
    by_code = {}
    for t in trans:
        by_code.setdefault(t["tcode"], []).append(t)
    usual = {}
    for code, ts in by_code.items():                       # record types present in in at least half of that tcode's transactions
        c = Counter(r for t in ts for r in set(t["recs"]))
        usual[code] = [r for r, n in c.items() if n >= 0.5 * len(ts)]
        print(f"   {code}: {len(ts)} transactions; usual record types: {', '.join(sorted(usual[code]))}")
    odd = 0
    for t in trans:
        fl = flags(t, usual[t["tcode"]])
        show = (find and t["vendor"] == find) or fl or t["n"] <= 3
        if fl:
            odd += 1
        if show:
            pos = t["n"]
            print(f"   #{pos:<4} {t['tcode']} {t['vendor']:<11} {t['cocd']:<5} records: {' '.join(t['recs']):<40}"
                  f"{'  <-- ' + '; '.join(fl) if fl else ''}"
                  f"{'  <== searched vendor' if find and t['vendor'] == find else ''}"
                  + ("" if t["recs"] else ""))
            if t["recs"]:
                rec5 = t["recs"][3] if len(t["recs"]) > 3 else "(none)"
                if find and t["vendor"] == find:
                    print(f"          record 5 of this transaction (header = record 1) = {rec5}")
    print(f"   transactions with something unusual: {odd}")
    return {t["vendor"]: t["n"] for t in trans}


def shape(path, n=60):
    """Masked view of the first lines: letters -> a/A, digits -> 9; record markers kept. No data shown."""
    txt = read(path)
    print(f"\n=== shape of {Path(path).name}: {len(txt.splitlines())} lines")
    for ln in txt.splitlines()[:n]:
        keep = re.sub(r"([012]?XK0\d|[012]?BLF[A-Z0-9]{1,3}|COL\w\w|[012]?A/P_ACC)", lambda m: "\x01" + m.group(0) + "\x02", ln)
        out, inside = [], False
        for ch in keep:
            if ch == "\x01":
                inside = True; continue
            if ch == "\x02":
                inside = False; continue
            out.append(ch if inside or not ch.isalnum() else ("9" if ch.isdigit() else ("A" if ch.isupper() else "a")))
        print("   " + "".join(out)[:110].replace("\t", "<TAB>"))


def main():
    args = sys.argv[1:]
    if "--shape" in args:
        args.remove("--shape")
        for p in args:
            shape(Path(p).expanduser())
        return
    find = None
    if "--find" in args:
        i = args.index("--find")
        find = args[i + 1].upper()
        del args[i:i + 2]
    if not args:
        sys.exit(__doc__)
    pos = {}
    for p in args:
        pos[Path(p).name] = report(Path(p).expanduser(), find)
    if find:
        print(f"\nPosition of {find}: " + " | ".join(f"{k}: {'#' + str(v[find]) if find in v else 'not in file'}"
                                                       for k, v in pos.items()))


if __name__ == "__main__":
    main()
