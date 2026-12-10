#!/usr/bin/env python3
"""Which servers' work-file writes can the logged-on server see?  (display-only evidence)

Matches every file's last-change time in an AL11 list of /INTERCHANGE/ECC/CPF/EMP_VEN (taken on ONE server)
with the RPRAPA00 S01 runs in a TBTCO export (job name, start/end, REAXSERVER). If the time a file shows is the
latest S01 run, the logged-on server sees that run's server's writes; a later run whose write is not visible
means it cannot see that server's writes.

Usage: python3 server_visibility.py <al11_list.txt> <tbtco_s01.txt> [hours AL11 is behind system time, default 6]
       [list time as 'YYYY-MM-DD HH:MM' system time, default now]
Assumes S01 job names ZHUMD_E_RPRAPA00_EE_UPD_<x>_S01 -> UpdateLoad_<x>.txt, EE_WF_<x>_S01 -> InitialLoad_<x>.txt.
"""
import re, collections, sys
from datetime import datetime, timedelta
OFFSET = timedelta(hours=float(sys.argv[3]) if len(sys.argv) > 3 else 6)   # AL11 shows the user's time zone
files = {}
for l in open(sys.argv[1], encoding="utf-8", errors="ignore"):
    m = re.search(r"(\d+)\s*e1padm\s*(\d\d/\d\d/\d{4})\s*(\d\d:\d\d:\d\d)\s+(\S+)", l)
    if m and m.group(4).endswith(".txt"):
        files[m.group(4)] = (int(m.group(1)), datetime.strptime(m.group(2)+" "+m.group(3), "%m/%d/%Y %H:%M:%S") + OFFSET)
runs = collections.defaultdict(list)
for l in open(sys.argv[2], encoding="utf-8", errors="ignore"):
    r = l.rstrip("\n").split("\t")
    if len(r) < 30: continue
    srv = next((x for x in r if x.endswith("_E1P_10")), "?").replace("vhsb1e1", "").replace("_E1P_10", "")
    st = datetime.strptime(r[17]+" "+r[18], "%m/%d/%Y %H:%M:%S"); en = datetime.strptime(r[19]+" "+r[20], "%m/%d/%Y %H:%M:%S")
    m = re.match(r"ZHUMD_E_RPRAPA00_EE_(UPD|WF)_(\w+?)_S01$", r[0])
    if not m: continue
    fname = ("UpdateLoad_" if m.group(1) == "UPD" else "InitialLoad_") + m.group(2) + ".txt"
    runs[fname].append((st, en, srv, r[0]))
LIST_TIME = datetime.strptime(sys.argv[4], "%Y-%m-%d %H:%M") if len(sys.argv) > 4 else datetime.now()
rows, matched, unmatched = [], 0, 0
sees, blind = collections.Counter(), collections.Counter()
for f, rl in sorted(runs.items()):
    if f not in files: continue
    size, mt = files[f]
    rl = sorted(x for x in rl if x[0] <= LIST_TIME)
    hit = [x for x in rl if x[0] - timedelta(seconds=90) <= mt <= x[1] + timedelta(seconds=120)]
    later = [x for x in rl if hit and x[0] > hit[-1][1]]
    if hit:
        matched += 1; w = hit[-1]; sees[w[2]] += 1
        for x in later: blind[x[2]] += 1
        rows.append((f, mt.strftime("%d.%m %H:%M:%S"), w[2], w[0].strftime("%d.%m %H:%M"), ", ".join(f"{x[2]}@{x[0]:%d.%m %H:%M}" for x in later) or "-"))
    else:
        unmatched += 1
        rows.append((f, mt.strftime("%d.%m %H:%M:%S"), "NO MATCH", "", ", ".join(f"{x[2]}@{x[0]:%d.%m %H:%M}-{x[1]:%H:%M}" for x in rl[-3:])))
print(f"files with S01 runs in the export: {matched+unmatched} | file time matches a run: {matched} | no match: {unmatched}")
print("\nFile | time seen on pai04 (system time) | written by server | run start | LATER runs whose write pai04 does NOT see")
for r in rows: print(" | ".join(r))
print("\nWrites visible on pai04, by writing server:", dict(sees))
print("Later writes NOT visible on pai04, by writing server:", dict(blind))
