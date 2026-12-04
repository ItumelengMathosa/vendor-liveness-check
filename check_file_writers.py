#!/usr/bin/env python3
"""check_file_writers.py – who could have written InitialLoad_US07.txt between two times?

1. Lists every RPRAPA00 variant whose (printed, possibly cut) file name starts like the target.
2. Lists every job step in the TBTCP extract scheduled on the given date between the two times,
   and flags steps that use one of those variants.
Run:  python3 check_file_writers.py ~/Documents/VendorData 2026-11-25 13:00 13:10
Nothing is changed in any file."""
import re, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
from vendor_check_v19 import read_table  # noqa: E402

folder, day, t1, t2 = Path(sys.argv[1]).expanduser(), sys.argv[2], sys.argv[3], sys.argv[4]
y, m, d = day.split("-")
day_forms = {f"{d}.{m}.{y}", f"{m}/{d}/{y}", f"{y}{m}{d}", f"{y}-{m}-{d}"}

# 1. variants whose printed file name could be InitialLoad_US07.txt (print cuts the name)
txt = (folder / "RPRAPA00_variants.txt").read_bytes().decode("utf-8", errors="replace")
cands, var = {}, None
for ln in txt.splitlines():
    h = re.search(r"Variant\s+(\S+)\s+of report RPRAPA00", ln)
    if h:
        var = h.group(1)
    f = re.search(r"File name\s+(\S+)", ln)
    if f and var:
        name = f.group(1).replace("\\", "/").split("/")[-1]
        if "InitialLoad_US07.txt".startswith(name) or name.startswith("InitialLoad_US07"):
            cands[var] = f.group(1)
print("1) RPRAPA00 variants whose printed file name could be InitialLoad_US07.txt:")
for v, f in sorted(cands.items()):
    print(f"   {v:<25} {f}")

# 2. job steps scheduled in the window
tbtcp = sorted(folder.glob("*TBTCP*"))
if not tbtcp:
    sys.exit("\n2) no TBTCP extract found")
df = read_table(tbtcp[0]).astype(str)
lo, hi = t1.replace(":", "") + "00", t2.replace(":", "") + "59"
hits = []
for _, r in df.iterrows():
    vals = [x.strip() for x in r.values]
    if not any(x in day_forms for x in vals):
        continue
    times = [x.replace(":", "") for x in vals if re.fullmatch(r"\d{2}:?\d{2}:?\d{2}", x)]
    if any(lo <= t <= hi for t in times):
        hits.append(vals)
print(f"\n2) job steps in {tbtcp[0].name} on {day} between {t1} and {t2}: {len(hits)}")
for vals in hits:
    flag = "  <-- uses a candidate variant" if any(v in cands for v in vals) else ""
    print("   " + " | ".join(x for x in vals if x)[:200] + flag)
