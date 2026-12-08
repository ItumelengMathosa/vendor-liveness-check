#!/usr/bin/env python3
"""check_file_writers.py – which job steps could have written a vendor work file in a time window?

1. Lists every RPRAPA00 variant whose (printed, possibly cut) file name matches the target file.
2. Lists every job step in the newest TBTCP extract scheduled between the two date-times,
   and flags steps that use one of those variants.

Run:  python3 check_file_writers.py ~/Documents/VendorData "2026-12-05 21:00" "2026-12-06 09:03" InitialLoad_SA01.txt
      (old form still works: python3 check_file_writers.py <folder> 2026-11-25 13:00 13:10  -> InitialLoad_US07.txt)
Needs in the folder: RPRAPA00_variants.txt (variant print) and a file with TBTCP in its name.
Nothing is changed in any file."""
import re, sys
from datetime import datetime
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    from vendor_check_v27 import read_table  # noqa: E402
except ImportError:
    from vendor_check_v19 import read_table  # noqa: E402

a = sys.argv[1:]
folder = Path(a[0]).expanduser()
if len(a) >= 4 and re.fullmatch(r"\d{4}-\d{2}-\d{2}", a[1]) and re.fullmatch(r"\d{1,2}:\d{2}", a[2]):
    start = datetime.strptime(f"{a[1]} {a[2]}", "%Y-%m-%d %H:%M")          # old form: day t1 t2 [file]
    end = datetime.strptime(f"{a[1]} {a[3]}", "%Y-%m-%d %H:%M")
    target = a[4] if len(a) > 4 else "InitialLoad_US07.txt"
else:
    start = datetime.strptime(a[1], "%Y-%m-%d %H:%M")
    end = datetime.strptime(a[2], "%Y-%m-%d %H:%M")
    target = a[3] if len(a) > 3 else "InitialLoad_US07.txt"
end = end.replace(second=59)
stem = target.rsplit(".", 1)[0]

# 1. variants whose printed file name could be the target (the print cuts long names)
txt = (folder / "RPRAPA00_variants.txt").read_bytes().decode("utf-8", errors="replace")
cands, var = {}, None
for ln in txt.splitlines():
    h = re.search(r"Variant\s+(\S+)\s+of report RPRAPA00", ln)
    if h:
        var = h.group(1)
    f = re.search(r"File name\s+(\S+)", ln)
    if f and var:
        name = f.group(1).replace("\\", "/").split("/")[-1]
        if target.startswith(name) or name.startswith(stem):
            cands[var] = f.group(1)
print(f"1) RPRAPA00 variants whose printed file name could be {target}:")
for v, f in sorted(cands.items()):
    print(f"   {v:<25} {f}")
if not cands:
    print("   none found")

# 2. job steps scheduled in the window
tbtcp = sorted(folder.glob("*TBTCP*"), key=lambda p: p.stat().st_mtime, reverse=True)
if not tbtcp:
    sys.exit("\n2) no TBTCP extract found")
df = read_table(tbtcp[0]).astype(str)

def when(vals):
    """first date + first time in the row -> datetime (dd.mm.yyyy, mm/dd/yyyy, yyyymmdd, yyyy-mm-dd)."""
    d = t = None
    for x in vals:
        if d is None:
            for fmt in ("%d.%m.%Y", "%m/%d/%Y", "%Y%m%d", "%Y-%m-%d"):
                try:
                    d = datetime.strptime(x, fmt).date(); break
                except ValueError:
                    pass
        if t is None and re.fullmatch(r"\d{2}:?\d{2}:?\d{2}", x):
            t = x.replace(":", "")
    if d and t:
        return datetime.strptime(f"{d:%Y%m%d}{t}", "%Y%m%d%H%M%S")
    return None

hits = []
for _, r in df.iterrows():
    vals = [x.strip() for x in r.values]
    w = when(vals)
    if w and start <= w <= end:
        hits.append((w, vals))
hits.sort()
print(f"\n2) job steps in {tbtcp[0].name} scheduled {start:%d.%m.%Y %H:%M} - {end:%d.%m.%Y %H:%M}: {len(hits)}")
flagged = 0
for w, vals in hits:
    use = any(v in cands for v in vals)
    flagged += use
    print(("   >> " if use else "      ") + " | ".join(x for x in vals if x)[:200]
          + ("  <-- writes a candidate file" if use else ""))
print(f"\n{flagged} step(s) in the window use a variant that writes {target}.")
