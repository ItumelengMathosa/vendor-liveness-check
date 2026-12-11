#!/usr/bin/env python3
"""
Vendor / liveness cross-check  –  runs locally, nothing is sent anywhere.

Finds employees whose employee vendor (EV...) is NOT defined in the company code
they belong to, for company codes that are "Live on ITT" in the liveness table,
and checks every existing "EVxxxxxxxx is not defined in XXXX" error against the same data.

Put these extracts in ONE folder (Excel .xlsx, SE16/SE16N text/csv export or spool text).
The file name decides what a file is (the name only has to CONTAIN the key):
  liveness         ZHUM_LIVENESS (CoCd + Live ITT / Live on EC / Live on PY)     REQUIRED
  pa0001 / pa001   H1P org. assignment: PERNR, BUKRS (+ org fields), BEGDA, ENDDA  REQUIRED
  e1p + lfb1       E1P vendors per company code: LIFNR, BUKRS, PERNR (+ SPERR, LOEVM)
                   Several E1P LFB1 files (split extracts) are combined.          optional *
  e1p + pa0001     E1P copy of PA0001 (PERNR, BUKRS, BEGDA, ENDDA) – shows whether the
                   HR data reached E1P (H1P vs E1P company code)                  optional
  pa0017           travel data (PERNR, BUKRS, BEGDA, ENDDA) – IT0017 company code
                   overrides IT0001 for the employee vendor, like RPRAPA00 does  optional
  pa0000           employment status (leavers flagged)                            optional
  pa0006           addresses: PERNR, SUBTY, BEGDA, ENDDA (permanent = subtype 1)   optional
  pa0709           GIN / person ID                                                optional
  error            the error list ("EV... is not defined in XXXX")               optional
* Employee vendors only exist in E1P. Without an E1P LFB1 file the script runs in
  "errors only" mode: it explains the existing errors but cannot list at-risk employees.
  An LFB1 file without 'e1p' in its name (e.g. H1P_LFB1) is ignored with a warning.

Run:   python3 vendor_check_v28.py  "<folder with the extracts>"   [--no-cache]
Out:   Vendor_Liveness_Check_<date>_v28.xlsx (full) and ..._v28_LIGHT.xlsx (issues only – to share).
       --full-only / --light-only to write just one.
Needs: Python 3 with pandas and openpyxl  (pip install pandas openpyxl)

v20 (28 Nov 2026): same results as v19 (checked cell by cell), about 4x faster on large extracts:
  - empty / repeated-heading rows removed in one vectorised pass (was row by row)
  - dates, PERNRs, company codes and vendor numbers converted once per distinct value
  - liveness rules matched once per distinct company code / org combination (was once per employee)
  - faster vendor lists per PERNR and vendor lookup in the error list
  Progress in the terminal: [n/14] step + elapsed time, one line per file read (rows, seconds),
  one line per sheet written, and a timing table per step at the end.

v21 (30 Nov 2026), from the US07 incident findings:
  - PERNR is derived from the vendor number only for EV + PERNR; old E + 8 digits = E + GIN, not a PERNR
  - bank details / address that exist but start later show 'Future dated to dd.mm.yyyy'; new cause
    6c 'Bank/address future dated – vendor expected from dd.mm.yyyy' (at-risk list and error check)
  - error check: 'Active/Valid PERNR not found' now says when the active PERNR simply has no vendor yet
  - RPRAPA00 variants: work file name, 'Create work file only', variants sharing a file, and company codes
    in more than one CREATE variant (duplicate risk; only variants used by jobs if a TBTCP extract is present)
  - wording: 'deliberate mapping' -> 'expected' (placeholder NONL / company code not in E1P)

v27 (8 Dec 2026): 'Active in scope' lists ALL active live employees with a 'Requirement group' column
     (Main – other EE groups / Known – EE group 1, 2 / Excluded – EE group 9, controlling area SLB8 / Skipped – IS) and a
     'How to filter' box; excluded employees are flagged instead of dropped (results unchanged). Dashboard:
     requirement-group overview + missing vendors by EE group; all other sections count the Main group only.
v26 (8 Dec 2026): new sheet 'Address H1P vs E1P' (IT0006 valid today per subtype, H1P vs E1P PA0006 files;
     only country/region shown, city/postal code/street as 'differs'); 'Missing address by EE group' splits
     'No address' into 'in H1P but not E1P' (replication) and 'in H1P either' (data); Active in scope column.
v25 (8 Dec 2026): new sheet 'Missing address by EE group' (active in scope, IT0006 sub 1, by PERSG/PERSK)
     and new sheet 'Bank H1P vs E1P' (IT0009 valid today compared between H1P and E1P PA0009 files;
     account numbers masked). Active in scope gets EE group/subgroup, address and bank-comparison columns.
v24 (8 Dec 2026):
  - new first tab 'Dashboard' (styled like Vendor_Liveness_Dashboard.xlsx): KPI cards, vendor status of all active
    in-scope employees, creation progress of the missing vendors, SM35 failures by issue / issue group / country,
    not-yet-attempted vendors by cause, top 15 company codes; bar charts. Second tab 'Missing Vendors Detail' (one row
    per missing vendor, with Issue group / Specific issue); hidden 'Error Mapping', 'Notes & Method', 'chart_data'.
    Dashboard counts are formulas on the detail tab, so re-classifying a row there updates the Dashboard.
  - read_table checks empty / repeated-heading rows column by column (v23 needed > 2 GB for a 186k x 78 LFB1)
v28c (10 Dec 2026): faster – C-parser file reading, cache of parsed extracts (.vendor_check_cache, re-read when a
     file changes; --no-cache forces a fresh read), faster Excel writing and grouping. Output identical to v28b
     (checked cell by cell, including formatting).
v28b (10 Dec 2026): SLB8 is the CONTROLLING AREA (PA0001-KOKRS, SE16 heading 'COAr') – exclusion fixed.
v28 (9 Dec 2026): new sheet 'Categories explained' (every status / cause: meaning, how the script decided it
     from which extract, what to do). SLB8 is a COMPANY CODE (PA0001-BUKRS), not a cost centre; KOSTL no longer needed.
v23 (7 Dec 2026): employees in cost centre SLB8 or employee group 9 (H1P PA0001 record valid today) are
     left out of every check; the H1P PA0001 extract must include KOSTL and PERSG. Counted on the Summary.
v22 (4 Dec 2026), from the team's SM35 findings ('Vendor Creation Status' / 'Reason For Failure'):
  - new module precreate_checks.py (same folder): for employees still without a vendor, checks whether the
    vendor create (XK01) would reject their data BEFORE the job tries: postal code / bank account format,
    region, bank key, payment method, template vendor, house bank, vendor number already taken
  - checks against E1P config when the extract is in the folder (T005, T005S, BNKA, T042Z, T012, template
    rows in LFB1, LFA1); otherwise against values / company codes the team already saw failing
  - new cause '7b Data will fail vendor creation (XK01)'; new sheet 'Pre-create risks'; the team's columns are
    carried over to 'Active in scope' (+ 'Pre-create risks'); the run reports how many of the team's
    'Unsuccessful' cases the checks catch
  - no account numbers, names or postal codes in the output – only lengths and patterns
"""
import csv
import io
import re
import sys
import time
from functools import lru_cache
from datetime import date, datetime
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
import precreate_checks as PRE      # v22


# ---------------------------------------------------------------- progress / timing (v20)
def fmt_secs(s):
    s = int(round(s))
    return f"{s // 60}m {s % 60:02d}s" if s >= 60 else f"{s}s"


class Progress:
    """Prints '[ 3/14] step name  (elapsed …)' per step, '· detail (+…)' lines inside a step,
    and a table of step durations at the end."""

    def __init__(self, total):
        self.t0 = self.t_step = time.perf_counter()
        self.total, self.n, self.name, self.times = total, 0, None, []

    def _close(self):
        if self.name is not None:
            self.times.append((self.name, time.perf_counter() - self.t_step))

    def step(self, name):
        self._close()
        self.n += 1
        self.name, self.t_step = name, time.perf_counter()
        print(f"\n[{self.n:>2}/{self.total}] {name}   (elapsed {fmt_secs(self.t_step - self.t0)})", flush=True)

    def note(self, msg):
        print(f"        · {msg}   (+{time.perf_counter() - self.t_step:.1f}s)", flush=True)

    def done(self):
        self._close()
        total = time.perf_counter() - self.t0
        print("\nTiming per step")
        for name, s in self.times:
            bar = "█" * int(round(30 * s / total)) if total else ""
            print(f"   {name:<58} {fmt_secs(s):>8}  {bar}")
        print(f"   {'TOTAL':<58} {fmt_secs(total):>8}")


PROG = Progress(16)
FILES_READ = {}          # v21: path -> rows read (for the 'Extracts used' sheet)
LEGEND_COLS = {}         # v21: sheet title -> {column index: width} of explanation tables (kept by the final formatting)


def extract_date(path: Path):
    """When was the extract pulled? A date in the file name wins (e.g. _20261126 or 2026-11-26);
    otherwise the file's last-modified date (≈ when it was exported/saved). Returns (date, source)."""
    m = re.search(r"(20\d{2})[-_.]?(0[1-9]|1[0-2])[-_.]?(0[1-9]|[12]\d|3[01])", path.stem)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), "file name"
        except ValueError:
            pass
    return datetime.fromtimestamp(path.stat().st_mtime).date(), "file last modified"


def join_sorted(x):
    """', '.join(sorted(set(x))) – used for vendor / company-code lists."""
    return ", ".join(sorted(set(x)))


def agg_join(df, keys, col):
    """Faster replacement for df.groupby(keys)[col].agg(lambda s: ', '.join(sorted(set(s)))):
    de-duplicates and sorts once, then joins per group."""
    multi = isinstance(keys, (list, tuple))
    d = df[list(keys) + [col]] if multi else df[[keys, col]]
    d = d.drop_duplicates().sort_values(col)
    d = d[d[list(keys) if multi else [keys]].notna().all(axis=1)]          # groupby drops missing keys too
    # v29: plain dict instead of groupby().agg(", ".join) – same result, much faster on 100k+ groups
    groups = {}
    kv = zip(*(d[k].tolist() for k in keys)) if multi else d[keys].tolist()
    for k, v in zip(kv, d[col].tolist()):
        groups.setdefault(k, []).append(v)
    out = pd.Series({k: ", ".join(v) for k, v in groups.items()}, dtype=object)
    if len(out):
        out = out.sort_index()
    out.index.names = list(keys) if multi else [keys]
    out.name = col
    return out

# ---------------------------------------------------------------- settings
LIVE_COLUMN = "Live ITT"      # which liveness column decides "in scope"
VENDOR_PREFIX = "EV"          # employee vendors look like EV80019146 (older ones: E02276483)
VENDOR_RX = r"^EV0*(\d+)$"        # v21: only EV + PERNR. Old E + 8 digits = E + GIN (PA0709), NOT a PERNR
# v23: H1P employees left out of every check (PA0001 record valid today)
EXCLUDE_KOKRS = {"SLB8"}      # controlling area(s) – v28b (v23–v27: cost centre, v28: company code – both matched nobody)
EXCLUDE_PERSG = {"9"}         # employee group(s)
# v27: employee groups whose missing vendors are known and handled separately (People Connect rule M0240 lets
# them save without a Current Mailing / Business address). People Connect codes – confirm in H1P T501T.
KNOWN_PERSG = {"1": "International Mobile", "2": "Intl Commuter"}
REQ_MAIN = "Main – other EE groups"
REQ_KNOWN = "Known – EE group 1 / 2 (handled separately)"
REQ_EXCL = "Excluded – EE group 9 / controlling area SLB8"
REQ_IS = "Skipped – IS PERNR (BMHR/BM51)"
BANK_SUBTY = "2"              # IT0009 subtype RPRAPA00 uses (variant p_subty9, default 2 = travel expenses)   # PERNR from the vendor number: EV<pernr> or E<pernr>
TODAY = pd.Timestamp(date.today())

# column-name aliases (technical name or SE16N description, case-insensitive)
ALIASES = {
    "vendor":  ["lifnr", "vendor", "supplier", "account", "vendor number", "supplier number", "creditor"],
    "cocd":    ["bukrs", "cocd", "company code", "comp code", "co. code", "co code"],
    "pernr":   ["pernr", "persno", "personnel number", "personnel no", "employee", "personnel"],
    "begda":   ["begda", "start date", "start", "valid from", "from"],
    "endda":   ["endda", "end date", "end", "valid to", "to"],
    "subty":   ["subty", "sty", "subtype", "address type", "styp"],
    "stat2":   ["stat2", "employment", "employment status", "empstatus", "emplstatus", "emplstat", "empstat", "status", "s"],
    "gin":     ["personid_ext", "person id", "personid", "ext. person id", "external person id", "gin", "global id", "pers.id", "personidext", "id number"],
    "sperr":   ["sperr", "b", "posting block", "postingblock", "block", "co.code post.block"],
    "loevm":   ["loevm", "delf", "deletion flag", "del. flag", "delflag", "d", "co.cde deletion flag"],
    "country": ["ctr", "country", "land1", "country key", "molga"],
    "city":    ["ort01", "city", "cty"],
    "emftx":   ["emftx", "payee", "payee name", "payee text", "payee's name"],                  # v24
    "bkref":   ["bkref", "reference", "bank reference", "reference specs", "ref. specs", "reference details"],  # v24
    "stras":   ["stras", "street", "street and house no.", "street/house no.", "house no./street", "street and house number"],  # v26
    "kokrs":   ["kokrs", "coar", "co area", "co. area", "controlling area", "contr. area", "ctrl area"],   # v28b
    "kostl":   ["kostl", "cost center", "cost centre", "cost ctr", "costcenter", "cost cntr", "cctr"],   # v23
    # columns of the team's error list
    "empid":   ["employee id", "emp id", "employeeid", "gin", "person id"],
    "errmsg":  ["updated error comments", "error message", "error comments", "message", "error"],
    "l2":      ["hum-l2 comments", "hum l2 comments", "l2 comments", "l2 comment", "comments"],
    "reason":  ["reason", "error reason", "category"],
    # v21: job step extract (TBTCP)
    "variant": ["variant", "variant name"],
    "progname": ["progname", "rept name", "prog. name", "abap program"],
}
ALIASES.update({k: v for k, v in PRE.ALIASES.items() if k not in ALIASES})     # v22
# org-assignment fields the liveness table can be keyed on (blank in the table = any value)
ORG_ALIASES = {
    "WERKS": ["werks", "pa", "personnel area", "pers. area", "pers.area"],
    "BTRTL": ["btrtl", "subarea", "pers. subarea", "personnel subarea", "pers.subarea", "psubarea"],
    "PERSG": ["persg", "eegrp", "ee group", "employee group", "ee grp"],
    "PERSK": ["persk", "esgrp", "ee subgroup", "employee subgroup", "ee subgrp"],
    "ABKRS": ["abkrs", "parea", "payroll area", "pay area"],
    "GSBER": ["gsber", "busa", "business area", "bus. area"],
}
LIVE_ALIASES = {
    "Live ITT":   ["live itt", "live on itt", "itt"],
    "Live on EC": ["live on ec", "live ec", "ec"],
    "Live on PY": ["live on py", "live py", "py"],
}


# ---------------------------------------------------------------- reading
# regular expressions on the lower-case file name (digits after the number are not allowed,
# so 'pa0001' never matches 'pa0017')
FILE_KEYS = {"liveness": [r"liveness"], "lfb1": [r"lfb1"], "pa0001": [r"pa0{1,3}1(?!\d)"],
             "pa0000": [r"pa0000(?!\d)"], "pa0709": [r"pa0?709(?!\d)"], "pa0006": [r"pa0{1,3}6(?!\d)"],
             "pa0017": [r"pa0{0,2}17(?!\d)"], "pa0009": [r"pa0{1,3}9(?!\d)"], "errors": [r"error"]}



def add_legend(ws, col, rows, steps=None):
    """Write a 'Column | Meaning' explanation table to the right of the data on an openpyxl sheet,
    optionally followed by a 'How this sheet was built' list of steps (source table -> what was done)."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    hdr_fill = PatternFill("solid", fgColor="DDEBF7")
    for j, h in enumerate(("Column", "Meaning")):
        c = ws.cell(row=1, column=col + j, value=h)
        c.font, c.fill = Font(bold=True), hdr_fill
    for i, (k, v) in enumerate(rows, start=2):
        ws.cell(row=i, column=col, value=k).font = Font(bold=True)
        c = ws.cell(row=i, column=col + 1, value=v)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=i, column=col).alignment = Alignment(vertical="top")
    ws.column_dimensions[get_column_letter(col)].width = 30
    ws.column_dimensions[get_column_letter(col + 1)].width = 80
    LEGEND_COLS.setdefault(ws.title, {}).update({col: 30, col + 1: 80})
    if steps:
        r = len(rows) + 3
        for j, h in enumerate(("How this sheet was built", "What was done")):
            c = ws.cell(row=r, column=col + j, value=h)
            c.font, c.fill = Font(bold=True), hdr_fill
        for i, (src, what) in enumerate(steps, start=r + 1):
            ws.cell(row=i, column=col, value=src).font = Font(bold=True)
            ws.cell(row=i, column=col).alignment = Alignment(vertical="top", wrap_text=True)
            c = ws.cell(row=i, column=col + 1, value=what)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        return r + len(steps) + 2
    return len(rows) + 3


def add_block(ws, col, row, headers, rows, intro=None):
    """Write a titled table (any number of columns) at (row, col); optional intro text above it.
    Returns the next free row."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    hdr_fill = PatternFill("solid", fgColor="DDEBF7")
    if intro:
        ws.cell(row=row, column=col, value=intro[0]).font = Font(bold=True)
        c = ws.cell(row=row, column=col + 1, value=intro[1])
        c.alignment = Alignment(wrap_text=True, vertical="top")
        row += 1
    for j, h in enumerate(headers):
        c = ws.cell(row=row, column=col + j, value=h)
        c.font, c.fill = Font(bold=True), hdr_fill
    for i, vals in enumerate(rows, start=row + 1):
        for j, v in enumerate(vals):
            c = ws.cell(row=i, column=col + j, value=v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if j == 0:
                c.font = Font(bold=True)
    for j in range(2, len(headers)):
        ws.column_dimensions[get_column_letter(col + j)].width = 45
        LEGEND_COLS.setdefault(ws.title, {})[col + j] = 45
    return row + len(rows) + 2

def _field_diff_counts(results, label):
    """v28d: from results like 'Different: City, Street' count how many records differ in each field."""
    from collections import Counter
    c = Counter()
    for r in results:
        if isinstance(r, str) and r.startswith("Different:"):
            for f in r.split(":", 1)[1].split(","):
                if f.strip():
                    c[f.strip()] += 1
    return [(f"{label}: {k}", v) for k, v in c.most_common()]


def fast_records(df):
    """v29: same as df.to_dict('records') (column values as Python objects), built column-wise – much faster."""
    cols = list(df.columns)
    return [dict(zip(cols, vals)) for vals in zip(*(df[c].tolist() for c in cols))] if len(df) else []


def _cell_value(v):
    """The value pandas' Excel writer would put in a cell (missing -> '', inf -> 'inf')."""
    if v is None or v is pd.NA or v is pd.NaT:
        return ""
    if isinstance(v, float):
        if v != v:
            return ""
        if v == float("inf"):
            return "inf"
        if v == float("-inf"):
            return "-inf"
    return v


def write_df(xw, df, sheet_name):
    """v29: same sheet as df.to_excel(xw, sheet_name=..., index=False), written faster for large tables:
    pandas writes the (styled) heading row, the data rows are appended in one pass. Tables with dates / times
    or few rows go through pandas unchanged."""
    import datetime as _dt
    simple = len(df) >= 2000 and all(str(t) in ("object", "str", "string", "bool", "boolean") or
                                      str(t).startswith(("int", "float", "Int", "Float")) for t in df.dtypes)
    if simple:
        for i, t in enumerate(df.dtypes):
            if str(t) == "object" and any(isinstance(v, (_dt.date, _dt.time, _dt.timedelta))
                                          for v in df.iloc[:, i].tolist()):
                simple = False
                break
    if not simple:
        df.to_excel(xw, sheet_name=sheet_name, index=False)
        return
    df.head(0).to_excel(xw, sheet_name=sheet_name, index=False)
    ws = xw.book[sheet_name]
    cols = [[_cell_value(v) for v in df.iloc[:, i].tolist()] for i in range(df.shape[1])]
    for row in zip(*cols):
        ws.append(row)


def find_files(folder: Path, stem: str, e1p=None):
    """Files whose name CONTAINS the key, newest first.
    e1p=True: only names containing 'e1p'; e1p=False: only names NOT containing 'e1p'."""
    keys = FILE_KEYS.get(stem, [stem])
    hits = [p for p in folder.iterdir()
            if p.is_file() and not p.name.startswith(("~$", "Vendor_Liveness_Check_", "."))
            and (p.suffix.lower() in (".xlsx", ".xls", ".csv", ".txt", ".tsv") or p.suffix == "")
            and any(re.search(k, p.stem.lower()) for k in keys)
            and (e1p is None or (("e1p" in p.stem.lower()) == e1p))]
    hits.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return hits


def find_file(folder: Path, stem: str, required: bool, e1p=None):
    """Single file (newest wins)."""
    hits = find_files(folder, stem, e1p)
    keys = FILE_KEYS.get(stem, [stem])
    if not hits:
        if required:
            sys.exit(f"ERROR: no {stem} file found in {folder} (file name must contain e.g. '{stem}')")
        return None
    if len(hits) > 1:
        print(f"Note: several {stem} files – using the newest: {hits[0].name}")
    return hits[0]


def _split_lines(lines, sep):
    """v29: same result as splitting every line on `sep`, stripping each cell, dropping '----' lines and padding
    short rows with '' – but done by pandas' C parser instead of a Python loop (several times faster)."""
    if not lines:
        return pd.DataFrame(dtype=str)
    counts = np.fromiter((l.count(sep) for l in lines), dtype=np.int64, count=len(lines))
    width = int(counts.max()) + 1
    raw = pd.read_csv(io.StringIO("\n".join(lines)), sep=sep, header=None, names=range(width), dtype=str,
                      quoting=csv.QUOTE_NONE, keep_default_na=False, na_filter=False, engine="c",
                      skip_blank_lines=False, escapechar=None, comment=None)
    keep = np.zeros(len(raw), dtype=bool)
    for c in raw.columns:
        v = raw[c].str.strip()
        raw[c] = v
        keep |= ~v.str.fullmatch(r"[-+ ]*").to_numpy(dtype=bool)          # a ----/+--- separator line
    if not keep.any():
        return pd.DataFrame(dtype=str)
    raw = raw[keep].reset_index(drop=True)
    return raw.iloc[:, :int(counts[keep].max()) + 1]                      # width of the kept rows only


CACHE_VERSION = 1                 # v29: bump whenever _read_table_parse changes how a file is turned into a table
USE_CACHE = "--no-cache" not in sys.argv


def _cache_file(path: Path):
    import hashlib
    return path.parent / ".vendor_check_cache" / (hashlib.sha1(str(path.resolve()).encode()).hexdigest() + ".pkl")


def read_table(path: Path) -> pd.DataFrame:
    """v29: read_table with a cache. A parsed extract is kept in <folder>/.vendor_check_cache and re-used only
    while the file is unchanged (same size and modified time) and the reader is the same version; anything else
    re-reads the file. Delete the folder or run with --no-cache to force a fresh read."""
    import pickle
    st = path.stat()
    stamp = (str(path.resolve()), st.st_size, st.st_mtime_ns, CACHE_VERSION, pd.__version__)
    cf = _cache_file(path)
    if USE_CACHE and cf.exists():
        t0 = time.perf_counter()
        try:
            with open(cf, "rb") as fh:
                saved_stamp, df = pickle.load(fh)
            if saved_stamp == stamp:
                PROG.note(f"read {path.name}: {len(df):,} rows × {df.shape[1]} columns from cache in "
                          f"{time.perf_counter() - t0:.1f}s (file unchanged)")
                FILES_READ[path] = len(df)
                return df.copy()
        except Exception:                                                  # noqa: BLE001 – unreadable cache: re-read
            pass
    df = _read_table_parse(path)
    if USE_CACHE:
        try:
            cf.parent.mkdir(exist_ok=True)
            tmp = cf.with_suffix(".tmp")
            with open(tmp, "wb") as fh:
                pickle.dump((stamp, df), fh, protocol=pickle.HIGHEST_PROTOCOL)
            tmp.replace(cf)
        except Exception:                                                  # noqa: BLE001 – cache is optional
            pass
    return df


def _read_table_parse(path: Path) -> pd.DataFrame:
    """Read xlsx/csv/SE16N text export; find the header row; all values as text."""
    t_read = time.perf_counter()
    if path.suffix.lower() in (".xlsx", ".xls"):
        raw = pd.read_excel(path, header=None, dtype=str)
    else:
        data = path.read_bytes()
        if data[:2] in (b"\xff\xfe", b"\xfe\xff") or data[:200].count(b"\x00") > 20:
            text = data.decode("utf-16", errors="replace")          # SAP "Unicode" export
        else:
            try:
                text = data.decode("utf-8-sig")
            except UnicodeDecodeError:
                text = data.decode("cp1252", errors="replace")      # SAP default codepage export
        lines = [l for l in text.splitlines() if l.strip()]
        sep = "\t" if sum(l.count("\t") for l in lines[:20]) else ("|" if "|" in text else (";" if text.count(";") > text.count(",") else ","))
        raw = _split_lines(lines, sep)
    raw = raw.fillna("")
    # header = first row with >= 2 recognisable column names
    known = {a for v in list(ALIASES.values()) + list(LIVE_ALIASES.values()) + list(ORG_ALIASES.values()) for a in v}
    hdr = None
    for i in range(min(30, len(raw))):
        cells = {nkey(c) for c in raw.iloc[i]}
        if len(cells & {nkey(k) for k in known}) >= 2:
            hdr = i
            break
    if hdr is None:                      # no heading row (e.g. a pasted error list): keep every row
        df = raw.copy()
        df.columns = [f"col{i + 1}" for i in range(raw.shape[1])]
    else:
        df = raw.iloc[hdr + 1:].copy()
        df.columns = [str(c).strip() for c in raw.iloc[hdr]]
    df = df.iloc[:, [i for i, c in enumerate(df.columns) if c]]   # drop unnamed columns (by position: names can repeat)
    # v20: vectorised (was a row-by-row apply – the slowest part of the script). Same rules:
    # drop rows that are empty, and rows that repeat the heading (spool / list exports repeat it on every page)
    # v23a: checked column by column - one text array for the whole table needed GBs for large extracts (LFB1)
    if len(df) and df.shape[1]:
        blank = np.ones(len(df), dtype=bool)
        repeat = np.ones(len(df), dtype=bool)
        for i, h in enumerate(df.columns):
            col = df.iloc[:, i].astype(str).str.strip()
            blank &= (col == "").to_numpy(dtype=bool)
            repeat &= (col == str(h).strip()).to_numpy(dtype=bool)
        df = df[~(blank | repeat)]
    t = time.perf_counter() - t_read
    PROG.note(f"read {path.name}: {len(df):,} rows × {df.shape[1]} columns in {t:.1f}s")
    FILES_READ[path] = len(df)
    return df.reset_index(drop=True)


@lru_cache(maxsize=None)        # v20: each distinct value is worked out once
def nkey(x):
    return re.sub(r"[^a-z0-9]", "", str(x).lower())


def pick(df: pd.DataFrame, key: str, required=True, aliases=None):
    names = aliases or ALIASES[key]
    low, count = {}, {}
    for c in df.columns:
        low.setdefault(nkey(c), c)
        count[nkey(c)] = count.get(nkey(c), 0) + 1
    for a in names:
        if nkey(a) in low and count[nkey(a)] == 1:      # skip ambiguous headings (e.g. several 'S')
            return low[nkey(a)]
    if required:
        hint = ("\nTip: in SE16N untick Output for every column except PersNo., Start Date, End Date and "
                "Employment status (STAT2), so the status column is the only one called 'S'." if key == "stat2" else "")
        sys.exit(f"ERROR: could not find a '{key}' column. Columns found: {list(df.columns)}{hint}\n"
                 f"Rename the column to one of: {names}")
    return None


@lru_cache(maxsize=None)        # v20: each distinct value is worked out once
def norm_pernr(x):
    s = re.sub(r"\D", "", str(x))
    return s.lstrip("0")          # all zeros (empty NUMC field) -> blank


@lru_cache(maxsize=None)        # v20: each distinct value is worked out once
def norm_vendor(x):
    s = str(x).strip().upper()
    return s.lstrip("0") if s.isdigit() else s


@lru_cache(maxsize=None)        # v20: each distinct value is worked out once
def norm_cocd(x):
    return str(x).strip().upper()


@lru_cache(maxsize=None)        # v20: each distinct value is worked out once
def to_date(s):
    s = str(s).strip()
    if s in ("", "nan", "None"):
        return pd.NaT
    if s.startswith("9999"):                       # 9999-12-31 / 99991231
        return pd.Timestamp("2262-04-11")
    if re.fullmatch(r"\d{2}[./]\d{2}[./]9999", s):
        return pd.Timestamp("2262-04-11")
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%d.%m.%Y", "%m/%d/%Y", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return pd.Timestamp(datetime.strptime(s, fmt))
        except ValueError:
            pass
    return pd.to_datetime(s, errors="coerce")


@lru_cache(maxsize=None)        # v20: each distinct value is worked out once
def is_x(v):
    return str(v).strip().upper() in ("X", "TRUE", "YES", "Y", "1")


# ---------------------------------------------------------------- RPRAPA00 variants (SE38 variant print)
def read_variants(path: Path):
    """Parse a text dump of all RPRAPA00 variants ('Variant X of report RPRAPA00' blocks).
    Returns a DataFrame: Variant, Mode, CREA_CC, Bank subtype, Address subtype, NO_9_OK, Company codes, Session."""
    txt = path.read_bytes().decode("utf-8", errors="replace")
    blocks = re.split(r"(?m)^Variant (\S.*?) of report RPRAPA00\s*$", txt)
    multi = ("Company Code", "Employment status")
    labels = sorted(["Employment status", "Company Code", "Personnel area", "Subtype Address", "Subtype Bank Details",
                     "NO_9_OK", "Initial setup", "CREA_CC", "Update", "Change acc.to HR master record",
                     "Change acc. to HR Master Rec..", "Lock", "Unlock", "Vendor", "...Name of batch input session",
                     "Test run", "File name", "Create work file only"], key=len, reverse=True)
    rows = []
    for i in range(1, len(blocks), 2):
        d, cur = {"Variant": blocks[i].strip()}, None
        for raw in blocks[i + 1].splitlines():
            ln = raw.strip()
            if not ln:
                continue
            hit = next((lb for lb in labels if ln == lb or ln.startswith(lb + " ")), None)
            if hit:
                cur = hit
                d.setdefault(hit, ln[len(hit):].strip())
            elif cur in multi and re.fullmatch(r"[A-Z0-9]{1,12}", ln):
                d[cur] = (d.get(cur, "") + "," + ln).strip(",")
            else:
                cur = None
        rows.append(d)
    v = pd.DataFrame(rows).fillna("")
    for c in ("Initial setup", "Update", "Change acc.to HR master record", "Change acc. to HR Master Rec..", "Lock",
              "CREA_CC", "Subtype Bank Details", "Subtype Address", "NO_9_OK", "Company Code", "Test run",
              "...Name of batch input session", "File name", "Create work file only"):
        if c not in v:
            v[c] = ""
    v["Mode"] = [("CREATE" if a == "X" else "REFRESH" if b == "X" else "CHANGE" if c == "X" else
                  "DAILY" if d == "X" else "LOCK" if e == "X" else "?")
                 for a, b, c, d, e in zip(v["Initial setup"], v["Update"], v["Change acc.to HR master record"],
                                          v["Change acc. to HR Master Rec.."], v["Lock"])]
    return v.rename(columns={"Subtype Bank Details": "Bank subtype", "Subtype Address": "Address subtype",
                             "Company Code": "Company codes", "...Name of batch input session": "Session"})


# ---------------------------------------------------------------- v24: Dashboard tab
# Layout and styling follow Vendor_Liveness_Dashboard.xlsx (Segoe UI, KPI cards, numbered sections, blue bar charts).
# Counts on the Dashboard are COUNTIF formulas on 'Missing Vendors Detail': change 'Specific issue' / 'Issue group'
# there and the Dashboard and charts follow.
COUNTRY_NAMES = {'AD': 'Andorra', 'AE': 'United Arab Emirates', 'AF': 'Afghanistan', 'AG': 'Antigua and Barbuda',
    'AI': 'Anguilla', 'AL': 'Albania', 'AM': 'Armenia', 'AO': 'Angola', 'AQ': 'Antarctica', 'AR': 'Argentina',
    'AS': 'American Samoa', 'AT': 'Austria', 'AU': 'Australia', 'AW': 'Aruba', 'AX': 'Åland Islands',
    'AZ': 'Azerbaijan', 'BA': 'Bosnia and Herzegovina', 'BB': 'Barbados', 'BD': 'Bangladesh', 'BE': 'Belgium',
    'BF': 'Burkina Faso', 'BG': 'Bulgaria', 'BH': 'Bahrain', 'BI': 'Burundi', 'BJ': 'Benin',
    'BL': 'Saint Barthélemy', 'BM': 'Bermuda', 'BN': 'Brunei', 'BO': 'Bolivia', 'BQ': 'Bonaire', 'BR': 'Brazil',
    'BS': 'Bahamas', 'BT': 'Bhutan', 'BV': 'Bouvet Island', 'BW': 'Botswana', 'BY': 'Belarus', 'BZ': 'Belize',
    'CA': 'Canada', 'CC': 'Cocos (Keeling) Islands', 'CD': 'Congo (DR)', 'CF': 'Central African Republic',
    'CG': 'Congo (Republic)', 'CH': 'Switzerland', 'CI': "Cote d'Ivoire", 'CK': 'Cook Islands', 'CL': 'Chile',
    'CM': 'Cameroon', 'CN': 'China', 'CO': 'Colombia', 'CR': 'Costa Rica', 'CU': 'Cuba', 'CV': 'Cabo Verde',
    'CW': 'Curaçao', 'CX': 'Christmas Island', 'CY': 'Cyprus', 'CZ': 'Czechia', 'DE': 'Germany', 'DJ': 'Djibouti',
    'DK': 'Denmark', 'DM': 'Dominica', 'DO': 'Dominican Republic', 'DZ': 'Algeria', 'EC': 'Ecuador',
    'EE': 'Estonia', 'EG': 'Egypt', 'EH': 'Western Sahara', 'ER': 'Eritrea', 'ES': 'Spain', 'ET': 'Ethiopia',
    'FI': 'Finland', 'FJ': 'Fiji', 'FK': 'Falkland Islands (Malvinas)', 'FM': 'Micronesia', 'FO': 'Faroe Islands',
    'FR': 'France', 'GA': 'Gabon', 'GB': 'United Kingdom', 'GD': 'Grenada', 'GE': 'Georgia', 'GF': 'French Guiana',
    'GG': 'Guernsey', 'GH': 'Ghana', 'GI': 'Gibraltar', 'GL': 'Greenland', 'GM': 'Gambia', 'GN': 'Guinea',
    'GP': 'Guadeloupe', 'GQ': 'Equatorial Guinea', 'GR': 'Greece',
    'GS': 'South Georgia and the South Sandwich Islands', 'GT': 'Guatemala', 'GU': 'Guam', 'GW': 'Guinea-Bissau',
    'GY': 'Guyana', 'HK': 'Hong Kong', 'HM': 'Heard Island and McDonald Islands', 'HN': 'Honduras',
    'HR': 'Croatia', 'HT': 'Haiti', 'HU': 'Hungary', 'ID': 'Indonesia', 'IE': 'Ireland', 'IL': 'Israel',
    'IM': 'Isle of Man', 'IN': 'India', 'IO': 'British Indian Ocean Territory', 'IQ': 'Iraq', 'IR': 'Iran',
    'IS': 'Iceland', 'IT': 'Italy', 'JE': 'Jersey', 'JM': 'Jamaica', 'JO': 'Jordan', 'JP': 'Japan', 'KE': 'Kenya',
    'KG': 'Kyrgyzstan', 'KH': 'Cambodia', 'KI': 'Kiribati', 'KM': 'Comoros', 'KN': 'Saint Kitts and Nevis',
    'KP': 'North Korea', 'KR': 'South Korea', 'KW': 'Kuwait', 'KY': 'Cayman Islands', 'KZ': 'Kazakhstan',
    'LA': 'Laos', 'LB': 'Lebanon', 'LC': 'Saint Lucia', 'LI': 'Liechtenstein', 'LK': 'Sri Lanka', 'LR': 'Liberia',
    'LS': 'Lesotho', 'LT': 'Lithuania', 'LU': 'Luxembourg', 'LV': 'Latvia', 'LY': 'Libya', 'MA': 'Morocco',
    'MC': 'Monaco', 'MD': 'Moldova', 'ME': 'Montenegro', 'MF': 'Saint Martin (French part)', 'MG': 'Madagascar',
    'MH': 'Marshall Islands', 'MK': 'North Macedonia', 'ML': 'Mali', 'MM': 'Myanmar', 'MN': 'Mongolia',
    'MO': 'Macao', 'MP': 'Northern Mariana Islands', 'MQ': 'Martinique', 'MR': 'Mauritania', 'MS': 'Montserrat',
    'MT': 'Malta', 'MU': 'Mauritius', 'MV': 'Maldives', 'MW': 'Malawi', 'MX': 'Mexico', 'MY': 'Malaysia',
    'MZ': 'Mozambique', 'NA': 'Namibia', 'NC': 'New Caledonia', 'NE': 'Niger', 'NF': 'Norfolk Island',
    'NG': 'Nigeria', 'NI': 'Nicaragua', 'NL': 'Netherlands', 'NO': 'Norway', 'NP': 'Nepal', 'NR': 'Nauru',
    'NU': 'Niue', 'NZ': 'New Zealand', 'OM': 'Oman', 'PA': 'Panama', 'PE': 'Peru', 'PF': 'French Polynesia',
    'PG': 'Papua New Guinea', 'PH': 'Philippines', 'PK': 'Pakistan', 'PL': 'Poland',
    'PM': 'Saint Pierre and Miquelon', 'PN': 'Pitcairn', 'PR': 'Puerto Rico', 'PS': 'Palestine', 'PT': 'Portugal',
    'PW': 'Palau', 'PY': 'Paraguay', 'QA': 'Qatar', 'RE': 'Réunion', 'RO': 'Romania', 'RS': 'Serbia',
    'RU': 'Russia', 'RW': 'Rwanda', 'SA': 'Saudi Arabia', 'SB': 'Solomon Islands', 'SC': 'Seychelles',
    'SD': 'Sudan', 'SE': 'Sweden', 'SG': 'Singapore', 'SH': 'Saint Helena', 'SI': 'Slovenia',
    'SJ': 'Svalbard and Jan Mayen', 'SK': 'Slovakia', 'SL': 'Sierra Leone', 'SM': 'San Marino', 'SN': 'Senegal',
    'SO': 'Somalia', 'SR': 'Suriname', 'SS': 'South Sudan', 'ST': 'Sao Tome and Principe', 'SV': 'El Salvador',
    'SX': 'Sint Maarten (Dutch part)', 'SY': 'Syria', 'SZ': 'Eswatini', 'TC': 'Turks and Caicos Islands',
    'TD': 'Chad', 'TF': 'French Southern Territories', 'TG': 'Togo', 'TH': 'Thailand', 'TJ': 'Tajikistan',
    'TK': 'Tokelau', 'TL': 'Timor-Leste', 'TM': 'Turkmenistan', 'TN': 'Tunisia', 'TO': 'Tonga', 'TR': 'Turkey',
    'TT': 'Trinidad and Tobago', 'TV': 'Tuvalu', 'TW': 'Taiwan', 'TZ': 'Tanzania', 'UA': 'Ukraine', 'UG': 'Uganda',
    'UM': 'United States Minor Outlying Islands', 'US': 'United States', 'UY': 'Uruguay', 'UZ': 'Uzbekistan',
    'VA': 'Holy See (Vatican City State)', 'VC': 'Saint Vincent and the Grenadines', 'VE': 'Venezuela',
    'VG': 'Virgin Islands', 'VI': 'Virgin Islands', 'VN': 'Vietnam', 'VU': 'Vanuatu', 'WF': 'Wallis and Futuna',
    'WS': 'Samoa', 'YE': 'Yemen', 'YT': 'Mayotte', 'ZA': 'South Africa', 'ZM': 'Zambia', 'ZW': 'Zimbabwe'}

# SM35 'Reason For Failure' text -> (Issue group, Specific issue, Suggested issue type). First match wins.
REASON_RULES = [
    (r"payment method\s+\S+\s+is not defined", "Payment method", "Payment method not configured for country", "Config"),
    (r"orgassig|several required", "Missing required fields", "Several required fields missing (org/address/bank)",
     "Master Data"),
    (r"payment method", "Missing required fields", "Payment method not maintained", "Master Data"),
    (r"reference vendor", "Vendor creation setup", "Reference vendor / company code missing in E1P", "Config"),
    (r"region\s+\S+\s+is not defined", "Address / region", "Region not defined for country", "Config"),
    (r"postal code", "Address / region", "Postal code format invalid for country", "Master Data"),
    (r"address information", "Missing required fields", "Address information missing", "Master Data"),
    (r"already exists|different pernr", "Duplicate / existing vendor", "Vendor already exists / linked to other PERNR",
     "Master Data"),
    (r"bank data does not exist|bank key .*not found", "Banking details", "Bank key not found in E1P bank directory",
     "To be confirmed"),
    (r"enter bank key|bank key missing", "Banking details", "Bank key missing", "Master Data"),
    (r"bank acct|account n", "Banking details", "Bank account number format invalid", "Master Data"),
    (r"\bin t\d{3}\b|check entry", "Vendor creation setup", "Config table entry missing (T-table)", "Config"),
    (r"jurisdiction", "Tax", "Tax jurisdiction code not determined", "To be confirmed"),
    (r"tax code", "Tax", "Tax code length invalid", "Master Data"),
    (r"variant", "Vendor creation setup", "Batch variant missing company code", "Config"),
]
REASON_OTHER = ("Other", "Other - see Reason For Failure", "To be confirmed")
# script cause (code at the start of 'Cause') -> (Issue group, Specific issue, Suggested issue type)
CAUSE_RULES = {
    "0": ("Employee not active", "Leaver / not active in H1P", "No action"),
    "1": ("Duplicate / existing vendor", "Vendor blocked / flagged for deletion", "Master Data"),
    "1a": ("Company code / scope", "Company code not in E1P", "Config"),
    "1b": ("Vendor creation setup", "Company code in no RPRAPA00 CREATE variant", "Config"),
    "2": ("HR interface (IDoc/ALE)", "Employee not in E1P HR copy", "Config"),
    "3a": ("Company code / scope", "Vendor exists in the E1P company code (mapping)", "Config"),
    "3b": ("Company code / scope", "Vendor sits in another E1P company code (mapping)", "Config"),
    "4": ("HR interface (IDoc/ALE)", "E1P employment status differs from H1P", "Config"),
    "5": ("Company code / scope", "Company code has no employee vendors (setup/scope)", "Config"),
    "6": ("Address / region", "No permanent address in HR", "Master Data"),
    "6b": ("Banking details", "No bank details in HR (bank infotype)", "Master Data"),
    "6c": ("Future dated", "Bank / address future dated - vendor expected later", "No action"),
    "7": ("Address / region", "City missing in address", "Master Data"),
    "7b": ("Pre-create check", "Data will fail vendor creation (pre-create check)", "To be confirmed"),
    "8": ("Ready to create", "HR data OK - vendor not yet created", "Ready to create"),
}
CAUSE_OTHER = ("Not classified", "No cause found", "To be confirmed")
DETAIL = "Missing Vendors Detail"
DASH_SHEETS = ("Dashboard", "chart_data", "Notes & Method", "Categories explained")       # left out of the general sheet formatting


def creation_status(s):
    t = str(s).strip().lower()
    if t in ("", "nan", "none", "n/a"):
        return "Not attempted"
    if "unsuccess" in t or "fail" in t or "error" in t:
        return "Unsuccessful"
    if "success" in t or "created" in t:
        return "Successful"
    return "Not attempted"


def classify(status, cause, reason):
    """(Cause / Reason, Issue group, Specific issue, Suggested issue type) for one missing vendor."""
    cause, reason = str(cause).strip(), str(reason).strip()
    reason = "" if reason.lower() in ("nan", "none", "n/a") else reason
    if status == "Successful":
        return "OK", "Created successfully", "Created successfully", "OK"
    if status == "Unsuccessful" and reason:
        low = reason.lower()
        hit = next((r[1:] for r in REASON_RULES if re.search(r[0], low)), REASON_OTHER)
        return (reason,) + hit
    m = re.match(r"^(\d+[a-z]?)\s", cause)
    return (cause or "(no cause)",) + (CAUSE_RULES.get(m.group(1), CAUSE_OTHER) if m else CAUSE_OTHER)



# v28: one place that explains every category in the workbook
CATEGORIES = [
    # (category, where you see it, what it means, how the script decided it (extract + rule), what to do)
    ("SECTION", "Requirement group (sheet 'Active in scope', Dashboard)"),
    ("Main – other EE groups", "Requirement group",
     "The employees the question is about: every active employee in a live ITT company code except the groups below.",
     "H1P PA0001 record valid today (BEGDA ≤ today ≤ ENDDA): employee group PERSG not 1, 2 or 9, company code not SLB8, "
     "not an IS PERNR.", "Count and follow up the ones whose Vendor status is not OK."),
    ("Known – EE group 1 / 2", "Requirement group",
     "International Mobile (1) and Intl Commuter (2). People Connect does not force an address for them (rule M0240), "
     "so missing vendors are expected and handled separately.", "H1P PA0001-PERSG = 1 or 2.", "Shown for reference only."),
    ("Excluded – EE group 9 / controlling area SLB8", "Requirement group",
     "Employees who don't need an employee vendor (External/Contract, or controlling area SLB8).",
     "H1P PA0001-PERSG = 9, or H1P PA0001-KOKRS (controlling area) = SLB8 (record valid today).", "None – left out of all stats."),
    ("Skipped – IS PERNR", "Requirement group",
     "International-staff PERNR (company codes BMHR/BM51). The person's local PERNR carries the vendor.",
     "H1P PA0001-BUKRS is an IS company code.", "None – see 'IS PERNRs (skipped)'."),

    ("SECTION", "Vendor status (sheet 'Active in scope')"),
    ("OK", "Vendor status",
     "An employee vendor exists in the company code the employee needs it in.",
     "E1P LFB1 has a row with LFB1-PERNR = this PERNR and BUKRS = the needed company code (IT0017 travel company "
     "code if maintained, else IT0001). LFB1-PERNR is the link RPRAPA00 itself uses to find the vendor.", "None."),
    ("Vendor only in other company code(s)", "Vendor status; sheet 'Vendor in other CoCd'",
     "The person HAS an employee vendor, but not in the company code they need it in now. Typical after a transfer: "
     "the vendor still sits in the old company code and was never extended to the new one.",
     "E1P LFB1 has rows with LFB1-PERNR = this PERNR, but none with BUKRS = the needed company code. Column 'Vendor "
     "exists in company codes' shows where it is.",
     "Check 'CREA_CC would extend it?': if the new company code is in a CREATE variant, the next run should extend "
     "the vendor; if not, the company code needs adding to a variant (or the vendor extended manually by VMD)."),
    ("Missing – no employee vendor at all", "Vendor status",
     "No vendor anywhere for this PERNR.", "E1P LFB1 has no row with LFB1-PERNR = this PERNR in any company code.",
     "Read 'Cause (if not OK)'."),
    ("Multiple vendors in company code", "Vendor status; sheet 'Duplicate vendors'",
     "More than one vendor is linked to the PERNR in the same company code – ITT error 'Multiple vendor IDs exist'.",
     "E1P LFB1: 2+ vendor numbers with the same PERNR + BUKRS (often old E+GIN and new EV+PERNR).",
     "VMD/FI to unlink or block the old one."),
    ("Vendor exists but posting block / deletion flag", "Vendor status",
     "The vendor exists but can't be used.", "E1P LFB1-SPERR (posting block) or LOEVM (deletion flag) set.",
     "Check with VMD whether the block is intended."),

    ("SECTION", "Cause (if not OK) – checked in this order, first match wins (sheet 'At risk')"),
    ("0 Leaver / not active in H1P", "Cause", "The employee isn't active, so no vendor is expected.",
     "H1P PA0000 employment status (record valid today) is not 3 (active).", "Probably none."),
    ("1 Vendor blocked / flagged for deletion", "Cause", "See 'Vendor exists but …' above.",
     "E1P LFB1-SPERR / LOEVM.", "VMD."),
    ("1a Company code does not exist in E1P", "Cause",
     "The company code isn't set up in E1P at all, so E1P can never hold a vendor for it.",
     "Company code not in E1P T001 extract.", "Confirm whether the company code is in scope for E1P employee vendors."),
    ("1b Company code not in any RPRAPA00 CREATE variant", "Cause",
     "E1P knows the company code, but no vendor-creation run covers it, so vendors are never created.",
     "Company code not in any EE_INI_WF_* variant (RPRAPA00 variant extract, fields company code / CREA_CC).",
     "Config: add the company code to a CREATE variant."),
    ("2 Not in E1P HR copy (IDoc/ALE)", "Cause",
     "The employee never arrived in E1P's copy of the HR data, so RPRAPA00 (which reads E1P) can't see them.",
     "PERNR in H1P PA0001 but not in the E1P PA0001 extract.", "Check HRMD_A IDocs (H1P WE02/SM58, E1P WE02)."),
    ("3a / 3b E1P has another company code", "Cause",
     "E1P's HR copy shows a different company code than H1P – vendor exists there (3a) or not (3b).",
     "E1P PA0001-BUKRS (valid today) ≠ H1P PA0001-BUKRS; 3a if E1P LFB1 has the PERNR in E1P's company code.",
     "Company code mapped differently (e.g. NONL), or the latest IDoc hasn't been applied."),
    ("4 E1P employment status differs", "Cause", "E1P still thinks the employee is (in)active differently from H1P.",
     "E1P PA0000 status ≠ H1P PA0000 status, or no E1P PA0000 record.", "Check the HRMD_A IDoc."),
    ("5 Company code has no employee vendors at all", "Cause",
     "Nobody in this company code has an employee vendor – a setup/scope gap, not an individual problem.",
     "E1P LFB1 has no employee vendors (EV/E…) for the company code.", "Scope/config."),
    ("6c Bank/address future dated", "Cause", "The data exists but only starts later; the vendor will follow.",
     "E1P PA0006 sub 1 / PA0009 sub 2 records exist but all start after today.", "None – recheck after that date."),
    ("6 No permanent address", "Cause", "RPRAPA00 skips employees without IT0006 subtype 1.",
     "No E1P PA0006 subtype 1 record valid today.", "Data: maintain the address in People Connect."),
    ("6b No bank details", "Cause", "RPRAPA00 skips employees without IT0009 subtype 2.",
     "No E1P PA0009 subtype 2 record valid today.", "Data: maintain payment info in People Connect."),
    ("7 City missing in address", "Cause", "The vendor create (XK01) rejects an address without a city.",
     "E1P PA0006 sub 1 valid today has an empty city (ORT01).", "Data."),
    ("7b Data will fail vendor creation", "Cause; sheet 'Pre-create risks'",
     "The data is there but XK01 would reject it (postal code, region, bank key/account, payment method, template "
     "vendor, vendor number already taken).",
     "HR values checked against E1P config extracts (T005, T005S, BNKA, T042Z, T012, template vendors in LFB1) and "
     "the team's SM35 findings.", "Fix the value named in 'Pre-create risks'."),
    ("8 HR data looks fine", "Cause",
     "Nothing in the extracts explains it – the problem is on the job side.",
     "All the checks above passed.",
     "Check the vendor job (S01 spool, S02 job log, SM35 session). Known job-side cause: S01 and S02 of a chain run "
     "on different servers, so S02 reads an older work file."),

    ("SECTION", "H1P vs E1P comparisons (sheets 'Bank H1P vs E1P', 'Address H1P vs E1P', columns in 'Active in scope')"),
    ("Same", "Bank / Address H1P vs E1P", "E1P's copy matches H1P.",
     "H1P and E1P PA0009 sub 2 / PA0006 (record valid today) compared field by field.", "None."),
    ("Different: <fields>", "Bank / Address H1P vs E1P",
     "E1P has the record but some fields differ – usually a later H1P change that didn't replicate.",
     "Same comparison; the differing field names are listed (values masked).", "Check the HRMD_A IDoc for the change."),
    ("Missing in E1P", "Bank / Address H1P vs E1P", "H1P has the record, E1P doesn't – it never replicated.",
     "Record valid today in H1P, none in E1P.", "Check HRMD_A IDocs (SM58 'Transaction executing' is a known cause)."),
]


def write_categories(xw):
    """v28: sheet 'Categories explained' – meaning, how decided, what to do, for every category."""
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = xw.book.create_sheet("Categories explained")
    hdr = ["Category / value", "Where you see it", "What it means", "How the script decided it (extract + rule)",
           "What to do"]
    ws.append(hdr)
    for c in ws[1]:
        c.font = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDEBF7")
    for row in CATEGORIES:
        if row[0] == "SECTION":
            ws.append([row[1]])
            r = ws.max_row
            ws.cell(r, 1).font = Font(bold=True)
            for col in range(1, 6):
                ws.cell(r, col).fill = fill
        else:
            ws.append(list(row))
    for col, w in zip("ABCDE", (38, 28, 55, 65, 45)):
        ws.column_dimensions[col].width = w
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    PROG.note("sheet 'Categories explained': %d categories" % sum(1 for r in CATEGORIES if r[0] != "SECTION"))


def write_dashboard(xw, active_scope):
    """Sheets 'Dashboard' + 'Missing Vendors Detail' (first two tabs) and hidden 'Error Mapping',
    'Notes & Method', 'chart_data'."""
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart.data_source import NumFmt
    from openpyxl.chart.label import DataLabelList
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.chart.text import RichText, Text
    from openpyxl.chart.title import Title
    from openpyxl.drawing.line import LineProperties
    from openpyxl.drawing.text import (CharacterProperties, Paragraph, ParagraphProperties, RegularTextRun,
                                       RichTextProperties)
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    FONT, INK, MUTED = "Segoe UI", "191919", "666666"
    card_fill = PatternFill("solid", fgColor="F7F7F7")
    card_side, rule = Side(style="thin", color="D9D9D9"), Side(style="thin", color="C2C2C2")

    # ---- detail: one row per active in-scope employee with no employee vendor at all
    ms = active_scope[active_scope["Vendor status"].astype(str).str.startswith("Missing")]
    status = [creation_status(s) for s in ms["Team: vendor creation status"]]
    cls = [classify(s, c, r) for s, c, r in zip(status, ms["Cause (if not OK)"], ms["Team: reason for failure"])]
    det = pd.DataFrame({
        "PERNR": ms["PERNR"].values, "GIN": ms["GIN (PA0709)"].values, "Company code": ms["Company code"].values,
        "Country": ms["Country"].fillna("").astype(str).values, "Vendor status": ms["Vendor status"].values,
        "Creation status": status, "Cause (original)": ms["Cause (if not OK)"].values,
        "Reason For Failure (original)": ms["Team: reason for failure"].values,
        "Cause / Reason": [c[0] for c in cls], "Issue group": [c[1] for c in cls],
        "Specific issue": [c[2] for c in cls], "Suggested issue type (unconfirmed)": [c[3] for c in cls],
        "Notes": "",
        # v27 (columns N, O – the Dashboard formulas filter on them)
        "EE group": ms["EE group"].astype(str).replace({"": "(blank)", "nan": "(blank)", "None": "(blank)"}).values
                    if "EE group" in ms else "(blank)",
        "Requirement group": ms["Requirement group"].values if "Requirement group" in ms else REQ_MAIN,
        # v28g: filter columns (P-S) and the Live-filter flag (T) the Dashboard counts on
        "EE subgroup": ms["EE subgroup"].astype(str).values if "EE subgroup" in ms else "",
        "Controlling area": ms["Controlling area"].astype(str).values if "Controlling area" in ms else "",
        "Cost center": ms["Cost center"].astype(str).values if "Cost center" in ms else "",
        "IS PERNR (BMHR/BM51)": ms["IS PERNR (BMHR/BM51)"].values if "IS PERNR (BMHR/BM51)" in ms else "No",
    })
    # live filter panel on the Dashboard (cells fixed here so the formulas can point at them)
    _eeg_vals = sorted(set(det["EE group"]) | set(active_scope["EE group"].astype(str)
                       .replace({"": "(blank)", "nan": "(blank)", "None": "(blank)"}) if "EE group" in active_scope
                       else set(det["EE group"])), key=lambda x: (len(x), x))
    _kok_vals = sorted(EXCLUDE_KOKRS)
    P_IS = 13                                           # row of the IS PERNR switch (column O)
    P_E0, P_E1 = P_IS + 1, P_IS + len(_eeg_vals)        # EE-group rows
    # v28h/i: typed lists (mode + comma-separated values); controlling area defaults to 'Exclude these: SLB8'
    P_TXT = [("Controlling area", P_E1 + 3), ("Company code", P_E1 + 4), ("Country", P_E1 + 5),
             ("Cost center", P_E1 + 6)]
    P_END = P_E1 + 6

    def txt_ok(x, r, prow):
        """Typed-list filter: mode in N (All / Only these / Exclude these), comma-separated values in O."""
        D = "Dashboard!"
        lst = f'","&SUBSTITUTE(SUBSTITUTE({D}$O${prow}," ",""),";",",")&","'
        return (f'OR({D}$N${prow}="All",TRIM({D}$O${prow})="",'
                f'IF({D}$N${prow}="Only these",1,0)=IF(ISNUMBER(SEARCH(","&{x}{r}&",",{lst})),1,0))')

    def inview(r, e, k, i, c, n, t):
        """Excel formula: 1 if the row is in the current Live-filter view, else 0."""
        D = "Dashboard!"
        return (f'=IF(AND(OR({i}{r}<>"Yes",{D}$O${P_IS}="Include"),'
                f'IFERROR(INDEX({D}$O${P_E0}:$O${P_E1},MATCH({e}{r},{D}$N${P_E0}:$N${P_E1},0)),"Include")="Include",'
                + ",".join(txt_ok(x, r, pr) for x, (_, pr) in zip((k, c, n, t), P_TXT)) + "),1,0)")
    det["In current view (Dashboard filters)"] = [inview(r, "N", "Q", "S", "C", "D", "R") for r in range(2, len(det) + 2)]
    LEGEND_COLS.setdefault(DETAIL, {})[det.columns.get_loc("In current view (Dashboard filters)") + 1] = 14
    write_df(xw, det, DETAIL)
    det_all = det
    det = det_all[det_all["Requirement group"] == REQ_MAIN]          # v27: sections 1-7 count the main group
    PROG.note("sheet '%s': %s rows" % (DETAIL, format(len(det), ",")))
    team_data = ms["Team: vendor creation status"].astype(str).str.strip().replace("nan", "").ne("").any()

    # ---- hidden: raw text -> category, and how the workbook was built
    src = ["Reason For Failure" if s == "Unsuccessful" and str(r).strip() not in ("", "nan") else "Cause (if not OK)"
           for s, r in zip(det["Creation status"], det["Reason For Failure (original)"])]
    emap = (det.assign(**{"Source column": src})
            .groupby(["Source column", "Cause / Reason", "Issue group", "Specific issue",
                      "Suggested issue type (unconfirmed)"]).size().reset_index(name="Rows")
            .rename(columns={"Cause / Reason": "Raw text in source"})
            .sort_values(["Source column", "Rows"], ascending=[False, False]))
    write_df(xw, emap, "Error Mapping")
    xw.sheets["Error Mapping"].sheet_state = "hidden"
    notes = [
        "How this workbook was built",
        "Source: this run's 'Active in scope' sheet (all active employees in live ITT company codes, each with a "
        "Requirement group). The detail tab lists missing vendors of every group; the Dashboard cards and sections "
        "B, 1-7 count only the main group (column O = 'Main – other EE groups'); section A shows all groups.",
        f"'{DETAIL}' holds every row with Vendor status = 'Missing - no employee vendor at all' (missing in E1P).",
        "",
        "Final Cause / Reason (combined column)",
        "Creation status = Unsuccessful  ->  the team's Reason For Failure is used (falls back to Cause if no reason).",
        "Creation status = Successful    ->  'OK'.",
        "Creation status blank           ->  'Not attempted'; the script's Cause is used.",
        "Creation status / Reason For Failure come from the team's SM35 findings (read by precreate_checks.py).",
        "",
        "Why sections 3 and 6 are separate",
        "Section 3 = vendors run through SM35 that failed: the reason is the actual SM35 error message.",
        "Section 6 = vendors not yet run through SM35: only the script's Cause explains why the vendor is missing.",
        "",
        "Categorisation",
        "Each raw text is matched to a Specific issue and rolled up to an Issue group (tab 'Error Mapping').",
        "Suggested issue type (Master Data / Config / To be confirmed / Ready to create) is only a suggestion.",
        f"To re-classify, change Specific issue / Issue group on '{DETAIL}' - the Dashboard formulas update.",
    ]
    pd.DataFrame({"How this workbook was built": notes[1:]}).to_excel(xw, sheet_name="Notes & Method", index=False)
    xw.sheets["Notes & Method"].sheet_state = "hidden"
    xw.sheets["Notes & Method"].column_dimensions["A"].width = 120

    # ---- v28g: hidden 'live_pop' – active employees per filter combination and vendor status
    _rep = {"": "(blank)", "nan": "(blank)", "None": "(blank)"}
    _pop = pd.DataFrame({
        "EE group": active_scope["EE group"].astype(str).replace(_rep) if "EE group" in active_scope else "(blank)",
        "Controlling area": active_scope["Controlling area"].astype(str) if "Controlling area" in active_scope else "",
        "IS PERNR": active_scope["IS PERNR (BMHR/BM51)"] if "IS PERNR (BMHR/BM51)" in active_scope else "No",
        "Vendor status": active_scope["Vendor status"].astype(str),
        "Company code": active_scope["Company code"].astype(str),
        "Country": active_scope["Country"].fillna("").astype(str),
        "Cost center": active_scope["Cost center"].astype(str) if "Cost center" in active_scope else ""})
    _pop = _pop.groupby(list(_pop.columns)).size().reset_index(name="Employees")
    _pop["In view"] = [inview(r, "A", "B", "C", "E", "F", "G") for r in range(2, len(_pop) + 2)]
    _pop.to_excel(xw, sheet_name="live_pop", index=False)
    # v28h: every value the typed filters accept, with counts (to copy into the Dashboard)
    _fv = []
    for col_ in ("Company code", "Country", "Cost center"):
        if col_ in active_scope:
            vv = active_scope[col_].fillna("").astype(str)
            miss = active_scope["Vendor status"].astype(str).str.startswith("Missing")
            t_ = pd.DataFrame({"v": vv, "m": miss}).groupby("v").agg(Employees=("m", "size"), Missing=("m", "sum"))
            _fv.append(t_.reset_index().rename(columns={"v": col_}).sort_values("Employees", ascending=False)
                       .reset_index(drop=True))
    if _fv:
        _n = max(len(f_) for f_ in _fv)
        fvs = pd.concat([f_.astype(object).reindex(range(_n)).where(lambda x: x.notna(), "") for f_ in _fv], axis=1)
        fvs.to_excel(xw, sheet_name="Filter values", index=False)
    xw.sheets["live_pop"].sheet_state = "hidden"
    LP = "live_pop!"

    # ---- Dashboard
    ws = xw.book.create_sheet("Dashboard")
    xw.sheets["Dashboard"] = ws
    cd = xw.book.create_sheet("chart_data")
    cd.sheet_state = "hidden"
    ws.sheet_view.showGridLines = False
    for col, w in (("A", 2), ("B", 13), ("G", 11), ("H", 11), ("J", 13), ("K", 16.1), ("L", 13), ("N", 9)):
        ws.column_dimensions[col].width = w
    Q = f"'{DETAIL}'!"
    COL = {"cocd": Q + "$C:$C", "ctry": Q + "$D:$D", "vstat": Q + "$E:$E", "cstat": Q + "$F:$F",
           "group": Q + "$J:$J", "issue": Q + "$K:$K", "eeg": Q + "$N:$N", "req": Q + "$O:$O",
           "view": Q + "$T:$T"}
    MAINC = f',{COL["view"]},1'                                   # v28g: rows in the current Live-filter view

    def put(cell, value, size=10, bold=False, color=INK, fmt=None, h=None, v=None):
        c = ws[cell]
        c.value = value
        c.font = Font(name=FONT, size=size, bold=bold, color=color)
        if fmt:
            c.number_format = fmt
        if h or v:
            c.alignment = Alignment(horizontal=h, vertical=v)
        return c

    def merge(rng):
        ws.merge_cells(rng)

    put("B2", "Vendor Liveness - Missing Employee Vendors (E1P)", 16, True)
    ws.row_dimensions[2].height = 24.6
    put("B3", f"Run {TODAY:%d.%m.%Y} - live ITT company codes, active employees. Section A covers every group "
              f"(fixed). The cards and sections B and 1-7 follow the LIVE FILTERS on the right (column O); the "
              f"default is the main group (EE groups {', '.join(sorted(set(KNOWN_PERSG) | EXCLUDE_PERSG))}, controlling "
              f"area {'/'.join(sorted(EXCLUDE_KOKRS))} and IS PERNRs excluded). Population rules: sheet 'Summary'."
              + ("" if team_data else " No team SM35 findings in this run, so every missing vendor shows as "
                                       "'Not attempted'."), 9, color=MUTED)

    # section 1: vendor status of all active in-scope employees (values)
    order = ["OK", "Missing – no employee vendor at all", "Multiple vendors in company code",
             "Vendor only in other company code(s)"]
    vc = active_scope["Vendor status"].astype(str).value_counts()
    _sum = lambda crit: f'=SUMIFS({LP}$H:$H,{LP}$D:$D,"{crit}",{LP}$I:$I,1)'
    status_rows = [(k, _sum(k)) for k in order] + [("Vendor exists but blocked / flagged for deletion",
                                                   _sum("Vendor exists but*"))]
    status_rows += [(k, _sum(k)) for k, n in vc.items() if k not in order and not k.startswith("Vendor exists but")]

    def section(r, title):
        put(f"B{r}", title, 12, True)
        ws.row_dimensions[r].height = 19.2

    def header(r, cols):
        """cols: list of (cell range, text, align)."""
        for rng, text, al in cols:
            first = rng.split(":")[0]
            put(first, text, 9, True, MUTED, h=al, v="center")
            if ":" in rng:
                merge(rng)
            for row in ws[rng] if ":" in rng else [[ws[rng]]]:
                for c in row:
                    c.border = Border(bottom=rule)

    def body(r, label, vals, bold=False, group=None):
        """label in B:F; group in G:H (4-column tables); vals: list of (col, value, number format)."""
        put(f"B{r}", label, 10, bold, v="center")
        merge(f"B{r}:F{r}")
        if group is not None:
            put(f"G{r}", group, 10, v="center")
            merge(f"G{r}:H{r}")
        for col, val, fmt in vals:
            put(f"{col}{r}", val, 10, bold, fmt=fmt, h="right")
        ws.row_dimensions[r].height = 15

    # v27: A. requirement groups overview, B. main group by EE group
    r = 11
    section(r, "A. Requirement groups - overview")
    header(r + 1, [(f"B{r + 1}:F{r + 1}", "Requirement group", "left"), (f"G{r + 1}", "Employees", "right"),
                   (f"H{r + 1}", "No vendor", "right"), (f"I{r + 1}", "Missing in E1P", "right"),
                   (f"J{r + 1}", "% missing", "right")])
    fa = r + 2
    req_order = [REQ_MAIN, REQ_KNOWN, REQ_EXCL, REQ_IS]
    rg = active_scope.get("Requirement group", pd.Series(REQ_MAIN, index=active_scope.index))
    for i, k in enumerate(req_order):
        sub = active_scope[rg == k]
        body(fa + i, k, [("G", len(sub), "#,##0"), ("H", int((sub["Vendor status"] != "OK").sum()), "#,##0"),
                         ("I", f'=COUNTIFS({COL["vstat"]},"Missing*",{COL["req"]},B{fa + i})', "#,##0"),
                         ("J", f"=IFERROR(I{fa + i}/G{fa + i},0)", "0.0%")], bold=(k == REQ_MAIN))
    ta = fa + len(req_order)
    body(ta, "Total", [("G", f"=SUM(G{fa}:G{ta - 1})", "#,##0"), ("H", f"=SUM(H{fa}:H{ta - 1})", "#,##0"),
                       ("I", f"=SUM(I{fa}:I{ta - 1})", "#,##0"), ("J", f"=IFERROR(I{ta}/G{ta},0)", "0.0%")], bold=True)
    put(f"B{ta + 1}", "No vendor = any status other than OK (missing, other company code, several, blocked). "
                      "Missing in E1P = no employee vendor at all. Excluded / IS: vendor status only, cause not "
                      "analysed. EE group codes are People Connect's (rule M0240) – confirm in H1P T501T.", 8, color=MUTED)

    r = ta + 4
    section(r, "B. Current view - missing vendors by EE group")
    header(r + 1, [(f"B{r + 1}:F{r + 1}", "EE group", "left"), (f"G{r + 1}", "Missing", "right"),
                   (f"H{r + 1}", "Not attempted", "right"), (f"I{r + 1}", "Failed", "right"),
                   (f"J{r + 1}", "% of missing", "right")])
    fb = r + 2
    eegs = list(det_all["EE group"].value_counts().index)
    if not eegs:
        put(f"B{fb}", "None in this run", 10, color=MUTED, v="center")
    for i, g in enumerate(eegs):
        crit = f'{COL["eeg"]},B{fb + i}{MAINC}'
        body(fb + i, str(g), [("G", f'=COUNTIFS({COL["vstat"]},"Missing*",{crit})', "#,##0"),
                              ("H", f'=COUNTIFS({COL["cstat"]},"Not attempted",{crit})', "#,##0"),
                              ("I", f'=COUNTIFS({COL["cstat"]},"Unsuccessful",{crit})', "#,##0"),
                              ("J", f"=IFERROR(G{fb + i}/G${fb + max(len(eegs), 1)},0)", "0.0%")])
    tb = fb + max(len(eegs), 1)
    if eegs:
        body(tb, "Total current view", [("G", f"=SUM(G{fb}:G{tb - 1})", "#,##0"), ("H", f"=SUM(H{fb}:H{tb - 1})", "#,##0"),
                                        ("I", f"=SUM(I{fb}:I{tb - 1})", "#,##0"),
                                        ("J", f"=IFERROR(G{tb}/G{tb},0)", "0.0%")], bold=True)
    put(f"B{tb + 1}", "Filter 'Missing Vendors Detail' on Requirement group / EE group to see the people.", 8, color=MUTED)

    r = tb + 4
    section(r, "1. Overall vendor status - current view (active in-scope employees)")
    header(r + 1, [(f"B{r + 1}:F{r + 1}", "Vendor status", "left"), (f"G{r + 1}", "Employees", "right"),
                   (f"H{r + 1}", "% of total", "right")])
    first = r + 2
    for i, (k, n) in enumerate(status_rows):
        body(first + i, k, [("G", n, "#,##0"), ("H", f"=IFERROR(G{first + i}/$G${first + len(status_rows)},0)", "0.0%")])
    tot1 = first + len(status_rows)
    body(tot1, "Total active in-scope employees", [("G", f"=SUM(G{first}:G{tot1 - 1})", "#,##0"),
                                                   ("H", f"=IFERROR(G{tot1}/G{tot1},0)", "0.0%")], bold=True)
    G_ALL = f"$G${tot1}"

    r = tot1 + 3
    section(r, "2. Missing vendors - creation progress")
    header(r + 1, [(f"B{r + 1}:F{r + 1}", "Creation status", "left"), (f"G{r + 1}", "Vendors", "right"),
                   (f"H{r + 1}", "% of missing", "right")])
    s2 = r + 2
    for i, (lab, key) in enumerate((("Successful", "Successful"), ("Unsuccessful", "Unsuccessful"),
                                    ("Not yet attempted", "Not attempted"))):
        body(s2 + i, lab, [("G", f'=COUNTIFS({COL["cstat"]},"{key}"{MAINC})', "#,##0"),
                           ("H", f"=IFERROR(G{s2 + i}/G${s2 + 3},0)", "0.0%")])
    tot2 = s2 + 3
    body(tot2, "Total missing in E1P", [("G", f"=SUM(G{s2}:G{tot2 - 1})", "#,##0"),
                                        ("H", f"=IFERROR(G{tot2}/G{tot2},0)", "0.0%")], bold=True)

    def four_col_table(r, title, head, rows, status_key, count_head, pct_head):
        """Specific issue | Issue group | count | % ; rows: list of (issue, group). Returns (first, total row)."""
        section(r, title)
        header(r + 2, [(f"B{r + 2}:F{r + 2}", head, "left"), (f"G{r + 2}:H{r + 2}", "Issue group", "left"),
                       (f"I{r + 2}", count_head, "right"), (f"J{r + 2}", pct_head, "right")])
        f0 = r + 3
        if not rows:
            put(f"B{f0}", "None in this run", 10, color=MUTED, v="center")
            rows_end = f0 + 1
        else:
            rows_end = f0 + len(rows)
        for i, (issue, grp) in enumerate(rows):
            body(f0 + i, issue, [("I", f'=COUNTIFS({COL["cstat"]},"{status_key}",{COL["issue"]},B{f0 + i}{MAINC})', "#,##0"),
                                 ("J", f"=IFERROR(I{f0 + i}/I${rows_end},0)", "0.0%")], group=grp)
        body(rows_end, f"Total {count_head.lower()}" if status_key == "Unsuccessful" else "Total not yet attempted",
             [("I", f"=SUM(I{f0}:I{rows_end - 1})" if rows else 0, "#,##0"),
              ("J", f"=IFERROR(I{rows_end}/I{rows_end},0)", "0.0%")], bold=True)
        return f0, rows_end

    def ranked(status_key, catalogue):
        """(issue, group) pairs: catalogue first, then anything else seen; sorted by rows in this run."""
        sub = det_all[det_all["Creation status"] == status_key]
        seen = sub.groupby(["Specific issue", "Issue group"]).size()
        return [p for p, n in seen.sort_values(ascending=False).items() if n > 0]

    # section 3: failed creations by SM35 reason
    reason_cat = [(r_[2], r_[1]) for r_ in REASON_RULES]
    rows3 = ranked("Unsuccessful", reason_cat)
    r = tot2 + 3
    f3, tot3 = four_col_table(r, "3. Creations failed - categorised (vendors we attempted to create)",
                              "Specific issue", rows3, "Unsuccessful", "Failures", "% of failed")
    chart_rows = []

    # section 4: failures by issue group
    r = tot3 + 3
    section(r, "4. Failures by issue group")
    header(r + 1, [(f"B{r + 1}:F{r + 1}", "Issue group", "left"), (f"G{r + 1}", "Failures", "right"),
                   (f"H{r + 1}", "% of failed", "right")])
    groups = list(det_all[det_all["Creation status"] == "Unsuccessful"]["Issue group"].value_counts().index)
    f4 = r + 2
    if not groups:
        put(f"B{f4}", "No failed creations in this run", 10, color=MUTED, v="center")
    for i, g in enumerate(groups):
        body(f4 + i, g, [("G", f'=COUNTIFS({COL["cstat"]},"Unsuccessful",{COL["group"]},B{f4 + i}{MAINC})', "#,##0"),
                         ("H", f"=IFERROR(G{f4 + i}/$I${tot3},0)", "0.0%")])
    end4 = f4 + max(len(groups), 1)

    # section 5: failures by country (countries with at least one failure)
    r = end4 + 2
    section(r, "5. Failures by country")
    header(r + 1, [(f"B{r + 1}:F{r + 1}", "Country", "left"), (f"G{r + 1}", "Failures", "right")])
    fails = det_all[det_all["Creation status"] == "Unsuccessful"]["Country"].value_counts()
    f5 = r + 2
    if not len(fails):
        put(f"B{f5}", "No failed creations in this run", 10, color=MUTED, v="center")
        end5 = f5 + 1
    else:
        for i, (code, _) in enumerate(fails.items()):
            body(f5 + i, COUNTRY_NAMES.get(str(code).upper(), code or "(no country)"),
                 [("G", f'=COUNTIFS({COL["cstat"]},"Unsuccessful",{COL["ctry"]},"{code}"{MAINC})', "#,##0")])
            ws[f"G{f5 + i}"].font = Font(name=FONT, size=10, bold=True, color=INK)
        end5 = f5 + len(fails)

    # section 6: missing vendors not yet attempted, by the script's cause
    r = end5 + 2
    rows6 = [p for p in ranked("Not attempted", []) if True]
    f6, tot6 = four_col_table(r, "6. Missing vendors not yet attempted", "Specific issue", rows6, "Not attempted",
                              "Vendors", "% of not attempted")

    # section 7: company codes with the most missing vendors (top 15)
    r = tot6 + 3
    section(r, "7. Company codes with the most missing vendors (top 15 of the main group; counts follow the filters)")
    header(r + 2, [(f"B{r + 2}:F{r + 2}", "Company code", "left"), (f"G{r + 2}:H{r + 2}", "Country", "left"),
                   (f"I{r + 2}", "Missing", "right"), (f"J{r + 2}", "% of missing", "right")])
    top = det.groupby(["Company code", "Country"]).size().sort_values(ascending=False).head(15)
    f7 = r + 3
    if not len(top):
        put(f"B{f7}", "None in this run", 10, color=MUTED, v="center")
    for i, ((cc, ctry), _) in enumerate(top.items()):
        body(f7 + i, cc, [("I", f'=COUNTIFS({COL["vstat"]},"Missing*",{COL["cocd"]},B{f7 + i}{MAINC})', "#,##0"),
                          ("J", f"=IFERROR(I{f7 + i}/$G${tot2},0)", "0.0%")],
             group=COUNTRY_NAMES.get(str(ctry).upper(), ctry))
    end7 = f7 + max(len(top), 1)

    # ---- v28j: WHERE do the issues happen? (concentration by country / company code; counts follow the filters)
    MISS = f'{COL["vstat"]},"Missing*",{COL["cstat"]},"<>Successful"'      # still missing (not created since)
    dm = det[det["Vendor status"].astype(str).str.startswith("Missing") & (det["Creation status"] != "Successful")]
    dm = dm.assign(Country=dm["Country"].fillna("").astype(str), **{"Company code": dm["Company code"].astype(str)})
    cname = lambda c: f"{c} {COUNTRY_NAMES.get(str(c).upper(), '')}".strip()

    # section 8: one row per issue – is it concentrated in one country / company code?
    r = end7 + 3
    section(r, "8. Is an issue concentrated? (issue → where it happens; vendors still missing)")
    put(f"B{r + 1}", "Top country / company code = where the issue is most frequent in the main group. "
                     "Share and count follow the filters. 'Local' = 60%+ of the cases in one country / company code (5+ cases) – "
                     "look at that country's / company code's configuration first.", 8, color=MUTED)
    header(r + 2, [(f"B{r + 2}:F{r + 2}", "Specific issue", "left"), (f"G{r + 2}", "Missing", "right"),
                   (f"H{r + 2}", "Top country", "left"), (f"I{r + 2}", "Share", "right"),
                   (f"J{r + 2}", "Top CoCd", "left"), (f"K{r + 2}", "Share", "right"),
                   (f"L{r + 2}", "Pattern", "left")])
    f8 = r + 3
    iss = dm["Specific issue"].astype(str).value_counts().head(15) if len(dm) else pd.Series(dtype=int)
    if not len(iss):
        put(f"B{f8}", "None in this run", 10, color=MUTED, v="center")
    for i, (isv, _) in enumerate(iss.items()):
        rr = f8 + i
        sub = dm[dm["Specific issue"].astype(str) == isv]
        tc = sub["Country"].value_counts().index[0]
        tk = sub["Company code"].value_counts().index[0]
        body(rr, isv, [("G", f'=COUNTIFS({MISS},{COL["issue"]},B{rr}{MAINC})', "#,##0"),
                       ("I", f'=IFERROR(COUNTIFS({MISS},{COL["issue"]},B{rr},{COL["ctry"]},"{tc}"{MAINC})/G{rr},0)', "0%"),
                       ("K", f'=IFERROR(COUNTIFS({MISS},{COL["issue"]},B{rr},{COL["cocd"]},"{tk}"{MAINC})/G{rr},0)', "0%")])
        put(f"H{rr}", tc, 10, v="center")
        put(f"J{rr}", tk, 10, v="center")
        c = put(f"L{rr}", f'=IF(G{rr}=0,"",IF(MAX(I{rr},K{rr})>=0.6,IF(G{rr}>=5,"Local: "&'
                          f'IF(K{rr}>=0.6,J{rr},H{rr}),"Local (few cases)"),"Spread"))', 10, True, v="center")
    end8 = f8 + max(len(iss), 1)
    if len(iss):
        from openpyxl.formatting.rule import FormulaRule
        ws.conditional_formatting.add(f"L{f8}:L{end8 - 1}", FormulaRule(
            formula=[f'LEFT(L{f8},5)="Local"'], font=Font(name=FONT, bold=True, color="C62828"),
            fill=PatternFill("solid", fgColor="FDECEA")))

    # section 9: heat map – top issues x top countries
    r = end8 + 3
    top_i = list(iss.index[:8])
    top_c = list(dm["Country"].value_counts().index[:6]) if len(dm) else []
    section(r, "9. Heat map – issue x country (top 8 issues, top 6 countries of the main group)")
    ccols = ["G", "H", "I", "J", "K", "L"][:len(top_c)]
    header(r + 2, [(f"B{r + 2}:F{r + 2}", "Specific issue", "left")] +
           [(f"{cl}{r + 2}", ct, "right") for cl, ct in zip(ccols, top_c)])
    f9 = r + 3
    for i, isv in enumerate(top_i):
        rr = f9 + i
        body(rr, isv, [(cl, f'=COUNTIFS({MISS},{COL["issue"]},B{rr},{COL["ctry"]},"{ct}"{MAINC})', "#,##0")
                       for cl, ct in zip(ccols, top_c)])
    end9 = f9 + max(len(top_i), 1)
    if top_i and ccols:
        from openpyxl.formatting.rule import ColorScaleRule
        ws.conditional_formatting.add(f"G{f9}:{ccols[-1]}{end9 - 1}", ColorScaleRule(
            start_type="num", start_value=0, start_color="FFFFFF", end_type="max", end_color="F4A582"))
    else:
        put(f"B{f9}", "None in this run", 10, color=MUTED, v="center")

    # section 10: company code → its top 3 issues
    r = end9 + 3
    section(r, "10. Top company codes and their top 3 issues (company code → what goes wrong)")
    header(r + 2, [(f"B{r + 2}:F{r + 2}", "Company code / issue", "left"), (f"G{r + 2}", "Missing", "right"),
                   (f"H{r + 2}", "% of CoCd", "right")])
    rr = r + 3
    tops = dm["Company code"].value_counts().head(10) if len(dm) else pd.Series(dtype=int)
    if not len(tops):
        put(f"B{rr}", "None in this run", 10, color=MUTED, v="center")
        rr += 1
    for cc, _ in tops.items():
        ctry = dm.loc[dm["Company code"] == cc, "Country"].iloc[0]
        hdr = rr
        put(f"B{hdr}", cc, 10, True, v="center")
        put(f"C{hdr}", COUNTRY_NAMES.get(str(ctry).upper(), ctry), 10, True, MUTED, v="center")
        put(f"G{hdr}", f'=COUNTIFS({MISS},{COL["cocd"]},B{hdr}{MAINC})', 10, True, fmt="#,##0", h="right")
        for col_ in "BCDEFGH":
            ws[f"{col_}{hdr}"].fill = card_fill
        rr += 1
        for isv in dm.loc[dm["Company code"] == cc, "Specific issue"].astype(str).value_counts().index[:3]:
            put(f"C{rr}", isv, 10, v="center")
            merge(f"C{rr}:F{rr}")
            put(f"G{rr}", f'=COUNTIFS({MISS},{COL["cocd"]},$B${hdr},{COL["issue"]},C{rr}{MAINC})', 10,
                fmt="#,##0", h="right")
            put(f"H{rr}", f"=IFERROR(G{rr}/G${hdr},0)", 10, fmt="0%", h="right")
            rr += 1
    put(f"B{rr}", "Issues named per company code are the top 3 of the main group; counts follow the filters. "
                  "EE group view: section B. People: filter 'Missing Vendors Detail' on Company code / Specific issue.",
        8, color=MUTED)

    # KPI cards (rows 5-7)
    cards = [("B", "C", "Active employees – current view", f"={G_ALL}", "all vendor statuses", INK),
             ("D", "E", "Missing in E1P", f'=COUNTIFS({COL["vstat"]},"Missing*"{MAINC})',
              f'=TEXT(IFERROR(D6/{G_ALL},0),"0.0%")&" of in-scope"', INK),
             ("F", "G", "Creation attempted", f'=COUNTIFS({COL["cstat"]},"Successful"{MAINC})+COUNTIFS({COL["cstat"]},"Unsuccessful"{MAINC})',
              '=TEXT(D6-F6,"#,##0")&" not yet attempted"', INK),
             ("H", "I", "Successful", f'=COUNTIFS({COL["cstat"]},"Successful"{MAINC})', "vendor created in E1P", "006C10"),
             ("J", "K", "Unsuccessful", f'=COUNTIFS({COL["cstat"]},"Unsuccessful"{MAINC})', "see failure categories", "C62828")]
    for a, b, label, val, sub, color in cards:
        put(f"{a}5", label, 9, color=MUTED)
        put(f"{a}6", val, 20, True, color, "#,##0", "left", "center")
        put(f"{a}7", sub, 8, color=MUTED, v="top")
        for rr, top_b, bot_b in ((5, True, False), (6, False, False), (7, False, True)):
            merge(f"{a}{rr}:{b}{rr}")
            ws[f"{a}{rr}"].fill = card_fill
            ws[f"{a}{rr}"].border = Border(left=card_side, top=card_side if top_b else None,
                                           bottom=card_side if bot_b else None)
            ws[f"{b}{rr}"].border = Border(right=card_side, top=card_side if top_b else None,
                                           bottom=card_side if bot_b else None)
    ws.row_dimensions[6].height = 34.05

    # v28g: LIVE FILTERS panel (M:O) – pick Include / Exclude, every formula on the page follows
    from openpyxl.worksheet.datavalidation import DataValidation
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for col, w in (("M", 34), ("N", 14), ("O", 14)):
        ws.column_dimensions[col].width = w
    put("M9", "LIVE FILTERS", 12, True)
    put("M10", "Change the yellow cells (Include / Exclude) – the cards and sections B, 1-7 follow.", 8, color=MUTED)
    put("M11", "Defaults = main group.", 8, color=MUTED)
    for c_, t_ in (("M12", "Filter"), ("N12", "Value"), ("O12", "In the numbers?")):
        put(c_, t_, 9, True, MUTED)
        ws[c_].border = Border(bottom=rule)
    dv = DataValidation(type="list", formula1='"Include,Exclude"', allow_blank=False)
    ws.add_data_validation(dv)
    rows_p = [(P_IS, "IS PERNRs (BMHR / BM51)", "Yes", "Exclude")]
    _eeg_name = {**KNOWN_PERSG, **{g: "External/Contract" for g in EXCLUDE_PERSG}}
    rows_p += [(P_E0 + j, "Employee group" + (f" – {_eeg_name[g]}" if g in _eeg_name else ""), g,
                "Exclude" if g in (set(KNOWN_PERSG) | EXCLUDE_PERSG) else "Include") for j, g in enumerate(_eeg_vals)]
    for rr, lab, val, dflt in rows_p:
        put(f"M{rr}", lab, 10)
        put(f"N{rr}", str(val), 10, h="center")
        c = put(f"O{rr}", dflt, 10, True, h="center")
        c.fill = yellow
        c.border = Border(left=card_side, right=card_side, top=card_side, bottom=card_side)
        dv.add(f"O{rr}")
    # v28h: company code / country / cost center – too many values for a row each, so a typed list
    dv2 = DataValidation(type="list", formula1='"All,Only these,Exclude these"', allow_blank=False)
    ws.add_data_validation(dv2)
    put(f"M{P_E1 + 2}", "Filter", 9, True, MUTED)
    put(f"N{P_E1 + 2}", "Mode", 9, True, MUTED)
    put(f"O{P_E1 + 2}", "Values – comma-separated, e.g. US07, US16", 9, True, MUTED)
    for c_ in ("M", "N", "O", "P", "Q", "R"):
        ws[f"{c_}{P_E1 + 2}"].border = Border(bottom=rule)
    for lab, rr in P_TXT:
        put(f"M{rr}", lab, 10)
        c = put(f"N{rr}", "Exclude these" if lab == "Controlling area" and _kok_vals else "All", 10, True, h="center")
        c.fill = yellow
        c.border = Border(left=card_side, right=card_side, top=card_side, bottom=card_side)
        dv2.add(f"N{rr}")
        c = put(f"O{rr}", ", ".join(_kok_vals) if lab == "Controlling area" and _kok_vals else None, 10)
        merge(f"O{rr}:R{rr}")
        c.fill = yellow
        c.number_format = "@"
        for c_ in ("O", "P", "Q", "R"):
            ws[f"{c_}{rr}"].fill = yellow
            ws[f"{c_}{rr}"].border = Border(top=card_side, bottom=card_side,
                                            left=card_side if c_ == "O" else None, right=card_side if c_ == "R" else None)
    pe = P_END + 2
    put(f"M{pe}", "Employees in this view", 9, color=MUTED)
    put(f"O{pe}", f"={G_ALL}", 10, True, fmt="#,##0", h="center")
    put(f"M{pe + 1}", f"Default: exclude IS PERNRs, controlling area {', '.join(_kok_vals)} and EE groups "
                      f"{', '.join(sorted(set(KNOWN_PERSG) | EXCLUDE_PERSG))}.", 8, color=MUTED)
    put(f"M{pe + 2}", "Section A and the sheet 'Summary' stay fixed. Excluded / IS people have no cause analysed.",
        8, color=MUTED)
    put(f"M{pe + 3}", "Values to copy: sheet 'Filter values' (every company code, country and cost center with counts).",
        8, color=MUTED)

    # charts: data on hidden 'chart_data' (labels as text, counts linked to the Dashboard cells)
    def rich(sz, bold=None, color=None):
        cp = CharacterProperties(sz=sz, b=bold, solidFill=color)
        return RichText(bodyPr=RichTextProperties(), p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])

    chart_end = [P_END + 7]                                      # v28g: charts start below the Live filters

    def bar_chart(title, rows, val_col, anchor, cd_row):
        row0 = max(int(anchor[1:]), chart_end[0] + 2)
        anchor = f"M{row0}"
        cd.cell(row=cd_row, column=1, value="Issue")
        cd.cell(row=cd_row, column=2, value="Count")
        for i, rr in enumerate(rows):
            cd.cell(row=cd_row + 1 + i, column=1, value=ws[f"B{rr}"].value)
            cd.cell(row=cd_row + 1 + i, column=2, value=f"=Dashboard!{val_col}{rr}")
        ch = BarChart()
        ch.type, ch.grouping, ch.gapWidth, ch.overlap, ch.varyColors = "bar", "clustered", 50, 100, False
        cp = CharacterProperties(sz=1200, b=True)
        ch.title = Title(tx=Text(rich=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp),
                                                            r=[RegularTextRun(rPr=cp, t=title)])])), overlay=False)
        ch.add_data(Reference(cd, min_col=2, min_row=cd_row, max_row=cd_row + len(rows)), titles_from_data=True)
        ch.set_categories(Reference(cd, min_col=1, min_row=cd_row + 1, max_row=cd_row + len(rows)))
        s = ch.series[0]
        s.graphicalProperties.solidFill = "257DE0"
        s.graphicalProperties.line.noFill = True
        s.dLbls = DataLabelList(showVal=True, showLegendKey=False, showCatName=False, showSerName=False,
                                showPercent=False, showBubbleSize=False, dLblPos="outEnd", txPr=rich(900, None, "666666"))
        ch.legend = None
        ch.x_axis.delete = False
        ch.x_axis.scaling.orientation = "maxMin"        # same order as the table
        ch.x_axis.majorTickMark = "none"
        ch.x_axis.txPr = rich(1000)
        ch.y_axis.delete = False
        ch.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill="E7E7E7")))
        ch.y_axis.numFmt = NumFmt(formatCode="#,##0", sourceLinked=False)
        ch.y_axis.majorTickMark = "none"
        ch.y_axis.txPr = rich(900)
        ch.y_axis.crosses = "max"
        ch.width, ch.height = 15, max(7.5, 1.6 + 0.45 * len(rows))
        ws.add_chart(ch, anchor)
        chart_end[0] = row0 + int(ch.height / 0.53) + 1          # ~0.53 cm per 15 pt row
        return cd_row + len(rows) + 3

    nxt = 1
    if rows3:
        nxt = bar_chart("Failed creations by issue", list(range(f3, tot3)), "I", f"M{f3 - 3}", nxt)
    if rows6:
        nxt = bar_chart("Not yet attempted - why the vendor is missing", list(range(f6, tot6)), "I", f"M{f6 - 3}", nxt)
    if len(top):
        bar_chart("Company codes with the most missing vendors", list(range(f7, f7 + len(top))), "I",
                  f"M{f7 - 3}", nxt)
    PROG.note("sheet 'Dashboard': %s missing vendors, %d sections, charts on hidden 'chart_data'" % (format(len(det), ","), 10))

    # Dashboard first, detail second; open on the Dashboard; Excel recalculates the formulas on open
    wb = xw.book
    for name, pos in (("Dashboard", 0), (DETAIL, 1)):
        wb.move_sheet(name, offset=pos - wb.sheetnames.index(name))
    wb.active = 0
    for w in wb.worksheets:
        w.sheet_view.tabSelected = w.title == "Dashboard"
    wb.calculation.fullCalcOnLoad = True


# ---------------------------------------------------------------- main logic

def _region_facts(act6, e6):
    """v28e: proof lines for region differences – is E1P empty, or a different value? (codes only)"""
    rg = act6[act6["Result"].str.contains("Region", na=False)]
    if not len(rg):
        return []
    sides = rg["Region H1P / E1P"].str.split(" / ", n=1, expand=True).reindex(columns=[0, 1]).fillna("")
    h_, e_ = sides[0].str.strip(), sides[1].str.strip()
    out = [("   region differs: H1P filled, E1P EMPTY", int(((h_ != "") & (e_ == "")).sum())),
           ("   region differs: H1P EMPTY, E1P filled", int(((h_ == "") & (e_ != "")).sum())),
           ("   region differs: both filled, different value", int(((h_ != "") & (e_ != "")).sum()))]
    emp_e = rg[(h_ != "") & (e_ == "")]
    if len(emp_e):
        out.append(("   …E1P empty: H1P and E1P record have the SAME start date (record replicated, field empty)",
                    int((emp_e["Start dates differ"] != "Yes").sum())))
        out.append(("   …E1P empty: start dates differ (E1P holds another version of the record)",
                    int((emp_e["Start dates differ"] == "Yes").sum())))
    if "region" in e6:
        s1 = e6[e6["SUBTY"] == "1"]["region"].astype(str).str.strip().replace("nan", "")
        out.append(("   E1P PA0006 subtype 1 records valid today with a region filled", f"{int((s1 != '').sum())} of {len(s1)}"))
    return out

def run(folder: Path):
    PROG.step("Finding extract files, variants, T001")
    f_live = find_file(folder, "liveness", True)
    f_pa1 = find_file(folder, "pa0001", True, e1p=False)          # H1P PA0001 (name without 'e1p')
    f_pa1_e1p = find_file(folder, "pa0001", False, e1p=True)      # E1P copy of PA0001
    f_lfb1s = find_files(folder, "lfb1", e1p=True)                # E1P LFB1 (may be split)
    ignored_lfb1 = find_files(folder, "lfb1", e1p=False)
    if ignored_lfb1:
        print("Note: ignoring LFB1 file(s) without 'e1p' in the name (employee vendors only exist in E1P): "
              + ", ".join(p.name for p in ignored_lfb1))
    if f_lfb1s:
        print("E1P LFB1 file(s): " + ", ".join(p.name for p in f_lfb1s))
    else:
        print("No E1P LFB1 file -> ERRORS-ONLY mode (no 'At risk' list). Add a file named e.g. E1P_LFB1.txt.")
    f_err = find_file(folder, "errors", False)
    # H1P = names without 'e1p'; E1P = names with 'e1p'
    f_pa0 = find_file(folder, "pa0000", False, e1p=False)
    f_pa0_e1p = find_file(folder, "pa0000", False, e1p=True)
    f_709 = find_file(folder, "pa0709", False, e1p=False) or find_file(folder, "pa0709", False, e1p=True)
    f_709_e1p = find_file(folder, "pa0709", False, e1p=True)
    # address: RPRAPA00 reads the E1P copy, so E1P PA0006 is preferred
    f_pa6 = find_file(folder, "pa0006", False, e1p=True) or find_file(folder, "pa0006", False, e1p=False)
    f_017 = find_file(folder, "pa0017", False)
    # bank details: RPRAPA00 reads the E1P copy, so E1P PA0009 is preferred
    f_pa9 = find_file(folder, "pa0009", False, e1p=True) or find_file(folder, "pa0009", False, e1p=False)
    # v24: both copies of PA0009, for the H1P vs E1P bank comparison
    f_pa9_h1p = find_file(folder, "pa0009", False, e1p=False)
    f_pa9_e1p = find_file(folder, "pa0009", False, e1p=True)
    # v26: both copies of PA0006, for the H1P vs E1P address comparison
    f_pa6_h1p = find_file(folder, "pa0006", False, e1p=False)
    f_pa6_e1p = find_file(folder, "pa0006", False, e1p=True)
    have_ven = bool(f_lfb1s)
    # v21: prefer a file named like RPRAPA00 variants (an RFBIKR00 variant print in the same folder is ignored)
    _vfiles = [p for p in sorted(folder.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True)
               if p.is_file() and re.search(r"variant", p.name, re.I) and p.suffix.lower() in (".txt", ".tsv", "")]
    f_var = next((p for p in _vfiles if "rprapa00" in p.name.lower()),
                 next((p for p in _vfiles if not re.search(r"rfbikr|rsbdcsub", p.name, re.I)), None))
    var, create_cocds, any_cocds, multi_create = pd.DataFrame(), set(), set(), {}
    # E1P company codes (T001): does the company code exist in the finance system at all?
    f_t001 = next((p for p in sorted(folder.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True)
                   if p.is_file() and re.search(r"t001(?!\d)", p.name, re.I)), None)
    e1p_cocds = set()
    if f_t001:
        t1 = read_table(f_t001)
        c1 = pick(t1, "cocd", required=False)
        if c1:
            e1p_cocds = set(t1[c1].map(norm_cocd)) - {""}
            print(f"E1P T001 ({f_t001.name}): {len(e1p_cocds)} company codes")
    if f_var:
        var = read_variants(f_var)
        # v21: if a TBTCP extract (job steps) is in the folder, only count variants that scheduled jobs really use
        used_vars = set()
        f_tbtcp = next((p for p in sorted(folder.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True)
                        if p.is_file() and "tbtcp" in p.name.lower()), None)
        if f_tbtcp:
            tp = read_table(f_tbtcp)
            cv = pick(tp, "variant", required=False)
            cpg = next((c for c in tp.columns if nkey(c) in ("progname", "reptname", "abapprogram")
                        and (tp[c].astype(str).str.strip() != "").any()), None)
            if cv:
                rows = tp if cpg is None else tp[tp[cpg].astype(str).str.strip().str.upper() == "RPRAPA00"]
                used_vars = set(rows[cv].astype(str).str.strip()) - {""}
                print(f"   {f_tbtcp.name}: {len(used_vars)} RPRAPA00 variants used by scheduled jobs – only these count "
                      "for 'company codes in more than one CREATE variant'")
        var["Used by a job (TBTCP)"] = (var["Variant"].map(lambda v: "Yes" if v in used_vars else "NO")
                                        if used_vars else "n/a (no TBTCP file)")
        create_vars_of = {}
        for vn, cc, m, t in zip(var["Variant"], var["Company codes"], var["Mode"], var["Test run"]):
            if used_vars and vn not in used_vars:
                continue
            if m == "CREATE" and t != "X":
                for c in filter(None, cc.split(",")):
                    create_vars_of.setdefault(c, []).append(vn)
        # v21: company codes in more than one CREATE variant -> two chains can create a vendor for the same person
        multi_create = {c: sorted(set(v)) for c, v in create_vars_of.items() if len(set(v)) > 1}
        print(f"   company codes in more than one CREATE variant: {len(multi_create)}"
              + (" – " + ", ".join(f"{c} ({'/'.join(v)})" for c, v in sorted(multi_create.items())[:10]) if multi_create else ""))
        # v21: variants writing the same work file (name as printed – the variant print may cut it at ~45 characters)
        fgrp = var[var["File name"] != ""].groupby("File name")["Variant"].agg(lambda x: ", ".join(sorted(x)))
        var["Variants with the same file name (as printed)"] = [
            ", ".join(o for o in fgrp.get(f, "").split(", ") if o and o != vn) if f else ""
            for vn, f in zip(var["Variant"], var["File name"])]
        var["Company codes also in another CREATE variant"] = [
            ", ".join(c for c in filter(None, cc.split(",")) if c in multi_create) if m == "CREATE" else ""
            for cc, m in zip(var["Company codes"], var["Mode"])]
        for cc, m, t in zip(var["Company codes"], var["Mode"], var["Test run"]):
            for c in filter(None, cc.split(",")):
                any_cocds.add(c)
                if m == "CREATE" and t != "X":
                    create_cocds.add(c)
        bs = var["Bank subtype"].replace("", "?").value_counts().to_dict()
        print(f"RPRAPA00 variants ({f_var.name}): {len(var)} | modes {var['Mode'].value_counts().to_dict()} | "
              f"company codes in a CREATE variant: {len(create_cocds)} | bank subtype {bs} | "
              f"CREATE variants without 'create company code segments': {int(((var['Mode'] == 'CREATE') & (var['CREA_CC'] != 'X')).sum())}")
        if len(bs) == 1 and next(iter(bs)) not in ("?", BANK_SUBTY):
            print(f"   NOTE: variants use bank subtype {next(iter(bs))}, script checks {BANK_SUBTY} – change BANK_SUBTY at the top")

    PROG.step("Liveness table (ZHUM_LIVENESS)")
    # liveness
    lv = read_table(f_live)
    c_cocd = pick(lv, "cocd")
    c_ctr = pick(lv, "country", required=False)
    live_cols = {k: pick(lv, k, required=False, aliases=v) for k, v in LIVE_ALIASES.items()}
    if not live_cols.get(LIVE_COLUMN):
        sys.exit(f"ERROR: liveness file has no '{LIVE_COLUMN}' column. Columns: {list(lv.columns)}")
    live = pd.DataFrame({"CoCd": lv[c_cocd].map(norm_cocd),
                         "Country": lv[c_ctr] if c_ctr else ""})
    org_live = {k: pick(lv, k, required=False, aliases=v) for k, v in ORG_ALIASES.items()}
    for k, c in org_live.items():
        live[k] = lv[c].map(lambda x: str(x).strip().upper()) if c else ""
    lb, le = pick(lv, "begda", required=False), pick(lv, "endda", required=False)
    live["Start"] = lv[lb].map(to_date) if lb else pd.NaT
    live["End"] = lv[le].map(to_date) if le else pd.NaT
    for k, c in live_cols.items():
        live[k] = lv[c].map(is_x) if c else False
    live = live[live["CoCd"] != ""]
    valid = (live["Start"].isna() | (live["Start"] <= TODAY)) & (live["End"].isna() | (live["End"] >= TODAY))
    live = live[valid].drop_duplicates()
    live["Specificity"] = sum((live[k] != "").astype(int) for k in ORG_ALIASES)
    live_set = set(live.loc[live[LIVE_COLUMN], "CoCd"])      # company code has at least one live rule
    known_cocd = set(live["CoCd"])
    rules_by_cocd = {c: g.sort_values("Specificity", ascending=False).to_dict("records") for c, g in live.groupby("CoCd")}

    PROG.step("E1P LFB1 employee vendors")
    # vendor master per company code
    parts, tmpl_parts = [], []
    c_v = c_b = c_p = c_sp = c_lo = None
    vb = pd.DataFrame()
    for f in f_lfb1s:
        vb = read_table(f)
        c_v, c_b = pick(vb, "vendor"), pick(vb, "cocd")
        c_p = pick(vb, "pernr", required=False)
        c_sp, c_lo = pick(vb, "sperr", required=False), pick(vb, "loevm", required=False)
        part = pd.DataFrame({"Vendor": vb[c_v].map(norm_vendor), "CoCd": vb[c_b].map(norm_cocd)})
        part["PERNR"] = vb[c_p].map(norm_pernr) if c_p else ""
        part["Blocked"] = vb[c_sp].map(is_x) if c_sp else False
        part["Deleted"] = vb[c_lo].map(is_x) if c_lo else False
        parts.append(part)
        # v22: template vendors (E9999xxxx) with payment methods / house bank, for the pre-create checks
        _tm = part["Vendor"].astype(str).str.match(PRE.TEMPLATE_RX.pattern)
        if _tm.any():
            _t = part.loc[_tm, ["Vendor", "CoCd"]].copy()
            for _k in ("zwels", "hbkid"):
                _c = pick(vb, _k, required=False)
                if _c:
                    _t[_k] = vb.loc[_tm[_tm].index, _c].astype(str).str.strip().str.upper().values
            tmpl_parts.append(_t)
    ven = (pd.concat(parts, ignore_index=True) if parts
           else pd.DataFrame(columns=["Vendor", "CoCd", "PERNR", "Blocked", "Deleted"]))
    # fallback: derive PERNR from EV<pernr> / E<pernr> when the PERNR field is empty
    derived = ven["Vendor"].astype(str).str.extract(VENDOR_RX)[0].fillna("").map(norm_pernr)
    ven["PERNR_source"] = ven["PERNR"].ne("").map({True: "LFB1-PERNR", False: "from vendor no."})
    ven.loc[ven["PERNR"] == "", "PERNR"] = derived[ven["PERNR"] == ""]
    ven.loc[ven["PERNR"] == "", "PERNR_source"] = ""
    ven = ven[ven["Vendor"] != ""].drop_duplicates(["Vendor", "CoCd"])
    # v9: the link to the employee is LFB1-PERNR (what RPRAPA00 itself uses). The digits of the
    # vendor number are only a fallback when LFB1-PERNR is empty: for 'E' + 8-digit vendors they
    # often belong to a DIFFERENT employee (v8 check), so they must not be used as a second link.
    ven["PERNR_V"] = derived.reindex(ven.index).fillna("")
    link = ven[ven["PERNR"] != ""][["Vendor", "CoCd", "PERNR", "Blocked", "Deleted"]]
    flag_of = {(pn, c): ", ".join(t for t, f in (("posting block", b), ("deletion flag", d)) if f)
               for pn, c, b, d in zip(link["PERNR"], link["CoCd"], link["Blocked"], link["Deleted"]) if b or d}
    ven_pairs = set(zip(link["PERNR"], link["CoCd"]))
    vendor_cocds = set(zip(ven["Vendor"], ven["CoCd"]))
    dup = link.groupby(["PERNR", "CoCd"])["Vendor"].nunique()
    if have_ven:
        print("LFB1: PERNR + company code combinations with MORE THAN ONE vendor: %d (ITT error 'Multiple vendor IDs exist')"
              % int((dup > 1).sum()))
    vendors_of = agg_join(link, "PERNR", "Vendor")
    cocds_of = agg_join(link, "PERNR", "CoCd")

    PROG.step("Employees: H1P PA0001, PA0017, E1P PA0001")
    # employees – current company code
    p1 = read_table(f_pa1)
    c_pp, c_pb = pick(p1, "pernr"), pick(p1, "cocd")
    c_beg, c_end = pick(p1, "begda", required=False), pick(p1, "endda", required=False)
    emp = pd.DataFrame({"PERNR": p1[c_pp].map(norm_pernr), "CoCd": p1[c_pb].map(norm_cocd)})
    if c_beg and c_end:
        emp["Begin"], emp["End"] = p1[c_beg].map(to_date), p1[c_end].map(to_date)
        emp = emp[(emp["Begin"] <= TODAY) & (emp["End"] >= TODAY)]
        emp = emp.sort_values("Begin").drop_duplicates("PERNR", keep="last")
    else:
        emp = emp.drop_duplicates("PERNR", keep="last")
    emp = emp[emp["PERNR"] != ""]
    # v28: leave out controlling area SLB8 and employee group 9 (H1P PA0001 record valid today)
    c_persg = pick(p1, "PERSG", required=False, aliases=ORG_ALIASES["PERSG"])
    if c_persg is None:
        sys.exit("ERROR: H1P PA0001 extract needs the Employee Group (PERSG) column "
                 "to exclude employee group %s. Columns in file: %s"
                 % ("/".join(sorted(EXCLUDE_PERSG)), list(p1.columns)))
    # v28b: SLB8 is the CONTROLLING AREA (PA0001-KOKRS, SE16 heading 'COAr') – no company code is called SLB8
    c_kokrs = pick(p1, "kokrs", required=False)
    if c_kokrs is None:
        print("WARNING: H1P PA0001 has no Controlling Area (KOKRS / 'COAr') column – controlling area "
              f"{'/'.join(sorted(EXCLUDE_KOKRS))} NOT excluded")
        _k = pd.Series("", index=emp.index)
    else:
        _k = p1.loc[emp.index, c_kokrs].astype(str).str.strip().str.upper()
    _g = p1.loc[emp.index, c_persg].astype(str).str.strip().str.upper()
    # v28g: controlling area and cost centre for every employee – filter columns on the detail sheet
    KOKRS_OF = dict(zip(emp["PERNR"], _k))
    _cc = pick(p1, "kostl", required=False)
    KOSTL_OF = (dict(zip(emp["PERNR"], p1.loc[emp.index, _cc].astype(str).str.strip().replace("nan", "")))
                if _cc else {})
    if not _cc:
        print("NOTE: H1P PA0001 has no Cost Center (KOSTL) column – the 'Cost center' column will be empty")
    _why = pd.Series("", index=emp.index)
    _why[_k.isin(EXCLUDE_KOKRS)] = "controlling area " + _k
    _why[_g.isin(EXCLUDE_PERSG)] = (_why + ", ").where(_why != "", "") + "employee group " + _g
    _why = _why.where(_k.isin(EXCLUDE_KOKRS) | _g.isin(EXCLUDE_PERSG), "")
    EXCLUDED = dict(zip(emp.loc[_why != "", "PERNR"], _why[_why != ""]))
    n_ex_k, n_ex_g = int(_k.isin(EXCLUDE_KOKRS).sum()), int(_g.isin(EXCLUDE_PERSG).sum())
    emp["Excluded"] = _why.values                                       # v27: flagged here, split off later
    PROG.note(f"Excluded {len(EXCLUDED):,} employees (controlling area {'/'.join(sorted(EXCLUDE_KOKRS))}: {n_ex_k:,}, "
              f"employee group {'/'.join(sorted(EXCLUDE_PERSG))}: {n_ex_g:,})")

    def cocd_today(path, label):
        """PERNR -> company code valid today, from a PA0001 / PA0017 style file (blank BUKRS ignored)."""
        t = read_table(path)
        cp, cb = pick(t, "pernr"), pick(t, "cocd")
        b, e = pick(t, "begda", required=False), pick(t, "endda", required=False)
        d = pd.DataFrame({"PERNR": t[cp].map(norm_pernr), "CoCd": t[cb].map(norm_cocd)})
        if b and e:
            d["Begin"] = t[b].map(to_date)
            d = d[(d["Begin"] <= TODAY) & (t[e].map(to_date) >= TODAY)].sort_values("Begin")
        d = d[(d["PERNR"] != "") & (d["CoCd"] != "")].drop_duplicates("PERNR", keep="last")
        print(f"{label}: {len(d)} employees with a company code valid today")
        return dict(zip(d["PERNR"], d["CoCd"]))

    # optional: IT0017 company code overrides IT0001 for the employee vendor (same rule as RPRAPA00)
    it17_of = cocd_today(f_017, "PA0017 (travel company code)") if f_017 else {}
    emp["VendorCoCd"] = [it17_of.get(p) or c for p, c in zip(emp["PERNR"], emp["CoCd"])]
    emp["CoCdSource"] = ["IT0017" if it17_of.get(p) and it17_of.get(p) != c else "IT0001"
                         for p, c in zip(emp["PERNR"], emp["CoCd"])]
    # optional: E1P copy of PA0001 – did the HR data reach E1P?
    e1p_cocd_of = cocd_today(f_pa1_e1p, "E1P PA0001") if f_pa1_e1p else None

    def e1p_flag(pn, h1p_cocd):
        if e1p_cocd_of is None:
            return ""
        e = e1p_cocd_of.get(pn)
        if not e:
            return "NOT in E1P"
        return "Same" if e == h1p_cocd else f"DIFFERENT: E1P has {e}"
    emp["E1P"] = [e1p_flag(p, c) for p, c in zip(emp["PERNR"], emp["CoCd"])]
    # optional: employment status today from PA0000 (leavers are flagged, not removed)
    STATUS = {"0": "Leaver (withdrawn)", "1": "Inactive", "2": "Retiree", "3": "Active"}

    def read_status(path, label):
        p0 = read_table(path)
        c0p = pick(p0, "pernr")
        c0b, c0e = pick(p0, "begda", required=False), pick(p0, "endda", required=False)
        c0s = pick(p0, "stat2", required=False)
        if c0s is not None:
            stat_col = p0[c0s].astype(str).str.strip()
        else:
            # SAP short headings: STAT1/STAT2/STAT3 are all called 'S' and come right after
            # 'ActR' (Reason for action) -> STAT2 = 2nd 'S' after 'ActR'.
            names = [nkey(c) for c in p0.columns]
            s_pos = [i for i, n in enumerate(names) if n == "s"]
            after = [i for i in s_pos if "actr" in names and i > names.index("actr")]
            cands = after[1:2] + [i for i in s_pos if i not in after[1:2]]

            def looks_like_stat2(i):
                v = p0.iloc[:, i].astype(str).str.strip()
                v = v[v != ""]
                return len(v) > 0 and set(v) <= {"0", "1", "2", "3"} and (v == "3").any()
            pos = next((i for i in cands if looks_like_stat2(i)), None)
            if pos is None:
                sys.exit(f"ERROR: could not identify Employment status (STAT2) in {path.name}. "
                         "Move that file out of the folder to run without it.")
            stat_col = p0.iloc[:, pos].astype(str).str.strip()
            print(f"{label}: using column {pos + 1} ('S', {'2nd after ActR' if after[1:2] == [pos] else 'by its values'}) "
                  f"as Employment status. Values: " + ", ".join(f"{k}={n}" for k, n in sorted(stat_col.value_counts().items())))
        st = pd.DataFrame({"PERNR": p0[c0p].map(norm_pernr), "STAT2": stat_col.map(lambda x: x.lstrip("0") or ("0" if x else ""))})
        if c0b and c0e:
            b0, e0 = p0[c0b].map(to_date), p0[c0e].map(to_date)
            st = st[(b0 <= TODAY) & (e0 >= TODAY)]
        return dict(zip(st["PERNR"], st["STAT2"].map(lambda x: STATUS.get(x, f"Status {x}" if x else "Status blank"))))

    PROG.step("Employment status: H1P / E1P PA0000")
    status_of = read_status(f_pa0, "H1P PA0000") if f_pa0 else None
    e1p_status_of = read_status(f_pa0_e1p, "E1P PA0000") if f_pa0_e1p else None

    def e1p_status_flag(pn, h1p_status):
        if e1p_status_of is None:
            return ""
        e = e1p_status_of.get(pn)
        if not e:
            return "NOT in E1P PA0000"
        return "Same" if e == h1p_status else f"DIFFERENT: E1P {e}"

    def status_flag(pn):
        return "" if status_of is None else status_of.get(pn, "not in PA0000")
    emp["Status"] = emp["PERNR"].map(status_flag)
    emp["E1P status"] = [e1p_status_flag(p, st) for p, st in zip(emp["PERNR"], emp["Status"])]
    PROG.step("Diagnostics and GIN (PA0709)")
    # ---- diagnostics (counts and shapes only, no values) ----
    @lru_cache(maxsize=None)
    def shape(x):
        return re.sub(r"[A-Z]", "A", re.sub(r"\d", "9", str(x).strip().upper()))
    if have_ven:
      print("LFB1 columns used: vendor=%r, company code=%r, PERNR=%r, posting block=%r, deletion flag=%r" % (c_v, c_b, c_p, c_sp, c_lo))
      print("LFB1 columns in file:", list(vb.columns))
      print("LFB1 rows: %d | with PERNR filled in file: %d | PERNR derived from vendor no.: %d | no PERNR: %d" % (
          len(ven), int((ven["PERNR_source"] == "LFB1-PERNR").sum()),
          int((ven["PERNR_source"] == "from vendor no.").sum()), int((ven["PERNR"] == "").sum())))
      print("Vendor number formats (top 5):", ven["Vendor"].map(shape).value_counts().head(5).to_dict())
      print("PERNR formats LFB1 (top 3):", ven.loc[ven["PERNR"] != "", "PERNR"].map(shape).value_counts().head(3).to_dict(),
            "| PA0001 (top 3):", emp["PERNR"].map(shape).value_counts().head(3).to_dict())
      common = set(link["PERNR"]) & set(emp["PERNR"])
      both = ven[(ven["PERNR_source"] == "LFB1-PERNR") & (ven["PERNR_V"] != "")]
      print("v8 check – rows where vendor no. contains a PERNR: %d | LFB1-PERNR = vendor digits: %d | DIFFERENT: %d"
            % (len(both), int((both["PERNR"] == both["PERNR_V"]).sum()), int((both["PERNR"] != both["PERNR_V"]).sum())))
      print("v8 check – PERNRs matching H1P PA0001 via LFB1-PERNR: %d | via vendor number: %d"
            % (len(set(ven["PERNR"]) & set(emp["PERNR"])), len(set(ven["PERNR_V"]) & set(emp["PERNR"]))))
      for fmt in ven["Vendor"].map(shape).value_counts().head(3).index:
          sub = ven[ven["Vendor"].map(shape) == fmt]
          print("   vendor format %-12s rows %7d | LFB1-PERNR in PA0001: %7d | vendor-no. PERNR in PA0001: %7d | PERNR formats %s"
                % (fmt, len(sub), int(sub["PERNR"].isin(emp["PERNR"]).sum()), int(sub["PERNR_V"].isin(emp["PERNR"]).sum()),
                   sub["PERNR"].map(shape).value_counts().head(2).to_dict()))
      print("PERNRs in both LFB1 and PA0001: %d" % len(common))
    org_emp = {k: pick(p1, k, required=False, aliases=v) for k, v in ORG_ALIASES.items()}
    for k, c in org_emp.items():
        emp[k] = p1.loc[emp.index, c].map(lambda x: str(x).strip().upper()) if c else None
    cur_cocd = dict(zip(emp["PERNR"], emp["CoCd"]))

    # optional: GIN (PA0709 person ID) – links the IS and local PERNRs of the same person
    gin_of, pernrs_of_gin = {}, {}
    def read_gin(path, label):
        p7 = read_table(path)
        c7p, c7g = pick(p7, "pernr"), pick(p7, "gin", required=False)
        if c7g is None:
            print(f"{label} columns in file:", list(p7.columns), "– GIN column not recognised, skipped")
            return {}, {}
        print(f"{label}: using {c7g!r} as GIN")
        c7b, c7e = pick(p7, "begda", required=False), pick(p7, "endda", required=False)
        g = pd.DataFrame({"PERNR": p7[c7p].map(norm_pernr), "GIN": p7[c7g].astype(str).str.strip()})
        if c7b and c7e:
            g = g[(p7[c7b].map(to_date) <= TODAY) & (p7[c7e].map(to_date) >= TODAY)]
        g = g[(g["PERNR"] != "") & (g["GIN"] != "")]
        # v29: dict instead of groupby().agg(list) – same lists (PERNRs sorted), same key order, much faster
        gp = g[["GIN", "PERNR"]].drop_duplicates().sort_values("PERNR")
        by_gin = {}
        for gn, pn in zip(gp["GIN"].tolist(), gp["PERNR"].tolist()):
            by_gin.setdefault(gn, []).append(pn)
        return dict(zip(g["PERNR"], g["GIN"])), {k: by_gin[k] for k in sorted(by_gin)}
    if f_709:
        gin_of, pernrs_of_gin = read_gin(f_709, "PA0709 (" + f_709.name + ")")
    gin_e1p_norm = {}
    if f_709_e1p and f_709_e1p != f_709:
        _, pg = read_gin(f_709_e1p, "E1P PA0709")
        for gn, pl in pg.items():
            gin_e1p_norm.setdefault(str(gn).lstrip("0"), set()).update(pl)

    def other_pernrs(pn):
        gn = gin_of.get(pn)
        if not gn:
            return ""
        return ", ".join(f"{o} ({cur_cocd.get(o, '?')})" for o in pernrs_of_gin.get(gn, []) if o != pn)

    def liveness_for(r):
        """Most specific valid liveness rule that matches the employee (blank in rule = any)."""
        rules = rules_by_cocd.get(r["CoCd"])
        if rules is None:
            return "Not in table", ""
        for rule in rules:
            ok = True
            for k in ORG_ALIASES:
                if rule[k] and (r[k] is None or str(r[k]) != rule[k]):
                    ok = False      # rule keyed on a field we don't have, or a different value
                    break
            if ok:
                keys = ", ".join(f"{k}={rule[k]}" for k in ORG_ALIASES if rule[k]) or "company code level"
                return ("Yes" if rule[LIVE_COLUMN] else "NO"), keys
        return "No matching rule", ""
    PROG.step("Matching employees to liveness rules")
    # v20: employees with the same company code + org values get the same answer, so each distinct
    # combination is matched once (was: once per employee)
    org_keys = ["CoCd"] + list(ORG_ALIASES)
    combos = emp[org_keys].astype(object).where(emp[org_keys].notna(), None).drop_duplicates()
    answer = {tuple(c): liveness_for(dict(zip(org_keys, c))) for c in combos.itertuples(index=False, name=None)}
    keys_emp = list(emp[org_keys].astype(object).where(emp[org_keys].notna(), None).itertuples(index=False, name=None))
    emp["Live"] = [answer[k][0] for k in keys_emp]
    emp["Rule"] = [answer[k][1] for k in keys_emp]
    PROG.note(f"{len(emp):,} employees matched via {len(answer):,} distinct company code / org combinations")
    live_of = dict(zip(emp["PERNR"], emp["Live"]))
    missing_org = [k for k in ORG_ALIASES if org_emp[k] is None and (live[k] != "").any()]

    PROG.step("Address and bank details (PA0006 / PA0009)")
    # optional: permanent address (subtype 1) valid today
    addr, city_missing, addr_future, bank_future = None, set(), {}, {}
    addr_now = bank_now = None                                         # v22
    if f_pa6:
        p6 = read_table(f_pa6)
        c6p, c6s = pick(p6, "pernr"), pick(p6, "subty", required=False)
        c6b, c6e = pick(p6, "begda", required=False), pick(p6, "endda", required=False)
        a = pd.DataFrame({"PERNR": p6[c6p].map(norm_pernr)})
        if c6s:
            a = a[p6[c6s].astype(str).str.strip().str.lstrip("0").isin(["1"])]
        if c6b and c6e:
            b, e = p6.loc[a.index, c6b].map(to_date), p6.loc[a.index, c6e].map(to_date)
            fut = a[(b > TODAY) & (e >= b)].assign(Begin=b)        # v21: record exists but starts later
            addr_future = fut.groupby("PERNR")["Begin"].min().to_dict()
            a = a[(b <= TODAY) & (e >= TODAY)]
        addr = set(a["PERNR"])
        addr_now = p6.loc[a.index].assign(_P=a["PERNR"].values)          # v22: values for the pre-create checks
        c6c = pick(p6, "city", required=False)
        if c6c:
            city_missing = set(a.loc[p6.loc[a.index, c6c].astype(str).str.strip() == "", "PERNR"])
        print(f"PA0006 ({f_pa6.name}): {len(addr)} employees with a permanent address valid today"
              + (f", {len(city_missing)} of them without city" if c6c else ""))

    # optional: bank details IT0009 (subtype BANK_SUBTY) valid today – RPRAPA00 rejects employees without them
    bank = None
    if f_pa9:
        p9 = read_table(f_pa9)
        c9p, c9s = pick(p9, "pernr"), pick(p9, "subty", required=False)
        c9b, c9e = pick(p9, "begda", required=False), pick(p9, "endda", required=False)
        b9 = pd.DataFrame({"PERNR": p9[c9p].map(norm_pernr)})
        if c9s:
            b9 = b9[p9[c9s].astype(str).str.strip().str.lstrip("0") == BANK_SUBTY.lstrip("0")]
        if c9b and c9e:
            b9b, b9e = p9.loc[b9.index, c9b].map(to_date), p9.loc[b9.index, c9e].map(to_date)
            bank_future = b9[(b9b > TODAY) & (b9e >= b9b)].assign(Begin=b9b).groupby("PERNR")["Begin"].min().to_dict()
            b9 = b9[(b9b <= TODAY) & (b9e >= TODAY)]
        bank = set(b9["PERNR"])
        bank_now = p9.loc[b9.index].assign(_P=b9["PERNR"].values)        # v22
        print(f"PA0009 ({f_pa9.name}): {len(bank)} employees with bank details subtype {BANK_SUBTY} valid today"
              f" | {len(set(bank_future) - bank)} more with a future-dated record only")

    def future_txt(d):
        return f"Future dated to {d:%d.%m.%Y}"

    def bank_flag(p):
        if bank is None:
            return ""
        if p in bank:
            return "Yes"
        return future_txt(bank_future[p]) if p in bank_future else "NO"

    def addr_flag(p):
        if addr is None:
            return ""
        if p not in addr:
            return future_txt(addr_future[p]) if p in addr_future else "NO"
        return "Yes, but city empty" if p in city_missing else "Yes"

    # v27: excluded employees (controlling area SLB8 / EE group 9) leave the analysis here but stay on the full list
    emp_all = emp.copy()
    emp = emp[emp["Excluded"] == ""].copy()

    # ---- v24: bank details H1P vs E1P (IT0009 record valid today, per PERNR + subtype) ----
    PROG.step("Bank details: H1P vs E1P (PA0009)")
    BANK_FIELDS = [("banks", "Bank country"), ("bankl", "Bank key"), ("bankn", "Account number"),
                   ("zlsch", "Payment method"), ("emftx", "Payee"), ("bkref", "Bank reference")]
    bank_cmp, bank_cmp_info, bank_cmp_of = pd.DataFrame(), [], {}

    @lru_cache(maxsize=None)                               # v29: pure function – each value worked out once
    def _bnorm(x, key):
        t = re.sub(r"\s+", " ", str(x).strip().upper())
        if re.fullmatch(r"\d+\.0", t):
            t = t[:-2]                                     # Excel turned the number into 123.0
        if key in ("bankn", "bankl"):
            t = t.replace(" ", "").lstrip("0")             # leading zeros are often lost in exports
        return t

    def _mask(v):
        v = str(v).strip()
        v = "" if v.lower() == "nan" else v
        return "" if not v else (("…" + v[-4:] if len(v) > 4 else "…") + f" ({len(v)} chars)")

    def bank_records(path, label):
        t = read_table(path)
        cp, cs = pick(t, "pernr"), pick(t, "subty", required=False)
        cb, ce = pick(t, "begda", required=False), pick(t, "endda", required=False)
        cols = {k: pick(t, k, required=False) for k, _ in BANK_FIELDS}
        d = pd.DataFrame({"PERNR": t[cp].map(norm_pernr),
                          "SUBTY": t[cs].astype(str).str.strip().str.lstrip("0").replace("", "0") if cs else "?"})
        d["Begin"] = t[cb].map(to_date) if cb else pd.NaT
        d["End"] = t[ce].map(to_date) if ce else pd.NaT
        for k, c in cols.items():
            if c:
                d[k] = t[c].astype(str)
        d = d[d["PERNR"] != ""]
        if cb and ce:
            d = d[(d["Begin"] <= TODAY) & (d["End"] >= TODAY)]
        d = d.sort_values("Begin").drop_duplicates(["PERNR", "SUBTY"], keep="last")
        print(f"{label} ({path.name}): {len(d)} PERNR/subtype records valid today; fields: "
              + ", ".join(k for k, c in cols.items() if c))
        return d, {k for k, c in cols.items() if c}

    if f_pa9_h1p and f_pa9_e1p:
        h9, hf = bank_records(f_pa9_h1p, "H1P PA0009")
        e9, ef = bank_records(f_pa9_e1p, "E1P PA0009")
        keys = [k for k, _ in BANK_FIELDS if k in hf and k in ef]
        names = dict(BANK_FIELDS)
        h9 = h9[h9["PERNR"].isin(set(emp["PERNR"]))]                 # v23 exclusions apply here too
        e9 = e9[e9["PERNR"].isin(set(emp["PERNR"]))]
        # v28d: a subtype counts as 'replicated to E1P' only if E1P holds a real share of it (>= 100 records and
        # >= 1% of H1P's); a handful of records (e.g. subtype 0) would otherwise show up as mass 'Missing in E1P'
        _ec, _hc = e9["SUBTY"].value_counts(), h9["SUBTY"].value_counts()
        e_subs = {x for x, n in _ec.items() if n >= 100 and n >= 0.01 * _hc.get(x, 0)}
        skipped = sorted(set(h9["SUBTY"]) - e_subs)
        barely = {x: int(_ec[x]) for x in skipped if x in _ec}
        m = h9.merge(e9, on=["PERNR", "SUBTY"], how="outer", suffixes=("_H", "_E"), indicator=True)
        m = m[m["SUBTY"].isin(e_subs)]                            # subtypes E1P never has are reported, not compared
        rows = []
        for r in fast_records(m):
            if r["_merge"] == "left_only":
                res, diff = "Missing in E1P", []
            elif r["_merge"] == "right_only":
                res, diff = "Only in E1P (no H1P record valid today)", []
            else:
                diff = [names[k] for k in keys if _bnorm(r[k + "_H"], k) != _bnorm(r[k + "_E"], k)]
                res = ("Different: " + ", ".join(diff)) if diff else "Same"
            bd, ed = r.get("Begin_H"), r.get("Begin_E")
            rows.append({
                "PERNR": r["PERNR"], "Subtype": r["SUBTY"], "Result": res,
                "Employment status (H1P)": status_flag(r["PERNR"]),
                "Company code (H1P)": cur_cocd.get(r["PERNR"], ""),
                "H1P valid from": bd.strftime("%d.%m.%Y") if pd.notna(bd) else "",
                "E1P valid from": ed.strftime("%d.%m.%Y") if pd.notna(ed) else "",
                "Start dates differ": ("Yes" if pd.notna(bd) and pd.notna(ed) and bd != ed else ""),
                "Bank country H1P / E1P": f'{r.get("banks_H", "") if "banks" in keys else ""} / {r.get("banks_E", "") if "banks" in keys else ""}'.replace("nan", ""),
                "Bank key H1P / E1P": f'{r.get("bankl_H", "") if "bankl" in keys else ""} / {r.get("bankl_E", "") if "bankl" in keys else ""}'.replace("nan", ""),
                "Account (last 4, length) H1P / E1P": (f'{_mask(r.get("bankn_H", ""))} / {_mask(r.get("bankn_E", ""))}'
                                               if "bankn" in keys else ""),
                "Payment method H1P / E1P": f'{r.get("zlsch_H", "") if "zlsch" in keys else ""} / {r.get("zlsch_E", "") if "zlsch" in keys else ""}'.replace("nan", ""),
                "Payee differs": ("Yes" if "Payee" in diff else "") if "emftx" in keys else "n/a",
            })
        allc = pd.DataFrame(rows)
        if len(allc):
            bank_cmp_of = {(p, s_): res for p, s_, res in zip(allc["PERNR"], allc["Subtype"], allc["Result"])}
            act = allc[allc["Employment status (H1P)"].isin(["Active", ""])]
            bank_cmp = allc[allc["Result"] != "Same"].sort_values(["Result", "PERNR"])
            res_short = act["Result"].map(lambda x: "Different" if x.startswith("Different") else x)
            bank_cmp_info = [("Fields compared", ", ".join(names[k] for k in keys) or "none"),
                             ("Subtypes compared (present in E1P file)", ", ".join("subtype " + x for x in sorted(e_subs)) or "none"),
                             ("Subtypes not compared (not, or hardly, in E1P – not replicated there)",
                              ", ".join("subtype " + x + (f" (E1P {barely[x]} records)" if x in barely else "") for x in skipped) or "none"),
                             *[(f"   active: {k}", int(v)) for k, v in res_short.value_counts().items()],
                             # v28d: same counts per subtype, and how often each field differs
                             *[(f"   active, subtype {k}", int(v)) for k, v in
                               (act["Subtype"] + " – " + res_short).value_counts().sort_index().items()],
                             *_field_diff_counts(act["Result"], "   active, differing field")]
        print("Bank H1P vs E1P: " + " | ".join(f"{k}: {v}" for k, v in bank_cmp_info))
    else:
        print("Bank H1P vs E1P: skipped – needs both an H1P PA0009 file and an E1P PA0009 file (name with 'e1p')")

    # ---- v26: addresses H1P vs E1P (IT0006 record valid today, per PERNR + subtype) ----
    ADDR_FIELDS = [("land1", "Country"), ("region", "Region"), ("pstlz", "Postal code"), ("city", "City"),
                   ("stras", "Street")]
    addr_cmp, addr_cmp_info, addr_cmp_of = pd.DataFrame(), [], {}
    persg_of = dict(zip(emp["PERNR"], emp["PERSG"])) if "PERSG" in emp and emp["PERSG"] is not None else {}

    def addr_records(path, label):
        t = read_table(path)
        cp, cs = pick(t, "pernr"), pick(t, "subty", required=False)
        cb, ce = pick(t, "begda", required=False), pick(t, "endda", required=False)
        cols = {k: pick(t, k, required=False) for k, _ in ADDR_FIELDS}
        d = pd.DataFrame({"PERNR": t[cp].map(norm_pernr),
                          "SUBTY": t[cs].astype(str).str.strip().str.lstrip("0").replace("", "0") if cs else "?"})
        d["Begin"] = t[cb].map(to_date) if cb else pd.NaT
        d["End"] = t[ce].map(to_date) if ce else pd.NaT
        for k, c in cols.items():
            if c:
                d[k] = t[c].astype(str)
        d = d[d["PERNR"] != ""]
        if cb and ce:
            d = d[(d["Begin"] <= TODAY) & (d["End"] >= TODAY)]
        d = d.sort_values("Begin").drop_duplicates(["PERNR", "SUBTY"], keep="last")
        print(f"{label} ({path.name}): {len(d)} PERNR/subtype addresses valid today; fields: "
              + ", ".join(k for k, c in cols.items() if c))
        return d, {k for k, c in cols.items() if c}

    @lru_cache(maxsize=None)                               # v29: pure function – each value worked out once
    def _anorm(x, key):
        t = re.sub(r"\s+", " ", str(x).strip().upper())
        t = "" if t == "NAN" else t
        if re.fullmatch(r"\d+\.0", t):
            t = t[:-2]
        if key in ("pstlz",):
            t = t.replace(" ", "").replace("-", "")
        if key == "region":
            t = t.lstrip("0")
        return t

    if f_pa6_h1p and f_pa6_e1p:
        h6, hf6 = addr_records(f_pa6_h1p, "H1P PA0006")
        e6, ef6 = addr_records(f_pa6_e1p, "E1P PA0006")
        akeys = [k for k, _ in ADDR_FIELDS if k in hf6 and k in ef6]
        anames = dict(ADDR_FIELDS)
        h6 = h6[h6["PERNR"].isin(set(emp["PERNR"]))]                 # v23 exclusions apply here too
        e6 = e6[e6["PERNR"].isin(set(emp["PERNR"]))]
        e6_subs, h6_subs = set(e6["SUBTY"]), set(h6["SUBTY"])
        m6 = h6.merge(e6, on=["PERNR", "SUBTY"], how="outer", suffixes=("_H", "_E"), indicator=True)
        m6 = m6[m6["SUBTY"].isin(e6_subs)]
        arows = []
        for r in fast_records(m6):
            if r["_merge"] == "left_only":
                res, diff = "Missing in E1P", []
            elif r["_merge"] == "right_only":
                res, diff = "Only in E1P (no H1P record valid today)", []
            else:
                diff = [anames[k] for k in akeys if _anorm(r[k + "_H"], k) != _anorm(r[k + "_E"], k)]
                res = ("Different: " + ", ".join(diff)) if diff else "Same"
            bd, ed = r.get("Begin_H"), r.get("Begin_E")
            def _v(k, side):
                v = r.get(f"{k}_{side}", "") if k in akeys else ""
                return "" if str(v).lower() == "nan" else str(v).strip()
            arows.append({
                "PERNR": r["PERNR"], "Address subtype": r["SUBTY"], "Result": res,
                "Employment status (H1P)": status_flag(r["PERNR"]),
                "Company code (H1P)": cur_cocd.get(r["PERNR"], ""),
                "EE group": persg_of.get(r["PERNR"], "") or "",
                "H1P valid from": bd.strftime("%d.%m.%Y") if pd.notna(bd) else "",
                "E1P valid from": ed.strftime("%d.%m.%Y") if pd.notna(ed) else "",
                "Start dates differ": ("Yes" if pd.notna(bd) and pd.notna(ed) and bd != ed else ""),
                "Country H1P / E1P": f'{_v("land1", "H")} / {_v("land1", "E")}',
                "Region H1P / E1P": f'{_v("region", "H")} / {_v("region", "E")}',
                "City / postal code / street differ": ", ".join(x for x in diff if x in ("City", "Postal code", "Street")),
            })
        alla = pd.DataFrame(arows)
        if len(alla):
            addr_cmp_of = {(p, s_): res for p, s_, res in zip(alla["PERNR"], alla["Address subtype"], alla["Result"])}
            act6 = alla[alla["Employment status (H1P)"].isin(["Active", ""])]
            addr_cmp = alla[alla["Result"] != "Same"].sort_values(["Address subtype", "Result", "PERNR"])
            short6 = act6["Address subtype"] + " – " + act6["Result"].map(lambda x: "Different" if x.startswith("Different") else x)
            addr_cmp_info = [("Fields compared", ", ".join(anames[k] for k in akeys) or "none"),
                             ("Subtypes compared (present in E1P file)", ", ".join("subtype " + x for x in sorted(e6_subs)) or "none"),
                             ("Subtypes only in H1P file (not compared – not in E1P at all)",
                              ", ".join("subtype " + x for x in sorted(h6_subs - e6_subs)) or "none"),
                             *[(f"   active, subtype {k}", int(v)) for k, v in short6.value_counts().sort_index().items()],
                             *_field_diff_counts(act6["Result"], "   active, differing field"),
                             # v28d: the most common region mismatches (codes only) – shows mapping patterns
                             *[(f"   region mismatch (country H1P/E1P · region H1P/E1P): {k}", int(v)) for k, v in
                               (act6.loc[act6["Result"].str.contains("Region", na=False), "Country H1P / E1P"] + " · "
                                + act6.loc[act6["Result"].str.contains("Region", na=False), "Region H1P / E1P"])
                               .value_counts().head(15).items()],
                             *_region_facts(act6, e6)]
        print("Address H1P vs E1P: " + " | ".join(f"{k}: {v}" for k, v in addr_cmp_info))
    else:
        print("Address H1P vs E1P: skipped – needs both an H1P PA0006 file and an E1P PA0006 file (name with 'e1p')")

    def addr_cmp_flag(p, sub="1"):
        if not (f_pa6_h1p and f_pa6_e1p):
            return ""
        return addr_cmp_of.get((p, sub), "No record valid today in either")

    def bank_cmp_flag(p, sub=BANK_SUBTY):
        if not (f_pa9_h1p and f_pa9_e1p):
            return ""
        return bank_cmp_of.get((p, sub.lstrip("0") or "0"), "No record valid today in either")

    # v19: IS PERNRs (international assignment, BMHR/BM51) are skipped as agreed with the team – the person's
    # local PERNR carries the vendor. They are listed separately on sheet 'IS PERNRs (skipped)'.
    IS_COCDS = {"BMHR", "BM51"}
    emp["IS"] = emp["CoCd"].isin(IS_COCDS) | emp["VendorCoCd"].isin(IS_COCDS)
    emp_all["IS"] = emp_all["CoCd"].isin(IS_COCDS) | emp_all["VendorCoCd"].isin(IS_COCDS)      # v27

    PROG.step("At-risk employees and causes")
    # 1) employees at risk
    e = emp[(emp["Live"] == "Yes") & ~emp["IS"]].copy()
    if not have_ven:
        e = e.iloc[0:0]          # errors-only mode: no vendor data, so no at-risk list
    mask = pd.Series([((p, c) not in ven_pairs) or ((p, c) in flag_of)
                      for p, c in zip(e["PERNR"], e["VendorCoCd"])], index=e.index, dtype=bool)
    e = e.loc[mask]
    e["VendorFlag"] = [flag_of.get((p, c), "") for p, c in zip(e["PERNR"], e["VendorCoCd"])]
    at_risk = pd.DataFrame({
        "PERNR": e["PERNR"], "Company code": e["VendorCoCd"],
        "CoCd source": e["CoCdSource"],
        "H1P PA0001 CoCd": e["CoCd"],
        "E1P PA0001 vs H1P": e["E1P"],
        "Country": e["CoCd"].map(dict(zip(live["CoCd"], live["Country"]))),
        "GIN (PA0709)": e["PERNR"].map(gin_of).fillna(""),
        "Other PERNRs of same GIN (CoCd)": e["PERNR"].map(other_pernrs),
        "Employment status (PA0000)": e["Status"],
        "Liveness rule matched": e["Rule"],
        "Employee vendor(s) found": e["PERNR"].map(vendors_of).fillna(""),
        "Vendor exists in company codes": e["PERNR"].map(cocds_of).fillna(""),
        "Permanent address (PA0006 sub 1)": e["PERNR"].map(addr_flag),
        "E1P PA0000 vs H1P": e["E1P status"],
        f"Bank details (PA0009 sub {BANK_SUBTY})": e["PERNR"].map(bank_flag),
    })

    def risk_reason(r):
        if r["_flag"]:
            why = f"Vendor exists in {r['Company code']} but has {r['_flag']}"
        elif not r["Employee vendor(s) found"]:
            why = "No employee vendor at all"
        else:
            why = f"Vendor not extended to {r['Company code']} (exists in {r['Vendor exists in company codes']})"
        e1 = r["E1P PA0001 vs H1P"]
        if e1 == "NOT in E1P":
            why += " – employee not in E1P HR copy (IDoc/ALE: check HRMD_A, PFAL)"
        elif e1.startswith("DIFFERENT"):
            why += f" – E1P HR copy out of date ({e1[11:]}; IDoc/ALE: check HRMD_A, PFAL)"
        elif e1 == "Same":
            why += " – HR data in E1P is current: check the vendor job (S01 spool / S02 log / SM35)"
        if r["Permanent address (PA0006 sub 1)"] == "NO":
            why += " – permanent address missing (likely cause)"
        if r["Employment status (PA0000)"] not in ("", "Active"):
            why += f" – {r['Employment status (PA0000)']}"
        return why
    at_risk["_flag"] = e["VendorFlag"].values if len(at_risk) else []
    at_risk["Finding"] = at_risk.apply(risk_reason, axis=1) if len(at_risk) else []
    vendors_in_cocd = ven.groupby("CoCd").size()

    PROG.step("Pre-create checks (will XK01 reject the data?)")
    pre_people = pd.DataFrame({"PERNR": at_risk["PERNR"], "CoCd": at_risk["Company code"]})
    if not len(pre_people):
        pre_people = pd.DataFrame(columns=["PERNR", "CoCd"])
    tmpl = pd.concat(tmpl_parts, ignore_index=True).drop_duplicates(["Vendor", "CoCd"]) if tmpl_parts else None
    pre_risks, pre_team, pre_info = PRE.run_checks(
        folder, pre_people, addr_now, bank_now, ven, tmpl, dict(zip(live["CoCd"], live["Country"])),
        read_table, pick, norm_pernr, norm_cocd, note=PROG.note)
    pre_info += PRE.validate(pre_risks, pre_team, pre_people)
    for _k, _v in pre_info:
        print(f"   {_k:<34} {_v}")
    if len(pre_risks):
        print("   Pre-create risks by check: " + str(pre_risks.groupby(["Check", "Basis"])["PERNR"].nunique().to_dict()))
    risk_txt = (pre_risks.assign(T=pre_risks["Check"] + ": " + pre_risks["Detail"])
                .groupby(["PERNR", "CoCd"])["T"].agg(" | ".join).to_dict()) if len(pre_risks) else {}
    risk_first = (pre_risks.groupby(["PERNR", "CoCd"])["Check"].agg(lambda x: ", ".join(dict.fromkeys(x))).to_dict()
                  if len(pre_risks) else {})
    team_of = {(p, c): (s_, r_) for p, c, s_, r_ in zip(pre_team["PERNR"], pre_team["CoCd"],
                                                        pre_team["Team status"], pre_team["Team reason"])}
    team_p = {p: v for (p, _), v in team_of.items()}
    at_risk["Pre-create risks"] = [risk_txt.get((p, c), "") for p, c in zip(at_risk["PERNR"], at_risk["Company code"])]

    def cause(r):
        """One main cause per employee, in the order the chain breaks."""
        if r["Employment status (PA0000)"] not in ("", "Active"):
            return "0 Leaver / not active in H1P (probably no action)"
        if r["_flag"]:
            return "1 Vendor blocked / flagged for deletion"
        if e1p_cocds and r["Company code"] not in e1p_cocds:
            return "1a Company code does not exist in E1P"
        if create_cocds and r["Company code"] not in create_cocds:
            return "1b Company code not in any RPRAPA00 CREATE variant – vendors are never created"
        e1 = r["E1P PA0001 vs H1P"]
        if e1 == "NOT in E1P":
            return "2 Not in E1P HR copy (IDoc/ALE)"
        if e1.startswith("DIFFERENT"):
            if (r["PERNR"], e1.split()[-1]) in ven_pairs:
                return "3a E1P has another company code – vendor exists THERE (company code mapped differently, or E1P copy not yet updated)"
            return "3b E1P has another company code – no vendor there either"
        s1 = r["E1P PA0000 vs H1P"]
        if s1.startswith("DIFFERENT") or s1 == "NOT in E1P PA0000":
            return "4 E1P employment status differs (ALE update not yet applied or failed)"
        if vendors_in_cocd.get(r["Company code"], 0) == 0:
            return "5 Company code has no employee vendors at all (setup / scope)"
        fut = [v[-10:] for v in (r["Permanent address (PA0006 sub 1)"], r[f"Bank details (PA0009 sub {BANK_SUBTY})"])
               if str(v).startswith("Future dated")]
        if fut and "NO" not in (r["Permanent address (PA0006 sub 1)"], r[f"Bank details (PA0009 sub {BANK_SUBTY})"]):
            d = max(fut, key=lambda x: x[6:] + x[3:5] + x[:2])
            return f"6c Bank/address future dated – vendor expected from {d}"
        if r["Permanent address (PA0006 sub 1)"] == "NO":
            return "6 No permanent address IT0006 subtype 1 (RPRAPA00 rejects)"
        if r[f"Bank details (PA0009 sub {BANK_SUBTY})"] == "NO":
            return f"6b No bank details IT0009 subtype {BANK_SUBTY} (RPRAPA00 rejects)"
        if r["Permanent address (PA0006 sub 1)"] == "Yes, but city empty":
            return "7 City missing in address (XK01 create-vendor error)"
        if (r["PERNR"], r["Company code"]) in risk_first:
            return "7b Data will fail vendor creation (XK01): " + risk_first[(r["PERNR"], r["Company code"])]
        return "8 HR data looks fine – vendor job needs further investigation (SM35, S01 spool / S02 log)"
    at_risk["Cause"] = at_risk.apply(cause, axis=1) if len(at_risk) else []
    at_risk = at_risk.drop(columns=["_flag"])

    PROG.step("Error list")
    # 2) existing errors – every row of the team's error list, all error types
    err_out, err_sum = pd.DataFrame(), pd.DataFrame()
    if f_err:
        er = read_table(f_err)
        rx = re.compile(r"([A-Z]{0,4}\d{5,})\s+is\s+not\s+define\w*\s+in\s+(?:company\s+)*(?:code\s+)*([A-Z0-9]{2,4})\b", re.I)
        rx_id = re.compile(r"^\d{6,8}$")
        c_id, c_msg = pick(er, "empid", required=False), pick(er, "errmsg", required=False)
        c_l2, c_rs = pick(er, "l2", required=False), pick(er, "reason", required=False)
        c_co = pick(er, "cocd", required=False)
        print(f"Errors file {f_err.name}: {len(er)} rows | columns used: employee ID={c_id!r}, message={c_msg!r}, "
              f"L2 comment={c_l2!r}, reason={c_rs!r}, company={c_co!r}")
        gin_norm = {}
        for gn, pl in pernrs_of_gin.items():
            gin_norm.setdefault(str(gn).lstrip("0"), set()).update(pl)

        def id_pernrs(i):
            i = str(i).lstrip("0")
            return sorted(gin_norm.get(i, set()) | ({i} if i in cur_cocd else set())) if i else []

        def error_type(t):
            t = t.lower()
            if rx.search(t):
                return "Vendor not defined in company code"
            if "pernr not found" in t:
                return "Active/valid PERNR not found"
            if "multiple vendor" in t:
                return "Multiple vendors for PERNR + company code"
            if "intercompany" in t:
                return "Intercompany not possible"
            if "mapping" in t:
                return "Incorrect mapping"
            return "FI configuration / other posting error" if t.strip() else "(no message)"

        def l2_category(c):
            c = str(c).lower()
            if not c.strip() or c == "nan":
                return ""
            if "inactive assignment" in c or "maintained as per pc" in c:
                return "Wrong / inactive assignment PERNR"
            if "jurisdiction" in c:
                return "Jurisdiction code (address country ≠ company code country)"
            if "permanent address" in c or ("address" in c and "bank" in c):
                return "Address (and/or bank) missing"
            if "bank" in c:
                return "Bank details missing / invalid"
            if "region" in c:
                return "Region not defined"
            if "created" in c:
                return "Vendor since created – reprocess"
            if any(w in c for w in ("withdrawn", "inactive", "out of office", "non live")):
                return "Employee inactive / withdrawn / not live"
            if any(w in c for w in ("variant", "payment method", "company code in pc")):
                return "Setup: variant / company code / payment method"
            return "Other"

        vcocd_of = dict(zip(emp["PERNR"], emp["VendorCoCd"]))
        risk_cause_of = dict(zip(at_risk["PERNR"], at_risk["Cause"])) if len(at_risk) else {}
        # v20: vendor -> PERNR of its first LFB1 row (was a full LFB1 scan per error row)
        pernr_of_vendor = dict(zip(ven["Vendor"][::-1], ven["PERNR"][::-1]))
        recs = []
        for idx, row in er.iterrows():
            full = " | ".join(str(x) for x in row.values if str(x).strip() and str(x) != "nan")
            if not full:
                continue
            text = str(row[c_msg]).strip() if c_msg else ""
            text = "" if text == "nan" else text
            m = rx.search(text) or rx.search(full)
            emp_id = re.sub(r"\D", "", re.sub(r"\.0+$", "", str(row[c_id]).strip())) if c_id else \
                next((str(x).strip() for x in row.values if rx_id.match(str(x).strip())), "")
            etype = "Vendor not defined in company code" if m else error_type(text or (str(row[c_rs]) if c_rs else full))
            v, c = (norm_vendor(m.group(1)), norm_cocd(m.group(2))) if m else ("", "")
            pern = ""
            if v:
                pern = pernr_of_vendor[v] if v in pernr_of_vendor else \
                    (lambda mm: norm_pernr(mm.group(1)) if mm else "")(re.match(VENDOR_RX, v))
            ids = id_pernrs(emp_id)
            if not pern and ids:     # no vendor in the message: use the employee ID's active PERNR (or the first)
                act_ids = [q for q in ids if status_flag(q) == "Active"]
                pern = (act_ids or ids)[0]
            l2 = str(row[c_l2]).strip() if c_l2 else ""
            recs.append({"Row": idx + 1, "Employee ID": emp_id,
                         "Company (as in list)": str(row[c_co]).strip() if c_co else "",
                         "Error type": etype, "Message": (text or full)[:250],
                         "Reason (team)": str(row[c_rs]).strip() if c_rs else "",
                         "L2 comment (team)": "" if l2 == "nan" else l2,
                         "L2 category": l2_category(l2),
                         "Vendor": v, "Company code": c, "PERNR used": pern})
        err_out = pd.DataFrame(recs)
        if len(err_out):
            key = ["Error type", "Vendor", "Company code", "Employee ID"]
            times = err_out.groupby(key)["Row"].transform("size")
            err_out["Times in list"] = times
            # keep one row per problem; prefer a row that has an L2 comment
            err_out = (err_out.assign(_c=(err_out["L2 comment (team)"] == ""))
                       .sort_values(key + ["_c", "Row"]).drop_duplicates(key).drop(columns="_c")
                       .sort_values("Row"))
            P = err_out["PERNR used"]
            err_out["PERNRs of employee ID (CoCd, status)"] = [
                ", ".join(f"{q} ({cur_cocd.get(q, '?')}, {status_flag(q) or '?'})" for q in id_pernrs(i))
                for i in err_out["Employee ID"]]
            err_out["Vendor PERNR belongs to employee ID"] = [
                ("" if not (i and v) else ("Yes" if p in id_pernrs(i) else ("NO" if id_pernrs(i) else "ID not found")))
                for i, p, v in zip(err_out["Employee ID"], P, err_out["Vendor"])]
            err_out["CoCd Live ITT"] = err_out["Company code"].map(
                lambda c: "" if not c else ("Yes" if c in live_set else ("NO" if c in known_cocd else "not in table")))
            err_out["Vendor in CoCd now (E1P LFB1)"] = [
                "" if not v else (("Yes" if (v, c) in vendor_cocds else "NO") if have_ven else "n/a")
                for v, c in zip(err_out["Vendor"], err_out["Company code"])]
            err_out["Vendor exists in company codes"] = err_out["Vendor"].map(
                agg_join(ven, "Vendor", "CoCd")).fillna("")
            err_out["H1P CoCd today"] = P.map(cur_cocd).fillna("")
            err_out["E1P PA0001 vs H1P"] = [e1p_flag(p, cur_cocd.get(p, "")) if p else "" for p in P]
            err_out["H1P status"] = [status_flag(p) if p else "" for p in P]
            err_out["E1P PA0000 vs H1P"] = [e1p_status_flag(p, status_flag(p)) if p else "" for p in P]
            err_out["Permanent address (E1P PA0006)"] = [addr_flag(p) if p else "" for p in P]
            err_out[f"Bank details (PA0009 sub {BANK_SUBTY})"] = [bank_flag(p) if p else "" for p in P]

            def likely_cause(r):
                t, c, p = r["Error type"], r["Company code"], r["PERNR used"]
                if p in EXCLUDED:                                                  # v23
                    return f"Excluded from check ({EXCLUDED[p]})"
                _ids = id_pernrs(r["Employee ID"]) if r["Employee ID"] else []
                if not p and _ids and all(q in EXCLUDED for q in _ids):
                    return "Excluded from check (" + "; ".join(sorted(set(EXCLUDED[q] for q in _ids))) + ")"
                if t == "Active/valid PERNR not found":
                    ids = id_pernrs(r["Employee ID"])
                    if not r["Employee ID"]:
                        return "No employee ID in the list"
                    if not ids:
                        return "Employee ID not found in H1P (PA0709 GIN / PA0001) – wrong ID or not replicated"
                    if not any(status_flag(q) == "Active" for q in ids):
                        return "No active PERNR in H1P (withdrawn / inactive) – expected error"
                    if r["E1P PA0000 vs H1P"] not in ("", "Same"):
                        return "Active in H1P but not active / missing in E1P (IDoc/ALE)"
                    if gin_e1p_norm and str(r["Employee ID"]).lstrip("0") in gin_norm:   # ID is a GIN in H1P
                        act = {q for q in ids if status_flag(q) == "Active"}
                        e1 = gin_e1p_norm.get(str(r["Employee ID"]).lstrip("0"), set())
                        if not e1:
                            return "Employee ID (GIN) missing in E1P PA0709 – IDoc/ALE (ITT cannot resolve it)"
                        if not (act & e1):
                            return "E1P PA0709 links the employee ID to a different / inactive PERNR – IDoc/ALE"
                    no_ven = [q for q in ids if status_flag(q) == "Active" and (q, vcocd_of.get(q, "")) not in ven_pairs]
                    if no_ven:
                        q = no_ven[0]
                        why = risk_cause_of.get(q, "")
                        return (f"Active PERNR {q} has no employee vendor in {vcocd_of.get(q, '?')} yet – ITT cannot post"
                                + (f" ({why})" if why else ""))
                    return "Active PERNR exists in H1P and E1P – check ITT's employee ID → PERNR mapping"
                if t == "Multiple vendors for PERNR + company code":
                    return "Duplicate employee vendors for one PERNR + company code – block / merge the extra one"
                if t != "Vendor not defined in company code":
                    return "FI configuration / posting data – not employee master data"
                if r["CoCd Live ITT"] in ("NO", "not in table"):
                    return f"{c} not Live ITT – posting should not happen"
                if r["Vendor in CoCd now (E1P LFB1)"] == "Yes":
                    fl = flag_of.get((p, c), "")
                    return f"Vendor exists now but has {fl}" if fl else "Vendor exists now – reprocess the posting"
                if r["Vendor PERNR belongs to employee ID"] == "NO" or r["H1P status"] not in ("", "Active"):
                    return "Vendor of an old / inactive assignment – ITT should use the active PERNR's vendor"
                e1 = r["E1P PA0001 vs H1P"]
                if e1 == "NOT in E1P" or r["E1P PA0000 vs H1P"] == "NOT in E1P PA0000":
                    return "Employee not in E1P HR copy (IDoc/ALE)"
                if r["H1P CoCd today"] and r["H1P CoCd today"] != c:
                    return f"Employee is in {r['H1P CoCd today']} in H1P, not {c} – company code mismatch"
                if e1.startswith("DIFFERENT"):
                    return f"E1P HR copy has another company code ({e1.split()[-1]}) – IDoc/ALE"
                fut = [v[-10:] for v in (r["Permanent address (E1P PA0006)"], r[f"Bank details (PA0009 sub {BANK_SUBTY})"])
                       if str(v).startswith("Future dated")]
                if fut and "NO" not in (r["Permanent address (E1P PA0006)"], r[f"Bank details (PA0009 sub {BANK_SUBTY})"]):
                    return f"Bank/address future dated – vendor expected from {max(fut, key=lambda x: x[6:] + x[3:5] + x[:2])}"
                if r["Permanent address (E1P PA0006)"] == "NO":
                    return "No permanent address – RPRAPA00 rejects"
                if r[f"Bank details (PA0009 sub {BANK_SUBTY})"] == "NO":
                    return f"No bank details (IT0009 sub {BANK_SUBTY}) – RPRAPA00 rejects"
                if r["Permanent address (E1P PA0006)"] == "Yes, but city empty":
                    return "City missing – XK01 error"
                if vendors_in_cocd.get(c, 0) == 0:
                    return f"{c} has no employee vendors at all – no vendor job / variant?"
                return "HR data looks fine – check vendor session (SM35) / S01 spool for this employee"
            err_out["Likely cause (script)"] = err_out.apply(likely_cause, axis=1)
            err_out["Finding"] = err_out["Likely cause (script)"]
            err_sum = (err_out.groupby(["Error type", "Likely cause (script)"])
                       .agg(**{"Unique problems": ("Row", "size"), "Rows in list": ("Times in list", "sum")})
                       .reset_index().sort_values(["Error type", "Unique problems"], ascending=[True, False]))
            print("Errors: %d rows -> %d unique problems" % (int(err_out["Times in list"].sum()), len(err_out)))
            for _, r in err_sum.iterrows():
                print(f"   {r['Unique problems']:4d}  {r['Error type']} | {r['Likely cause (script)']}")

    PROG.step("H1P vs E1P pairs and coverage per company code")
    # 2c) company code pairs H1P -> E1P (counts only): mapping (systematic) or stale (scattered)?
    pairs = pd.DataFrame()
    if e1p_cocd_of is not None:
        d = emp[emp["E1P"].str.startswith("DIFFERENT")].copy()
        d["E1P CoCd"] = d["E1P"].str.split().str[-1]
        if f_pa0:
            d = d.assign(Active=(d["Status"] == "Active"))
        else:
            d = d.assign(Active=True)
        d["Vendor in E1P CoCd"] = [(p, c) in ven_pairs for p, c in zip(d["PERNR"], d["E1P CoCd"])]
        d["Vendor in H1P CoCd"] = [(p, c) in ven_pairs for p, c in zip(d["PERNR"], d["CoCd"])]
        pairs = (d.groupby(["CoCd", "E1P CoCd"])
                 .agg(Employees=("PERNR", "size"), Active=("Active", "sum"),
                      **{"Vendor in E1P CoCd": ("Vendor in E1P CoCd", "sum"),
                         "Vendor in H1P CoCd": ("Vendor in H1P CoCd", "sum")})
                 .reset_index().rename(columns={"CoCd": "H1P CoCd"})
                 .sort_values("Employees", ascending=False))
        tot = len(d)
        top10 = int(pairs["Employees"].head(10).sum()) if len(pairs) else 0
        print("CoCd H1P vs E1P: %d employees differ in %d company-code pairs; top 10 pairs = %d (%.0f%%)"
              % (tot, len(pairs), top10, 100 * top10 / tot if tot else 0))
        print("   same country in both? %d of %d pairs" % (
            int(sum(str(a)[:2] == str(b)[:2] for a, b in zip(pairs["H1P CoCd"], pairs["E1P CoCd"]))), len(pairs)))

    # 2b) coverage per company code (counts only) – shows whether whole company codes are missing
    act = emp[(emp["Live"] == "Yes") & ~emp["IS"]].copy()
    if f_pa0:
        act = act[act["Status"] == "Active"]
    act["HasVendor"] = [(p, c) in ven_pairs for p, c in zip(act["PERNR"], act["VendorCoCd"])]
    cov = (act.groupby("VendorCoCd")["HasVendor"].agg(["size", "sum"]).reset_index()
           .rename(columns={"VendorCoCd": "Company code", "size": "Live ITT employees" + (" (active)" if f_pa0 else ""),
                            "sum": "With vendor in CoCd"}))
    cov["Without vendor"] = cov.iloc[:, 1] - cov["With vendor in CoCd"]
    cov["Coverage %"] = (100 * cov["With vendor in CoCd"] / cov.iloc[:, 1]).round(1)
    vc = ven.groupby("CoCd").size()
    cov["Employee-vendor rows in LFB1 (any status)"] = cov["Company code"].map(vc).fillna(0).astype(int)
    cov["Country"] = cov["Company code"].map(dict(zip(live["CoCd"], live["Country"])))
    if e1p_cocds:
        cov["Exists in E1P (T001)"] = cov["Company code"].map(lambda c: "Yes" if c in e1p_cocds else "NO")
    if create_cocds:
        cov["In RPRAPA00 CREATE variant"] = cov["Company code"].map(lambda c: "Yes" if c in create_cocds else
                                                                    ("only change/refresh" if c in any_cocds else "NO"))
        cov["Several CREATE variants (duplicate risk)"] = cov["Company code"].map(lambda c: ", ".join(multi_create.get(c, [])))
    if len(at_risk):
        piv = (at_risk[at_risk["Cause"].str[0] != "0"].groupby(["Company code", "Cause"]).size()
               .unstack(fill_value=0).reset_index())
        cov = cov.merge(piv, on="Company code", how="left").fillna(0)
    cov = cov.sort_values("Without vendor", ascending=False)
    if have_ven and len(cov):
        print("Coverage: company codes with NO employee vendors at all: %d | below 50%%: %d | 95%% or more: %d"
              % (int((cov["Employee-vendor rows in LFB1 (any status)"] == 0).sum()),
                 int((cov["Coverage %"] < 50).sum()), int((cov["Coverage %"] >= 95).sum())))
        if e1p_cocds:
            print("   live company codes NOT in E1P T001: %d (of which without any vendors: %d)"
                  % (int((cov["Exists in E1P (T001)"] == "NO").sum()),
                     int(((cov["Exists in E1P (T001)"] == "NO") & (cov["Employee-vendor rows in LFB1 (any status)"] == 0)).sum())))
        if create_cocds:
            nv = cov["Employee-vendor rows in LFB1 (any status)"] == 0
            inv = cov["In RPRAPA00 CREATE variant"] == "Yes"
            print("   live company codes NOT in any CREATE variant: %d (of which without any vendors: %d) | "
                  "no vendors although in a CREATE variant: %d"
                  % (int((~inv).sum()), int((~inv & nv).sum()), int((inv & nv).sum())))

    PROG.step("Team views: active in scope, other CoCd, IS, discrepancies")
    # v19 ---------- extra views requested by the team (25 Nov) ----------
    vendors_at = agg_join(link, ["PERNR", "CoCd"], "Vendor").to_dict()
    n_at = link.groupby(["PERNR", "CoCd"])["Vendor"].nunique().to_dict()
    country_of = dict(zip(live["CoCd"], live["Country"]))
    cause_of = dict(zip(at_risk["PERNR"], at_risk["Cause"])) if len(at_risk) else {}

    def vendor_status(p, c):
        if (p, c) in ven_pairs:
            if n_at.get((p, c), 0) > 1:
                return "Multiple vendors in company code"
            if (p, c) in flag_of:
                return f"Vendor exists but {flag_of[(p, c)]}"
            return "OK"
        if p in vendors_of.index:
            return "Vendor only in other company code(s)"
        return "Missing – no employee vendor at all"

    # (2) all active in-scope employees, OK or not
    ais = emp[(emp["Live"] == "Yes") & ~emp["IS"]].copy()
    if f_pa0:
        ais = ais[ais["Status"] == "Active"]
    active_scope = pd.DataFrame({
        "PERNR": ais["PERNR"],
        "GIN (PA0709)": ais["PERNR"].map(gin_of).fillna(""),
        "Company code": ais["VendorCoCd"],
        "Country": ais["VendorCoCd"].map(country_of),
        "Vendor(s) in company code": [vendors_at.get((p, c), "") for p, c in zip(ais["PERNR"], ais["VendorCoCd"])],
        "Vendor status": [vendor_status(p, c) for p, c in zip(ais["PERNR"], ais["VendorCoCd"])],
        "All employee vendors": ais["PERNR"].map(vendors_of).fillna(""),
        "Vendor exists in company codes": ais["PERNR"].map(cocds_of).fillna(""),
        "E1P PA0001 vs H1P": ais["E1P"],
        "Cause (if not OK)": ais["PERNR"].map(cause_of).fillna(""),
        # v22: the team's SM35 findings carried over, and the pre-create checks
        "Team: vendor creation status": [team_of.get((p, c), team_p.get(p, ("", "")))[0]
                                         for p, c in zip(ais["PERNR"], ais["VendorCoCd"])],
        "Team: reason for failure": [team_of.get((p, c), team_p.get(p, ("", "")))[1]
                                     for p, c in zip(ais["PERNR"], ais["VendorCoCd"])],
        "Pre-create risks": [risk_txt.get((p, c), "") for p, c in zip(ais["PERNR"], ais["VendorCoCd"])],
        # v24
        "EE group": ais["PERSG"] if "PERSG" in ais and ais["PERSG"] is not None else "",
        "EE subgroup": ais["PERSK"] if "PERSK" in ais and ais["PERSK"] is not None else "",
        "Permanent address (PA0006 sub 1)": ais["PERNR"].map(addr_flag),
        f"Bank H1P vs E1P (sub {BANK_SUBTY})": ais["PERNR"].map(bank_cmp_flag),
        "Address H1P vs E1P (sub 1)": ais["PERNR"].map(addr_cmp_flag),                      # v26
    }) if have_ven else pd.DataFrame()

    # v27: requirement group, and the full list of active live employees (incl. IS PERNRs and excluded ones)
    def _persg(df):
        return (df["PERSG"] if "PERSG" in df and df["PERSG"] is not None else pd.Series("", index=df.index)).fillna("").astype(str)

    def req_group(persg, excluded="", is_=False):
        if excluded:
            return REQ_EXCL
        if is_:
            return REQ_IS
        return REQ_KNOWN if str(persg).strip() in KNOWN_PERSG else REQ_MAIN

    full_scope = pd.DataFrame()
    if len(active_scope):
        active_scope.insert(1, "Requirement group", [req_group(g) for g in _persg(ais)])
        xs = emp_all[(emp_all["Live"] == "Yes") & ((emp_all["Excluded"] != "") | emp_all["IS"])].copy()
        if f_pa0:
            xs = xs[xs["Status"] == "Active"]
        _na = lambda df, txt: pd.Series(txt, index=df.index)
        extra = pd.DataFrame({
            "PERNR": xs["PERNR"],
            "Requirement group": [req_group(g, x, i) for g, x, i in zip(_persg(xs), xs["Excluded"], xs["IS"])],
            "GIN (PA0709)": xs["PERNR"].map(gin_of).fillna(""),
            "Company code": xs["VendorCoCd"],
            "Country": xs["VendorCoCd"].map(country_of),
            "Vendor(s) in company code": [vendors_at.get((p, c), "") for p, c in zip(xs["PERNR"], xs["VendorCoCd"])],
            "Vendor status": [vendor_status(p, c) for p, c in zip(xs["PERNR"], xs["VendorCoCd"])],
            "All employee vendors": xs["PERNR"].map(vendors_of).fillna(""),
            "Vendor exists in company codes": xs["PERNR"].map(cocds_of).fillna(""),
            "E1P PA0001 vs H1P": xs["E1P"],
            "Cause (if not OK)": [("Not analysed – excluded (" + x + ")") if x else
                                  "Not analysed – IS PERNR, the local PERNR carries the vendor"
                                  for x in xs["Excluded"]],
            "EE group": _persg(xs),
            "EE subgroup": (xs["PERSK"] if "PERSK" in xs and xs["PERSK"] is not None else _na(xs, "")),
            "Permanent address (PA0006 sub 1)": xs["PERNR"].map(addr_flag),
            f"Bank H1P vs E1P (sub {BANK_SUBTY})": _na(xs, "n/a (not compared)"),
            "Address H1P vs E1P (sub 1)": _na(xs, "n/a (not compared)"),
        })
        full_scope = pd.concat([active_scope, extra], ignore_index=True)[active_scope.columns].fillna("")
        full_scope = full_scope.sort_values(["Requirement group", "Vendor status", "PERNR"], kind="stable")
        # v28g: every field the population can be filtered on, as plain columns
        _is = emp_all.drop_duplicates("PERNR", keep="last").set_index("PERNR")["IS"]
        full_scope["Controlling area"] = full_scope["PERNR"].map(KOKRS_OF).fillna("")
        full_scope["Cost center"] = full_scope["PERNR"].map(KOSTL_OF).fillna("")
        full_scope["IS PERNR (BMHR/BM51)"] = full_scope["PERNR"].map(_is).map({True: "Yes", False: "No"}).fillna("No")
        print("Full list (all active live employees): %d | %s"
              % (len(full_scope), full_scope["Requirement group"].value_counts().to_dict()))

    # v24: missing permanent / mailing address (IT0006 sub 1) by employee group + subgroup, active in scope
    addr_grp = pd.DataFrame()
    if addr is not None and len(ais):
        g = pd.DataFrame({"EE group": (ais["PERSG"] if ais.get("PERSG") is not None else pd.Series("", index=ais.index)).fillna("").replace("", "(blank)"),
                          "EE subgroup": (ais["PERSK"] if ais.get("PERSK") is not None else pd.Series("", index=ais.index)).fillna("").replace("", "(blank)"),
                          "CoCd": ais["VendorCoCd"], "A": ais["PERNR"].map(addr_flag)})
        g["No address"] = g["A"] == "NO"
        g["Future-dated only"] = g["A"].str.startswith("Future")
        g["City empty"] = g["A"] == "Yes, but city empty"
        g["Missing (any)"] = g["No address"] | g["Future-dated only"] | g["City empty"]
        if f_pa6_h1p and f_pa6_e1p:                                                         # v26
            g["C"] = ais["PERNR"].map(addr_cmp_flag)
            g["No address in E1P, but in H1P"] = g["No address"] & (g["C"] == "Missing in E1P")
            g["No address in H1P either"] = g["No address"] & (g["C"] != "Missing in E1P")
        addr_grp = g.groupby(["EE group", "EE subgroup"]).agg(
            **{"Active employees in scope": ("A", "size"), "No address": ("No address", "sum"),
               "Future-dated only": ("Future-dated only", "sum"), "City empty": ("City empty", "sum"),
               "Missing (any)": ("Missing (any)", "sum"),
               **({"No address in E1P, but in H1P": ("No address in E1P, but in H1P", "sum"),
                   "No address in H1P either": ("No address in H1P either", "sum")}
                  if "No address in H1P either" in g else {})}).reset_index()
        addr_grp["% missing"] = (addr_grp["Missing (any)"] / addr_grp["Active employees in scope"]).round(3)
        top = (g[g["Missing (any)"]].groupby(["EE group", "EE subgroup", "CoCd"]).size().reset_index(name="n")
               .sort_values("n", ascending=False).groupby(["EE group", "EE subgroup"])
               .apply(lambda d: ", ".join(f"{c} ({n})" for c, n in zip(d["CoCd"].head(5), d["n"].head(5))))
               if g["Missing (any)"].any() else pd.Series(dtype=str))
        addr_grp["Company codes with most missing (top 5)"] = [top.get((a, b), "") for a, b in
                                                               zip(addr_grp["EE group"], addr_grp["EE subgroup"])]
        addr_grp = addr_grp.sort_values(["Missing (any)", "% missing"], ascending=False)
        print("Missing address by EE group/subgroup: %d groups, %d active employees missing"
              % (len(addr_grp), int(addr_grp["Missing (any)"].sum())))
    if len(active_scope):
        print("Active in scope (IS PERNRs skipped): %d | vendor status: %s"
              % (len(active_scope), active_scope["Vendor status"].value_counts().to_dict()))

    # (3) vendor sits only in an old / other company code (typical after a transfer)
    old_cocd = pd.DataFrame()
    if len(active_scope):
        o = active_scope[active_scope["Vendor status"] == "Vendor only in other company code(s)"].copy()
        o["Other PERNRs of same GIN (CoCd)"] = o["PERNR"].map(other_pernrs)
        o["CREA_CC would extend it?"] = o["Company code"].map(
            lambda c: "Yes – company code in a CREATE variant" if c in create_cocds else
            ("NO – company code in no CREATE variant" if create_cocds else ""))
        old_cocd = o[["PERNR", "GIN (PA0709)", "Company code", "Country", "All employee vendors",
                      "Vendor exists in company codes", "Other PERNRs of same GIN (CoCd)", "E1P PA0001 vs H1P",
                      "CREA_CC would extend it?", "Cause (if not OK)"]]

    # (4) IS PERNRs – skipped, listed for reference
    isd = emp[(emp["Live"] == "Yes") & emp["IS"]]
    is_sheet = pd.DataFrame({
        "PERNR": isd["PERNR"], "Company code": isd["CoCd"], "Employment status (PA0000)": isd["Status"],
        "GIN (PA0709)": isd["PERNR"].map(gin_of).fillna(""),
        "Other PERNRs of same GIN (CoCd)": isd["PERNR"].map(other_pernrs),
        "Employee vendor(s) found": isd["PERNR"].map(vendors_of).fillna(""),
        "Vendor exists in company codes": isd["PERNR"].map(cocds_of).fillna(""),
    }).sort_values("Employment status (PA0000)")
    print("IS PERNRs skipped (BMHR/BM51, live): %d, of which active: %d"
          % (len(is_sheet), int((is_sheet["Employment status (PA0000)"] == "Active").sum())))

    # (5) H1P vs E1P: separate deliberate mappings from real discrepancies
    disc = pd.DataFrame()
    if e1p_cocd_of is not None:
        def pair_type(h, e1):
            if e1 == "NONL":
                return "Placeholder NONL (expected)"
            if e1p_cocds and h not in e1p_cocds:
                return "H1P company code not in E1P (T001)"
            return "Real discrepancy – check IDoc/ALE"
        if len(pairs):
            pairs.insert(2, "Type", [pair_type(h, e1) for h, e1 in zip(pairs["H1P CoCd"], pairs["E1P CoCd"])])
        dd = emp[(emp["E1P"].str.startswith("DIFFERENT") | (emp["E1P"] == "NOT in E1P")) & ~emp["IS"]].copy()
        if f_pa0:
            dd = dd[dd["Status"] == "Active"]
        dd["E1P CoCd"] = dd["E1P"].map(lambda x: x.split()[-1] if x.startswith("DIFFERENT") else "")
        dd = dd[dd["E1P CoCd"] != "NONL"]
        if e1p_cocds:
            dd = dd[dd["CoCd"].isin(e1p_cocds)]

        def ctry(c):
            return country_of.get(c) or str(c)[:2]
        disc = pd.DataFrame({
            "PERNR": dd["PERNR"], "GIN (PA0709)": dd["PERNR"].map(gin_of).fillna(""),
            "H1P CoCd": dd["CoCd"], "E1P CoCd": dd["E1P CoCd"].replace("", "NOT in E1P"),
            "Type": dd["E1P"].map(lambda x: "Not in E1P at all" if x == "NOT in E1P" else "Different company code"),
            "Cross-country?": ["" if not e1 else ("Yes" if ctry(h) != ctry(e1) else "No")
                               for h, e1 in zip(dd["CoCd"], dd["E1P CoCd"])],
            "Live ITT (H1P CoCd)": dd["Live"],
            "E1P PA0000 vs H1P": dd["E1P status"],
            "Vendor in H1P CoCd": ["Yes" if (p, c) in ven_pairs else "NO" for p, c in zip(dd["PERNR"], dd["CoCd"])],
            "Vendor in E1P CoCd": ["Yes" if e1 and (p, e1) in ven_pairs else ("" if not e1 else "NO")
                                   for p, e1 in zip(dd["PERNR"], dd["E1P CoCd"])],
            "Other PERNRs of same GIN (CoCd)": dd["PERNR"].map(other_pernrs),
        }).sort_values(["Type", "H1P CoCd"])
        print("H1P vs E1P real discrepancies (active, not IS, not NONL, H1P CoCd exists in E1P): %d | %s"
              % (len(disc), disc["Type"].value_counts().to_dict() if len(disc) else {}))

    # 3) employees in company codes not in the liveness table (info)
    # employees whose liveness result is NOT 'Yes' (by design this tab only holds NO / Not in table / No matching rule)
    nl = emp[emp["Live"] != "Yes"].assign(IsActive=(emp["Status"] == "Active") if f_pa0 else False)
    unknown = (nl.groupby(["CoCd", "Live"]).agg(**{"Employees (all statuses)": ("PERNR", "size"),
                                                   "of which active": ("IsActive", "sum")})
               .reset_index().rename(columns={"CoCd": "Company code", "Live": "Liveness result"})
               .sort_values("of which active", ascending=False))

    PROG.step("Summary")
    # v21: when was each extract pulled?
    _tables = [("liveness", "ZHUM_LIVENESS"), ("lfb1", "LFB1"), ("t001", "T001"), ("pa0017", "PA0017"),
               ("pa0001", "PA0001"), ("pa001", "PA0001"), ("pa0000", "PA0000"), ("pa0006", "PA0006"),
               ("pa0009", "PA0009"), ("pa0709", "PA0709"), ("tbtcp", "TBTCP"), ("variant", "Variant print"),
               ("error", "Error list (client)")]
    ext_rows = []
    for pth, n in FILES_READ.items():
        low = pth.name.lower()
        d, src = extract_date(pth)
        ext_rows.append({"File": pth.name,
                         "Table": next((t for k, t in _tables if k in low), ""),
                         "System": "E1P" if "e1p" in low else ("H1P" if "h1p" in low else ""),
                         "Rows read": n, "Pulled": d.strftime("%d.%m.%Y"), "Date taken from": src,
                         "Age (days)": (TODAY.date() - d).days})
    extracts = pd.DataFrame(ext_rows).sort_values("Age (days)", ascending=False) if ext_rows else pd.DataFrame()
    if len(extracts):
        ages = extracts["Age (days)"]
        oldest = extracts.iloc[0]
        ext_range = (f'{extracts["Pulled"].iloc[0]} – {extracts["Pulled"].iloc[-1]}'
                     + (f" | WARNING: {oldest['File']} is {int(ages.max())} days old" if ages.max() > 7 else "")
                     + (" | extracts more than 2 days apart" if ages.max() - ages.min() > 2 else ""))
        print("Extracts pulled: " + ext_range)
    else:
        ext_range = "n/a"
    # v28: population funnel – which employees the headline numbers are about
    _pa = emp_all
    _lv = _pa[_pa["Live"] == "Yes"]
    _ac = _lv[_lv["Status"] == "Active"] if f_pa0 else _lv
    _ex = _ac[_ac["Excluded"] != ""]
    _ex9 = int(_ex["Excluded"].str.contains("employee group").sum())
    _exc = int(_ex["Excluded"].str.contains("controlling area").sum())
    _rest = _ac[_ac["Excluded"] == ""]
    _is = _rest[_rest["IS"]]
    _rest = _rest[~_rest["IS"]]
    _pg = (_rest["PERSG"] if "PERSG" in _rest and _rest["PERSG"] is not None
           else pd.Series("", index=_rest.index)).fillna("").astype(str).str.strip()
    _kn = _rest[_pg.isin(KNOWN_PERSG)]
    _main = _rest[~_pg.isin(KNOWN_PERSG)]
    POP_STEPS = [
        ("1", "H1P employees with a PA0001 record valid today", f"H1P PA0001: BEGDA ≤ {TODAY:%d.%m.%Y} ≤ ENDDA, one row per PERNR",
         len(_pa), ""),
        ("2", f"…in a live ITT company code / org unit ({LIVE_COLUMN})",
         "ZHUM_LIVENESS rules valid today with the Live ITT box ticked; most specific rule wins", len(_lv),
         len(_pa) - len(_lv)),
        ("3", "…and active", "H1P PA0000 employment status 3 (active) today" if f_pa0 else "NOT APPLIED – no PA0000 file",
         len(_ac), len(_lv) - len(_ac)),
        ("4", f"…not EE group {'/'.join(sorted(EXCLUDE_PERSG))} and not controlling area {'/'.join(sorted(EXCLUDE_KOKRS))}",
         f"H1P PA0001-PERSG = {'/'.join(sorted(EXCLUDE_PERSG))} ({_ex9:,}) or PA0001-KOKRS = "
         f"{'/'.join(sorted(EXCLUDE_KOKRS))} ({_exc:,}) removed – they don't need an employee vendor",
         len(_ac) - len(_ex), len(_ex)),
        ("5", "…not an IS PERNR", "Company code BMHR/BM51 removed – the person's local PERNR carries the vendor",
         len(_ac) - len(_ex) - len(_is), len(_is)),
        ("6", f"…not EE group {' / '.join(sorted(KNOWN_PERSG))}",
         "International Mobile / Intl Commuter shown separately (People Connect doesn't force an address for them)",
         len(_main), len(_kn)),
        ("=", "MAIN POPULATION – the Dashboard cards and sections B, 1-7",
         "Requirement group 'Main – other EE groups' on 'Active in scope'", len(_main), ""),
    ]
    POP_OPTIONS = [
        ("Live ITT company codes only (ZHUM_LIVENESS)", "Applied", "Employees outside live company codes are not counted."),
        ("Record valid today (PA0001, PA0000, PA0006, PA0009, PA0017)", "Applied",
         f"'Today' = run date {TODAY:%d.%m.%Y}. Future-dated records count from their start date."),
        ("Active employees only (PA0000 status 3)", "Applied" if f_pa0 else "Not applied (no PA0000 file)",
         "The 'At risk' sheet also lists leavers, as cause 0, so it is larger than the main population."),
        (f"Exclude employee group {'/'.join(sorted(EXCLUDE_PERSG))} (External/Contract)", "Applied", "Agreed: no employee vendor needed."),
        (f"Exclude controlling area {'/'.join(sorted(EXCLUDE_KOKRS))}", "Applied",
         "Agreed: no employee vendor needed. SLB8 is a controlling area (PA0001-KOKRS); earlier versions looked for it as a cost centre / company code and excluded nobody."),
        ("Skip IS PERNRs (company codes BMHR/BM51)", "Applied", "The local PERNR carries the vendor."),
        (f"EE groups {' / '.join(sorted(KNOWN_PERSG))} (International Mobile / Intl Commuter)", "Shown separately",
         "Not in the main numbers; visible in section A and on 'Active in scope' (Requirement group 'Known')."),
        ("Company code used: IT0017 travel company code over IT0001", "Applied",
         "If IT0017 is maintained and different, the vendor is expected there (same rule as RPRAPA00)."),
        ("Company codes that don't exist in E1P (cause 1a)", "Counted, not filtered",
         "Included in the numbers with cause 1a. Remove them if they are agreed to be out of scope."),
        ("Company codes in no RPRAPA00 CREATE variant (cause 1b)", "Counted, not filtered", "Included with cause 1b."),
        ("Bank / address future dated (cause 6c)", "Counted, not filtered", "Vendor expected from the start date."),
        ("Cost centre filters", "Not applied", "No cost centre is excluded."),
        ("People Connect population (non-contract, live)", "Not applied yet", "Pending the PC extract comparison."),
        ("Country or company code selection", "Not applied", "All live company codes are included."),
    ]

    # summary
    summary = pd.DataFrame([
        ("Run date", TODAY.strftime("%Y-%m-%d")),
        ("Scope column", LIVE_COLUMN),
        ("Company codes in liveness table", len(known_cocd)),
        (f"…of which {LIVE_COLUMN}", len(live_set)),
        ("Vendor/company-code rows (LFB1)", len(ven)),
        ("Employees EXCLUDED (controlling area %s / employee group %s)" % ("/".join(sorted(EXCLUDE_KOKRS)), "/".join(sorted(EXCLUDE_PERSG))),
         f"{len(EXCLUDED)} (controlling area: {n_ex_k}, employee group: {n_ex_g})"),
        ("Employees with PA0001 valid today", len(emp)),
        ("…of which leavers / not active (PA0000)", int((~emp["Status"].isin(["Active"])).sum()) if f_pa0 else "n/a (no pa0000 file)"),
        (f"Employees in a {LIVE_COLUMN} rule (all statuses)", int((emp["Live"] == "Yes").sum())),
        ("PERNRs found in both LFB1 and PA0001", len(set(ven["PERNR"]) & set(emp["PERNR"]))),
        ("Liveness rules valid today", len(live)),
        ("WARNING: rules use fields missing from PA0001", ", ".join(missing_org) or "none"),
        ("Mode", "full check" if have_ven else "ERRORS ONLY – no E1P LFB1 file, so no at-risk list"),
        ("Employees with IT0017 company code different from IT0001", int((emp["CoCdSource"] == "IT0017").sum()) if f_017 else "n/a (no pa0017 file)"),
        ("Employees NOT in E1P HR copy / DIFFERENT CoCd in E1P",
         f'{int((emp["E1P"] == "NOT in E1P").sum())} / {int(emp["E1P"].str.startswith("DIFFERENT").sum())}' if f_pa1_e1p else "n/a (no E1P pa0001 file)"),
        ("IS PERNRs skipped (BMHR/BM51) / of which active",
         f'{len(is_sheet)} / {int((is_sheet["Employment status (PA0000)"] == "Active").sum())}'),
        ("Active employees in scope (IS PERNRs skipped)", len(active_scope) if len(active_scope) else "n/a"),
        *[(f"   requirement group: {k}", f"{int(n)} employees, {int(m)} without a vendor (status ≠ OK)")
          for k, n, m in (full_scope.assign(_m=full_scope["Vendor status"] != "OK")
                          .groupby("Requirement group").agg(n=("PERNR", "size"), m=("_m", "sum"))
                          .reset_index().itertuples(index=False, name=None) if len(full_scope) else [])],
        *[(f"   vendor status: {k}", int(v)) for k, v in
          (active_scope["Vendor status"].value_counts().items() if len(active_scope) else [])],
        ("Active employees whose vendor is only in another company code", len(old_cocd)),
        ("Active in scope missing permanent address (IT0006 sub 1) – see 'Missing address by EE group'",
         int(addr_grp["Missing (any)"].sum()) if len(addr_grp) else ("n/a (no pa0006 file)" if addr is None else 0)),
        ("Address H1P vs E1P (PA0006, record valid today)",
         "compared – see 'Address H1P vs E1P'" if (f_pa6_h1p and f_pa6_e1p) else "n/a (needs H1P and E1P pa0006 files)"),
        *[("   " + k.strip(), v) for k, v in addr_cmp_info],
        ("Bank details H1P vs E1P (PA0009, record valid today)",
         "compared – see 'Bank H1P vs E1P'" if (f_pa9_h1p and f_pa9_e1p) else "n/a (needs H1P and E1P pa0009 files)"),
        *[("   " + k.strip(), v) for k, v in bank_cmp_info],
        ("H1P vs E1P real discrepancies (active; NONL / not-in-E1P company codes excluded)",
         len(disc) if e1p_cocd_of is not None else "n/a (no E1P pa0001 file)"),
        ("Company codes in more than one RPRAPA00 CREATE variant",
         (f"{len(multi_create)}: " + ", ".join(sorted(multi_create)[:25]) + (" …" if len(multi_create) > 25 else "")
          if multi_create else "none") if len(var) else "n/a (no variants file)"),
        ("AT RISK: no vendor in their company code", len(at_risk) if have_ven else "n/a (no E1P LFB1)"),
        *[(f"   cause: {k}", int(v)) for k, v in (at_risk["Cause"].value_counts().sort_index().items() if len(at_risk) else [])],
        ("Employees NOT in E1P PA0000 / DIFFERENT status in E1P",
         f'{int((emp["E1P status"] == "NOT in E1P PA0000").sum())} / {int(emp["E1P status"].str.startswith("DIFFERENT").sum())}' if f_pa0_e1p else "n/a (no E1P pa0000 file)"),
        ("…of which ACTIVE (PA0000 status 3) – the real exposure",
         int((at_risk["Employment status (PA0000)"] == "Active").sum()) if f_pa0 and len(at_risk) else "n/a"),
        ("…of which leavers / not active", int((at_risk["Employment status (PA0000)"] != "Active").sum()) if f_pa0 and len(at_risk) else ("n/a" if not f_pa0 else 0)),
        ("…of which vendor exists but blocked / marked for deletion", int(at_risk["Finding"].str.contains("but has").sum()) if len(at_risk) else 0),
        ("…of which no employee vendor at all", int((at_risk["Employee vendor(s) found"] == "").sum()) if len(at_risk) else 0),
        ("Pre-create risks: employees / findings (sheet 'Pre-create risks')",
         f"{pre_risks['PERNR'].nunique()} / {len(pre_risks)}" if len(pre_risks) else 0),
        *[(f"   check: {k}", int(v)) for k, v in
          (pre_risks.groupby("Check")["PERNR"].nunique().sort_values(ascending=False).items() if len(pre_risks) else [])],
        *[(f"   {k.strip()}", v) for k, v in pre_info if k.strip().startswith(("Team 'Unsuccessful'", "caught"))],
        ("…of which permanent address missing", "n/a (no pa0006 file)" if addr is None else int((at_risk["Permanent address (PA0006 sub 1)"] == "NO").sum())),
        ("Error list: rows / unique problems", f'{int(err_out["Times in list"].sum())} / {len(err_out)}' if len(err_out) else "no errors file"),
        ("…vendor errors where the vendor exists now (reprocess)",
         int(err_out["Likely cause (script)"].str.startswith("Vendor exists now").sum()) if len(err_out) else 0),
        ("Files used", ", ".join(p.name for p in [f_live, *f_lfb1s, f_pa1, f_pa1_e1p, f_017, f_pa0, f_pa0_e1p, f_709, f_err, f_pa6, f_pa9, f_pa9_h1p, f_pa6_h1p] if p)),
        ("Extracts pulled (oldest – newest)", ext_range),
    ], columns=["Item", "Value"])

    # short explanation per summary line: which table(s) the value comes from / was checked against
    HOW = [
        ("Run date", "Date the script ran; 'valid today' everywhere means valid on this date."),
        ("Scope column", "ZHUM_LIVENESS column used to decide whether an employee is in scope."),
        ("Company codes in liveness table", "Distinct company codes in the ZHUM_LIVENESS extract."),
        ("…of which Live", "Company codes with at least one rule valid today where the scope column is ticked."),
        ("Vendor/company-code rows", "Rows in the E1P LFB1 extract (employee vendors): one row = one vendor in one "
                                     "company code."),
        ("Employees with PA0001 valid today", "H1P PA0001: one record per PERNR valid today."),
        ("…of which leavers / not active (PA0000)", "H1P PA0000: employment status today other than 3 (active)."),
        ("Employees in a Live", "H1P PA0001 employees matched against the ZHUM_LIVENESS rules (most specific rule "
                                "wins) with result Yes. Includes leavers."),
        ("PERNRs found in both LFB1 and PA0001", "PERNRs in E1P LFB1-PERNR that also exist in H1P PA0001 "
                                                 "(compared without leading zeros)."),
        ("Liveness rules valid today", "Rows in ZHUM_LIVENESS valid today (start ≤ today ≤ end)."),
        ("WARNING", "Org fields used in liveness rules that are missing from the PA0001 extract – rules on them "
                    "cannot be matched."),
        ("Mode", "'full check' when an E1P LFB1 file is present; otherwise only the error list is analysed."),
        ("Employees with IT0017", "H1P PA0017 company code valid today that differs from PA0001 – used instead of "
                                  "IT0001 for the vendor check."),
        ("Employees NOT in E1P HR copy", "H1P PA0001 compared with E1P PA0001 for the same PERNR: missing in E1P / "
                                         "E1P has a different company code."),
        ("IS PERNRs skipped", "Employees in BMHR/BM51 (international-assignment PERNRs) in a Live rule – skipped "
                              "as agreed; the person's local PERNR carries the vendor. Listed on 'IS PERNRs (skipped)'."),
        ("Active employees in scope", "H1P PA0001 employees in a Live ITT rule, active in H1P PA0000, IS PERNRs "
                                      "excluded. Full list on 'Active in scope'."),
        ("   vendor status:", "E1P LFB1 checked for PERNR + company code: OK / missing / only in another company "
                              "code / several vendors / blocked. See 'Active in scope'."),
        ("Active employees whose vendor is only", "Active in scope, no vendor in their company code, but a vendor "
                                                  "with their PERNR exists in another company code (typical after a "
                                                  "transfer). See 'Vendor in other CoCd'."),
        ("H1P vs E1P real discrepancies", "Active employees (not IS) whose company code in E1P PA0001 differs from "
                                          "H1P or who are missing in E1P – excluding the NONL placeholder and H1P "
                                          "company codes that do not exist in E1P T001. See 'H1P vs E1P discrepancies'."),
        ("Company codes in more than one", "From the RPRAPA00 variant print: company codes listed in two or more "
                                           "create variants. Two chains can then create a vendor for the same "
                                           "employee. See 'RPRAPA00 variants' and 'Coverage by CoCd'."),
        ("AT RISK", "Employees in a Live rule (IS PERNRs skipped) with no vendor in E1P LFB1 for PERNR + company "
                    "code (or only a blocked / deleted one). Details on sheet 'At risk'."),
        ("   cause:", "One main cause per at-risk employee – first matching check; full list on sheet 'At risk'."),
        ("Employees NOT in E1P PA0000", "H1P PA0000 compared with E1P PA0000 (status today): missing in E1P / "
                                        "different status."),
        ("…of which ACTIVE", "At-risk employees with status 3 in H1P PA0000 – the employees ITT can really post for."),
        ("…of which leavers / not active", "At-risk employees not active in H1P PA0000 (cause 0)."),
        ("…of which vendor exists but blocked", "At-risk employees whose vendor in E1P LFB1 has a posting block "
                                                "(SPERR) or deletion flag (LOEVM)."),
        ("…of which no employee vendor at all", "At-risk employees with no vendor in any company code in E1P LFB1."),
        ("…of which permanent address missing", "At-risk employees without IT0006 subtype 1 valid today (E1P PA0006)."),
        ("Error list", "Rows in the client's error file and unique PERNR / company code / error combinations after "
                       "removing repeats. Details on 'Error summary' / 'Error check'."),
        ("…vendor errors where the vendor exists now", "Errors 'vendor not defined' where E1P LFB1 now has a vendor "
                                                       "for that PERNR + company code – reprocess the expense."),
        ("Files used", "Extract files the script found and read in the folder."),
        ("Extracts pulled", "Date each extract was pulled: a date in the file name if it has one, otherwise the "
                            "file's last-modified date. 'Valid today' checks use the run date, so an older extract "
                            "can miss changes made since. Details on sheet 'Extracts used'."),
    ]

    def how_found(item):
        for prefix, text in HOW:
            if str(item).startswith(prefix):
                return text
        return ""
    summary["How it was found"] = summary["Item"].map(how_found)

    PROG.step("Writing the Excel workbook")
    # v28f: a FULL workbook (everything) and a LIGHT one to share (issues only; big reference sheets left out)
    _modes = [m for m, on in (("full", "--light-only" not in sys.argv), ("light", "--full-only" not in sys.argv)) if on]
    _orig = dict(summary=summary, at_risk=at_risk, addr_cmp=addr_cmp, bank_cmp=bank_cmp, is_sheet=is_sheet,
                 unknown=unknown, live=live)
    for _mode in _modes:
        _light = _mode == "light"
        summary, at_risk, addr_cmp, bank_cmp, is_sheet, unknown, live = (_orig[k] for k in (
            "summary", "at_risk", "addr_cmp", "bank_cmp", "is_sheet", "unknown", "live"))
        if _light:
            PROG.note("LIGHT workbook: issues only")
            _act = lambda d: d[d["Employment status (H1P)"].isin(["Active", ""])] if len(d) else d
            at_risk = at_risk[at_risk["Cause"].astype(str).str[0] != "0"] if len(at_risk) else at_risk
            if len(addr_cmp):
                addr_cmp = _act(addr_cmp)
                addr_cmp = addr_cmp[(addr_cmp["Address subtype"] == "1") & (addr_cmp["Result"] != "Different: Region")]
            if len(bank_cmp):
                bank_cmp = _act(bank_cmp)
                bank_cmp = bank_cmp[bank_cmp["Subtype"] == BANK_SUBTY]
            is_sheet = is_sheet.iloc[0:0]
            summary = pd.concat([summary, pd.DataFrame([
                ("LIGHT VERSION", "Issues only. Full data: the workbook without '_LIGHT' in its name."),
                ("   left out", "leavers in 'At risk' (cause 0); 'Active in scope' (all active employees – the missing "
                               "ones are on 'Missing Vendors Detail'); region-only address differences (counted above); "
                               "address subtypes other than 1, bank subtypes other than " + BANK_SUBTY + ", non-active "
                               "employees in the H1P vs E1P sheets; IS PERNRs, 'Not live or not in table', "
                               "'Liveness (as read)'"),
            ], columns=["Item", "Value"])], ignore_index=True)
        out = folder / f"Vendor_Liveness_Check_{TODAY:%Y%m%d}_v28{'_LIGHT' if _light else ''}.xlsx"
        with pd.ExcelWriter(out, engine="openpyxl") as xw:
            write_df(xw, summary, "Summary")
            PROG.note("sheet 'Summary': %s rows" % format(len(summary), ","))
            from openpyxl.styles import Alignment as _Al
            _ws = xw.sheets["Summary"]
            _ws.column_dimensions["A"].width, _ws.column_dimensions["B"].width = 60, 25
            _ws.column_dimensions["C"].width = 100
            # v28: population used for the numbers, and the filters that could be used
            _r = add_block(_ws, 5, 1, ["Step", "Population used for these numbers", "Rule (extract / field)",
                                       "Employees left", "Removed at this step"],
                           [(a, b, c, d, e) for a, b, c, d, e in POP_STEPS])
            add_block(_ws, 5, _r, ["Possible population filter", "In this run", "Note"],
                      [(a, b, c) for a, b, c in POP_OPTIONS],
                      intro=("Which filters are applied?", "Every filter that has been discussed for this population, "
                                                           "and whether this run applies it. Change the constants at the "
                                                           "top of the script (EXCLUDE_PERSG, EXCLUDE_KOKRS, KNOWN_PERSG) "
                                                           "to change them."))
            for _c, _w in (("E", 8), ("F", 55), ("G", 60), ("H", 16), ("I", 18)):
                _ws.column_dimensions[_c].width = _w
                LEGEND_COLS.setdefault("Summary", {})[ord(_c) - 64] = _w
            for _row in _ws.iter_rows(min_row=2, min_col=3, max_col=3):
                for _c in _row:
                    _c.alignment = _Al(wrap_text=True, vertical="top")
            write_df(xw, at_risk, "At risk")
            PROG.note("sheet 'At risk': %s rows" % format(len(at_risk), ","))
            nxt = add_legend(xw.sheets["At risk"], len(at_risk.columns) + 2, [
                ("What this sheet shows", "Employees in a live ITT company code who have NO usable employee vendor in the "
                                          "company code where ITT would post. If ITT sends an expense for them it fails "
                                          "with 'Vendor … is not defined in company code …'. One row per employee."),
                ("PERNR", "Personnel number (H1P)"),
                ("Company code", "Company code the vendor is needed in: IT0017 company code if maintained and different, "
                                 "otherwise IT0001"),
                ("CoCd source", "IT0001 or IT0017 – where 'Company code' came from"),
                ("H1P PA0001 CoCd", "Company code in H1P PA0001 today"),
                ("E1P PA0001 vs H1P", "Same / DIFFERENT: E1P has X / NOT in E1P – does E1P's HR copy match H1P?"),
                ("Country", "Country of the company code (from ZHUM_LIVENESS)"),
                ("GIN (PA0709)", "Global ID of the person"),
                ("Other PERNRs of same GIN (CoCd)", "The person's other PERNRs and their company codes"),
                ("Employment status (PA0000)", "Status today in H1P (Active, Leaver …)"),
                ("Liveness rule matched", "Which ZHUM_LIVENESS rule made the employee in scope"),
                ("Employee vendor(s) found", "Vendors with this PERNR in E1P LFB1, any company code"),
                ("Vendor exists in company codes", "Company codes those vendors exist in"),
                ("Permanent address (PA0006 sub 1)", "Yes / NO / Yes, but city empty – valid today; 'Future dated to "
                                                     "dd.mm.yyyy' = a record exists but starts later"),
                ("E1P PA0000 vs H1P", "Does E1P's employment status match H1P?"),
                ("Bank details (PA0009 sub 2)", "Yes / NO – valid today; RPRAPA00 requires subtype 2. 'Future dated to "
                                                "dd.mm.yyyy' = the record starts later, so the vendor job will pick the "
                                                "employee up from that date"),
                ("Finding", "Readable description combining all checks"),
                ("Cause", "ONE main cause per employee – the first check (in the order below) that explains the gap"),
            ], steps=[
                ("ZHUM_LIVENESS", "Read the rules; 'Live ITT' ticked = in scope."),
                ("H1P PA0001 / PA0017", "Took each employee's record valid today → company code (IT0017 overrides if "
                                        "maintained) and org fields; applied the liveness rule. Kept only 'Yes'."),
                ("E1P LFB1", "Looked for a vendor with LFB1-PERNR = PERNR in that company code. Kept the employee if "
                             "there is none, or if it is blocked / marked for deletion."),
                ("H1P PA0000, PA0709", "Added employment status, GIN and the person's other PERNRs."),
                ("E1P PA0001, PA0000", "Compared E1P's HR copy with H1P (company code, status)."),
                ("E1P PA0006, PA0009, T001, RPRAPA00 variants",
                 "Checked address, bank details, whether the company code exists in E1P and whether a CREATE variant "
                 "covers it."),
                ("Cause", "Assigned the first matching cause from the list below."),
            ])
            add_block(xw.sheets["At risk"], len(at_risk.columns) + 2, nxt, ["Cause (checked in this order)", "Meaning"], [
                ("0", "Leaver / not active in H1P – probably no action"),
                ("1", "Vendor exists but is blocked or marked for deletion"),
                ("1a", "Company code does not exist in E1P (T001)"),
                ("1b", "Company code is in no RPRAPA00 CREATE variant – vendors are never created"),
                ("2", "Employee not in E1P's HR copy (IDoc/ALE)"),
                ("3a / 3b", "E1P has another company code – vendor exists there (3a) / not there either (3b). Either "
                            "the company code is mapped to a different value on the way to E1P (e.g. placeholder NONL), "
                            "or E1P's copy still has the old company code because the HRMD_A IDoc failed or has not "
                            "arrived yet (check WE02/BD87)"),
                ("4", "E1P employment status differs – usually the ALE update (HRMD_A IDoc) has not been applied yet, "
                      "or failed (status 51/52 in WE02)"),
                ("5", "Company code has no employee vendors at all (setup / scope)"),
                ("6", "No permanent address IT0006 subtype 1 – RPRAPA00 skips the employee"),
                ("6b", "No bank details IT0009 subtype 2 – RPRAPA00 skips the employee"),
                ("6c", "Bank details and/or address exist but are future dated – no action needed, the vendor should be "
                       "created by the first vendor run on or after that date"),
                ("7", "City missing in the address – the XK01 (create vendor) transaction rejects it"),
                ("7b", "The data will fail the vendor create (XK01) – see column 'Pre-create risks' and sheet "
                       "'Pre-create risks' (postal code, region, bank key / account, payment method, template vendor, "
                       "vendor number already taken)"),
                ("8", "HR data looks fine – the cause isn't visible in the extracts; investigate the vendor job for "
                      "this employee (S01 spool, S02 job log, SM35 session). Known job-side cause: S01 and S02 of a chain "
                      "run on different servers, so S02 processes an older work file and this employee's create is "
                      "delayed (see the US07 incident write-up)"),
            ])
            # v22: one row per employee + failed check
            _pr = pre_risks.copy()
            if len(_pr):
                _pr.insert(1, "GIN (PA0709)", _pr["PERNR"].map(gin_of).fillna(""))
                _pr["Team: vendor creation status"] = [team_of.get((p, c), ("", ""))[0] for p, c in zip(_pr["PERNR"], _pr["CoCd"])]
                _pr["Team: reason for failure"] = [team_of.get((p, c), ("", ""))[1] for p, c in zip(_pr["PERNR"], _pr["CoCd"])]
                _pr = _pr.sort_values(["Check", "CoCd", "PERNR"])
            else:
                _pr = pd.DataFrame(columns=["PERNR", "GIN (PA0709)", "CoCd", "Check", "Detail", "Basis"])
            write_df(xw, _pr, "Pre-create risks")
            PROG.note("sheet 'Pre-create risks': %s rows" % format(len(_pr), ","))
            add_legend(xw.sheets["Pre-create risks"], len(_pr.columns) + 2, [
                ("What this sheet shows", "Employees still WITHOUT a vendor whose HR data the vendor create (XK01) "
                                          "would reject – found before the job tries. One row per failed check."),
                ("Basis: E1P config (…)", "Value checked against the E1P table named (T005, T005S, BNKA, T042Z, T012, "
                                          "template vendors in LFB1)."),
                ("Basis: LFB1/LFA1", "Vendor number EV<PERNR> already exists but is not linked to this PERNR in this "
                                     "company code: RPRAPA00 can't find it, so it tries to create it again and fails."),
                ("Basis: Seen in SM35", "The same value (region, payment method, bank key, length rule) or the same "
                                        "company code already failed in the team's findings. Fix once, fixes all."),
                ("Basis: HR data pattern", "Placeholder or empty value (postal code 1111…, bank key empty)."),
                ("Masking", "No account numbers, names or postal codes – only lengths and patterns."),
                *[(k, str(v)) for k, v in pre_info],
            ])
            if len(active_scope) and not _light:
                write_df(xw, full_scope, "Active in scope")
                PROG.note("sheet 'Active in scope': %s rows" % format(len(full_scope), ","))
                add_legend(xw.sheets["Active in scope"], len(full_scope.columns) + 2, [
                    ("What this sheet shows", "Every ACTIVE employee in a live ITT company code – whether their vendor is "
                                              "OK or not – including IS PERNRs and excluded employees (v27), each marked "
                                              "in 'Requirement group'. Use the filters below for each question."),
                    ("HOW TO FILTER", "Filter the column headers (Data → Filter is already on):"),
                    ("  Missing vendors – the main ask", f"Requirement group = '{REQ_MAIN}' AND Vendor status ≠ 'OK'"),
                    ("  …by EE group", "then filter / sort 'EE group'"),
                    ("  …why", "then read 'Cause (if not OK)' (and 'Team: reason for failure' if the team tried)"),
                    ("  Known groups 1 / 2", f"Requirement group = '{REQ_KNOWN}'"),
                    ("  Excluded / IS", f"Requirement group = '{REQ_EXCL}' or '{REQ_IS}' – vendor status shown, "
                                        "cause not analysed"),
                    ("  Address never reached E1P", "Address H1P vs E1P (sub 1) = 'Missing in E1P'"),
                    ("  Bank never reached E1P", f"Bank H1P vs E1P (sub {BANK_SUBTY}) = 'Missing in E1P' or 'Different…'"),
                    ("Requirement group", f"Main = all EE groups except {', '.join(sorted(KNOWN_PERSG))} (known, handled "
                                          "separately – People Connect rule M0240) and the excluded / IS employees. EE group "
                                          "codes are People Connect's – confirm in H1P T501T."),
                    ("PERNR", "Personnel number (H1P)"),
                    ("GIN (PA0709)", "Global ID of the person"),
                    ("Company code", "Company code the vendor is needed in (IT0017 if maintained and different, else IT0001)"),
                    ("Country", "Country of the company code (ZHUM_LIVENESS)"),
                    ("Vendor(s) in company code", "Vendors in E1P LFB1 with this PERNR in this company code"),
                    ("Vendor status", "OK / Missing – no employee vendor at all / Vendor only in other company code(s) / "
                                      "Multiple vendors in company code / Vendor exists but blocked or flagged for deletion"),
                    ("All employee vendors", "All vendors with this PERNR in E1P LFB1, any company code"),
                    ("Vendor exists in company codes", "Company codes of those vendors"),
                    ("E1P PA0001 vs H1P", "Same / DIFFERENT: E1P has X / NOT in E1P"),
                    ("Cause (if not OK)", "Main cause from the 'At risk' sheet"),
                    ("EE group / EE subgroup", "PERSG / PERSK from H1P PA0001 (v24)"),
                    ("Permanent address (PA0006 sub 1)", "Yes / NO / Future dated to … / Yes, but city empty (v24)"),
                    (f"Bank H1P vs E1P (sub {BANK_SUBTY})", "Same / Different: fields / Missing in E1P – see sheet 'Bank H1P vs E1P' (v24)"),
                ], steps=[
                    ("ZHUM_LIVENESS", "Company codes / rules with 'Live ITT' ticked."),
                    ("H1P PA0001 / PA0000", "Employees with a record valid today in those company codes and employment "
                                            "status 3 (active). BMHR/BM51 removed."),
                    ("H1P PA0709", "GIN of each employee."),
                    ("E1P LFB1", "Vendors per PERNR + company code; vendor status assigned as above."),
                    ("At risk", "Cause added for employees without a usable vendor."),
                ])
            if len(addr_grp):                                                                     # v24
                write_df(xw, addr_grp, "Missing address by EE group")
                xw.sheets["Missing address by EE group"].column_dimensions["G"].number_format = "0.0%"
                for _c in xw.sheets["Missing address by EE group"]["G"][1:]:
                    _c.number_format = "0.0%"
                add_legend(xw.sheets["Missing address by EE group"], len(addr_grp.columns) + 2, [
                    ("What this sheet shows", "Active employees in scope (same population as 'Active in scope') grouped by "
                                              "employee group and subgroup, with how many have no usable permanent / "
                                              "mailing address (IT0006 subtype 1, the address RPRAPA00 uses for the vendor)."),
                    ("EE group / EE subgroup", "PERSG / PERSK from the H1P PA0001 record valid today. Meaning: SE16 T501T / T503T"),
                    ("No address", "No IT0006 subtype 1 record valid today"),
                    ("Future-dated only", "A record exists but starts after today"),
                    ("City empty", "Record valid today but the city is blank"),
                    ("Missing (any)", "Sum of the three"),
                    ("% missing", "Missing (any) / active employees in scope in that group"),
                    ("Company codes with most missing", "Where the missing ones sit (company code (count))"),
                ], steps=[
                    ("Active in scope", "Took every active, live, non-IS, non-excluded employee."),
                    ("PA0006", "Checked the address valid today (E1P copy preferred, as RPRAPA00 reads E1P)."),
                    ("PA0001", "Grouped by employee group and subgroup."),
                ])
            if len(addr_cmp):                                                                     # v26
                write_df(xw, addr_cmp, "Address H1P vs E1P")
                PROG.note("sheet 'Address H1P vs E1P': %s rows" % format(len(addr_cmp), ","))
                add_legend(xw.sheets["Address H1P vs E1P"], len(addr_cmp.columns) + 2, [
                    ("What this sheet shows", "Employees whose IT0006 address valid today differs between H1P and E1P, or "
                                              "exists in only one system, per address subtype. Only differences are listed. "
                                              "Vendor creation (RPRAPA00) uses subtype 1 from E1P."),
                    ("Result", "Missing in E1P (in H1P, not in E1P: replication) / Different: <fields> / Only in E1P"),
                    ("Address subtype", "IT0006 subtype. Only subtypes that exist in the E1P file are compared; the "
                                        "others are listed on the Summary."),
                    ("EE group", "PERSG from H1P PA0001. People Connect lets groups 1, 2 and 9 save without a "
                                 "Current Mailing / Business address (rule M0240) – check codes in T501T."),
                    ("Country / Region", "Shown in full (not personal)"),
                    ("City / postal code / street differ", "Which of these differ – values not shown"),
                    ("Next step", "Missing / different in E1P: check SM58 in H1P (destination E1PCLNT110) and WE02 in E1P "
                                  "for the PERNR, then resend after checking with the team."),
                ], steps=[
                    ("H1P PA0006 / E1P PA0006", "Record valid today per PERNR + subtype in each system."),
                    ("Exclusions", "Controlling area SLB8 / employee group 9 removed (as everywhere)."),
                    ("Compare", "Country, region, postal code, city, street – whichever columns are in both files."),
                ])
            if len(bank_cmp):                                                                     # v24
                write_df(xw, bank_cmp, "Bank H1P vs E1P")
                PROG.note("sheet 'Bank H1P vs E1P': %s rows" % format(len(bank_cmp), ","))
                add_legend(xw.sheets["Bank H1P vs E1P"], len(bank_cmp.columns) + 2, [
                    ("What this sheet shows", "Employees whose IT0009 bank details valid today differ between H1P and E1P, "
                                              "or exist in only one system – e.g. a change that never reached E1P because the "
                                              "ALE transfer got stuck (GIN 02199594). Only differences are listed."),
                    ("Result", "Missing in E1P / Different: <fields> / Only in E1P"),
                    ("Subtype", "IT0009 subtype. Only subtypes that exist in the E1P file are compared; subtypes E1P never "
                                "receives are listed on the Summary instead."),
                    ("Start dates differ", "Yes = the records valid today start on different dates (newer record in one system)"),
                    ("Account (last 4)", "Masked – last 4 characters only. Leading zeros ignored in the comparison"),
                    ("Payee differs", "Payee name (EMFTX) differs – value not shown"),
                    ("Next step", "Missing / different in E1P: check SM58 in H1P and WE02 in E1P, then resend (PFAL) after "
                                  "checking with the team. Different vendor bank data follows after the next RPRAPA00 run."),
                ], steps=[
                    ("H1P PA0009 / E1P PA0009", "Record valid today per PERNR + subtype in each system."),
                    ("Exclusions", "Controlling area SLB8 / employee group 9 removed (as everywhere)."),
                    ("Compare", "Bank country, bank key, account number, payment method, payee and reference – whichever "
                                "columns are in both files."),
                ])
            if len(old_cocd):
                write_df(xw, old_cocd, "Vendor in other CoCd")
                PROG.note("sheet 'Vendor in other CoCd': %s rows" % format(len(old_cocd), ","))
                add_legend(xw.sheets["Vendor in other CoCd"], len(old_cocd.columns) + 2, [
                    ("What this sheet shows", "Active employees with NO vendor in their current company code, but a vendor "
                                              "with their PERNR in another company code – typically an old company code "
                                              "after a transfer. ITT posts to the current company code, and an FI posting needs the vendor in that company "
                                              "code (LFB1), so the expense fails with 'Vendor EV… is not defined in company "
                                              "code …' (F5 104) until the vendor is extended to it."),
                    ("Company code", "Current company code (where the vendor is needed)"),
                    ("All employee vendors / Vendor exists in company codes", "Where the existing vendor(s) are"),
                    ("Other PERNRs of same GIN (CoCd)", "The person's other PERNRs – shows earlier assignments"),
                    ("E1P PA0001 vs H1P", "Whether E1P already knows the new company code"),
                    ("CREA_CC would extend it?", "Whether an RPRAPA00 CREATE variant covers the current company code – if "
                                                 "yes, the job should extend the existing vendor to it"),
                    ("Cause (if not OK)", "Main cause from the 'At risk' sheet"),
                ], steps=[
                    ("Active in scope", "Took the rows with vendor status 'Vendor only in other company code(s)'."),
                    ("H1P PA0709", "Added the person's other PERNRs and their company codes."),
                    ("RPRAPA00 variants", "Checked whether the current company code is in a CREATE variant."),
                ])
            if len(disc):
                write_df(xw, disc, "H1P vs E1P discrepancies")
                PROG.note("sheet 'H1P vs E1P discrepancies': %s rows" % format(len(disc), ","))
                add_legend(xw.sheets["H1P vs E1P discrepancies"], len(disc.columns) + 2, [
                    ("What this sheet shows", "Active employees whose E1P company code differs from H1P, or who are missing "
                                              "from E1P: likely replication problems (e.g. the cross-country transfers "
                                              "Punmesh described). Expected differences are excluded: placeholder company "
                                              "code NONL in E1P, and H1P company codes that don't exist in E1P (T001). "
                                              "IS PERNRs skipped."),
                    ("H1P CoCd / E1P CoCd", "Company code valid today in H1P PA0001 / in E1P's copy of PA0001"),
                    ("Type", "Different company code / Not in E1P at all"),
                    ("Cross-country?", "Yes = the two company codes are in different countries"),
                    ("Live ITT (H1P CoCd)", "Liveness result for the H1P company code"),
                    ("E1P PA0000 vs H1P", "Whether E1P's employment status matches"),
                    ("Vendor in H1P CoCd / E1P CoCd", "Vendor in E1P LFB1 for PERNR + that company code"),
                    ("Other PERNRs of same GIN (CoCd)", "The person's other PERNRs"),
                ], steps=[
                    ("H1P PA0001 / PA0000", "Active employees with a record valid today (BMHR/BM51 removed)."),
                    ("E1P PA0001", "Same PERNR in E1P: kept if missing or different company code."),
                    ("E1P T001", "Removed H1P company codes that do not exist in E1P and E1P company code NONL."),
                    ("E1P PA0000, LFB1", "Added E1P status and vendor checks for both company codes."),
                    ("Next step", "Check these PERNRs in WE02/BD87 (HRMD_A) and SM37 (RBDMIDOC / PFAL) in H1P."),
                ])
            if len(is_sheet):
                write_df(xw, is_sheet, "IS PERNRs (skipped)")
                PROG.note("sheet 'IS PERNRs (skipped)': %s rows" % format(len(is_sheet), ","))
                add_legend(xw.sheets["IS PERNRs (skipped)"], len(is_sheet.columns) + 2, [
                    ("What this sheet shows", "International-assignment PERNRs (company codes BMHR / BM51) in a live rule. "
                                              "They are skipped in all checks as agreed with the team – the person's local "
                                              "PERNR carries the vendor. Listed only for reference."),
                    ("Other PERNRs of same GIN (CoCd)", "The person's local PERNR(s) – those are checked instead"),
                    ("Employee vendor(s) found", "Vendors with the IS PERNR in E1P LFB1 (normally none)"),
                ], steps=[
                    ("H1P PA0001", "Employees whose company code valid today is BMHR or BM51 and whose liveness is Yes."),
                    ("H1P PA0000, PA0709, E1P LFB1", "Added status, GIN, other PERNRs and vendors."),
                ])
            if have_ven:
                write_df(xw, cov, "Coverage by CoCd")
                PROG.note("sheet 'Coverage by CoCd': %s rows" % format(len(cov), ","))
            if len(pairs):
                write_df(xw, pairs, "CoCd H1P vs E1P")
                PROG.note("sheet 'CoCd H1P vs E1P': %s rows" % format(len(pairs), ","))
                add_legend(xw.sheets["CoCd H1P vs E1P"], len(pairs.columns) + 2, [
                    ("What this sheet shows", "Only employees whose company code in E1P's copy of PA0001 differs from H1P, "
                                              "grouped by company-code pair. Employees with the same company code in both "
                                              "systems are not listed."),
                    ("H1P CoCd", "Company code in H1P (PA0001, current record)"),
                    ("E1P CoCd", "Company code the same PERNR has in E1P's copy of PA0001"),
                    ("Type", "Placeholder NONL (expected) / H1P company code not in E1P (T001) / Real "
                             "discrepancy – check IDoc/ALE. Only the last type is a transfer problem."),
                    ("Employees", "Number of employees with this pair, any employment status"),
                    ("Active", "Of those, how many are active (employment status 3)"),
                    ("Vendor in E1P CoCd", "A count, not true/false: how many of these employees have an employee "
                                           "vendor (E1P LFB1-PERNR) in the E1P company code"),
                    ("Vendor in H1P CoCd", "A count: how many have an employee vendor in E1P LFB1 for the H1P company code"),
                    ("How to read it", "Many employees in one pair = systematic mapping (e.g. company codes not set up in "
                                       "E1P parked under a placeholder such as NONL). A few employees spread over many "
                                       "pairs = stale or failed IDoc updates."),
                ], steps=[
                    ("H1P PA0001", "Took each employee's record valid today and read the company code (BUKRS) → 'H1P CoCd'. "
                                   "PERNRs are compared without leading zeros."),
                    ("H1P PA0000", "Read the employment status valid today; status 3 = active → 'Active'."),
                    ("E1P PA0001", "Looked up the same PERNR in E1P's copy of PA0001 (record valid today) → 'E1P CoCd'. "
                                   "Kept only employees where the E1P company code differs from H1P."),
                    ("E1P LFB1", "Read all employee vendors (vendor, company code, LFB1-PERNR). For each employee checked "
                                 "whether a vendor exists for PERNR + E1P CoCd and for PERNR + H1P CoCd, then counted them."),
                    ("Result", "Grouped the employees by the pair H1P CoCd → E1P CoCd and counted employees, active "
                               "employees and vendors per pair; sorted by number of employees."),
                ])
            if have_ven and (dup > 1).any():
                dd = link[link.set_index(["PERNR", "CoCd"]).index.isin(dup[dup > 1].index)]
                (dd.groupby(["PERNR", "CoCd"])
                   .agg(Vendors=("Vendor", lambda x: ", ".join(sorted(set(x)))),
                        Blocked=("Blocked", "sum"), Deleted=("Deleted", "sum"))
                   .reset_index().assign(**{"H1P status": lambda t: t["PERNR"].map(status_flag)})
                   .to_excel(xw, sheet_name="Duplicate vendors", index=False))
                nxt = add_legend(xw.sheets["Duplicate vendors"], 8, [
                    ("What this sheet shows", "Every PERNR + company code combination where E1P LFB1 has more than one "
                                              "employee vendor. There should be exactly one: RPRAPA00 looks up the vendor "
                                              "by LFB1-PERNR + company code and fails with 'Multiple vendor IDs exist' "
                                              "when it finds more than one."),
                    ("PERNR", "Personnel number, taken from LFB1-PERNR on the vendors"),
                    ("CoCd", "Company code of the vendor (LFB1-BUKRS)"),
                    ("Vendors", "All vendor numbers carrying this PERNR in this company code"),
                    ("Blocked", "How many of them have a posting block (LFB1-SPERR)"),
                    ("Deleted", "How many are marked for deletion (LFB1-LOEVM)"),
                    ("H1P status", "The employee's current status in H1P (active, leaver…)"),
                    ("How to read it", "2–3 vendors = real duplicate (e.g. old E + GIN vendor + new EV+PERNR vendor, "
                                       "or an EV vendor of an earlier PERNR): keep one, block / mark the others for "
                                       "deletion. Dozens of vendors on one PERNR (e.g. 18234) = PERNR field filled "
                                       "wrongly on unrelated vendors, not one person."),
                ], steps=[
                    ("E1P LFB1", "Read all employee vendors: vendor (LIFNR), company code (BUKRS), PERNR, posting block "
                                 "(SPERR) and deletion flag (LOEVM). PERNRs are compared without leading zeros. If LFB1-PERNR "
                                 "is empty, the PERNR is taken from an EV + PERNR vendor number instead (not from old E vendors: their digits are the GIN, not a PERNR)."),
                    ("Count", "Counted the distinct vendors per PERNR + company code and kept only combinations with "
                              "more than one vendor."),
                    ("Flags", "Counted how many of those vendors are blocked or marked for deletion."),
                    ("H1P PA0000", "Added the employee's employment status valid today in H1P → 'H1P status'."),
                ])
                add_block(xw.sheets["Duplicate vendors"], 8, nxt,
                          ["Vendors found", "Create run (XK01)", "Change run (XK02)"], [
                    ("0", "Write a create record. In this setup the new vendor number is EV + PERNR (e.g. EV80202040). "
                          "If 'extend company codes' (CREA_CC) is on and the PERNR has a vendor in another company code, "
                          "it writes an extend record for that existing vendor instead.", "Nothing to change"),
                    ("1", "Skip: the vendor already exists", "Write a change record for that vendor"),
                    ("2+", "Error 'Multiple vendor IDs exist'", "Same error"),
                    ("Then", "RFBIKR00 reads the file and checks each record against the database before building the "
                             "batch input session. A create record for a vendor number that already exists (FB104/FB125) "
                             "cancels the whole job, e.g. US07 on 25 Nov 2026 (EV80202040 in US01).", ""),
                ], intro=("How RPRAPA00 finds the vendor",
                          "The lookup is on the PERNR, not the vendor number: for each selected employee RPRAPA00 searches "
                          "E1P LFB1 for PERNR = <employee> AND company code = <company code>. What it does next depends "
                          "on how many vendors that search returns (table below). This is why this sheet matters: two or "
                          "more vendors with the same PERNR in one company code block the employee's vendor updates, and "
                          "a vendor without the right PERNR is not found, so RPRAPA00 tries to create it again."))
            if len(var):
                var[["Variant", "Mode", "Company codes", "CREA_CC", "Bank subtype", "Address subtype", "NO_9_OK",
                     "Test run", "Session", "File name", "Create work file only", "Used by a job (TBTCP)",
                     "Variants with the same file name (as printed)",
                     "Company codes also in another CREATE variant"]].to_excel(xw, sheet_name="RPRAPA00 variants", index=False)
                add_legend(xw.sheets["RPRAPA00 variants"], 16, [
                    ("What this sheet shows", "Every RPRAPA00 variant from the SE38 variant print: what it does and which "
                                              "company codes, work file and batch input session it uses."),
                    ("Mode", "CREATE (Initial setup) / CHANGE / REFRESH / DAILY / LOCK"),
                    ("File name", "Work file RPRAPA00 writes and RFBIKR00 reads. The variant PRINT cuts long names at about "
                                  "45 characters (e.g. 'InitialLoad_US…'): check the full name in SE38 before concluding "
                                  "that two variants share a file."),
                    ("Create work file only", "X = RPRAPA00 only writes the file; a separate job (Redwood S02) must start "
                                              "RFBIKR00. Without X, RPRAPA00 starts RFBIKR00 itself on the same server."),
                    ("Variants with the same file name (as printed)", "Other variants that write a file with the same "
                                                                      "(printed) name – a later run overwrites the earlier one."),
                    ("Used by a job (TBTCP)", "Yes = a scheduled job step runs RPRAPA00 with this variant (from the TBTCP "
                                              "extract in the folder). Unused variants are ignored in the duplicate check."),
                    ("Company codes also in another CREATE variant", "Company codes that two create variants cover – two "
                                                                     "chains can create a vendor for the same employee "
                                                                     "(duplicate vendors / FB104 aborts)."),
                ])
            if len(err_sum):
                write_df(xw, err_sum, "Error summary")
                PROG.note("sheet 'Error summary': %s rows" % format(len(err_sum), ","))
            (err_out if len(err_out) else pd.DataFrame({"Info": ["No errors file found (name must contain 'error')"]})
             ).to_excel(xw, sheet_name="Error check", index=False)
            if len(extracts):
                write_df(xw, extracts, "Extracts used")
                PROG.note("sheet 'Extracts used': %s rows" % format(len(extracts), ","))
                add_legend(xw.sheets["Extracts used"], len(extracts.columns) + 2, [
                    ("What this sheet shows", "Every extract the script read, and when it was pulled. All results are "
                                              "only as current as the oldest extract they use."),
                    ("Pulled", "Date in the file name if it has one (e.g. _20261126), otherwise the file's last-modified "
                               "date on this computer – usually the day it was exported. Name new extracts with the date "
                               "to make this exact."),
                    ("Age (days)", "Days between the extract date and the run date. 'Valid today' checks use the run date, "
                                   "so an old extract can miss hires, transfers or vendors created since."),
                    ("How to read it", "Extracts pulled on different days can disagree, e.g. a vendor created after the "
                                       "LFB1 extract shows as missing. Re-pull the oldest ones before sending results."),
                ])
            if not _light:                                           # v28f: reference sheets – full only
                write_df(xw, unknown, "Not live or not in table")
                PROG.note("sheet 'Not live or not in table': %s rows" % format(len(unknown), ","))
                add_legend(xw.sheets["Not live or not in table"], 6, [
                    ("What this sheet shows", "Employees whose company code is NOT in scope for ITT, grouped by company code. "
                                              "In-scope employees (liveness result Yes) are deliberately left out – they are "
                                              "analysed on 'Coverage by CoCd' and 'At risk'. This sheet shows what was excluded "
                                              "and how many active people that affects."),
                    ("Company code", "Employee's company code in H1P (PA0001 record valid today)"),
                    ("Liveness result", "NO = the company code is in ZHUM_LIVENESS but 'Live ITT' is not ticked. "
                                        "Not in table = the company code does not appear in ZHUM_LIVENESS at all. "
                                        "No matching rule = the company code is in the table, but only with rules for other "
                                        "org values (personnel area / subarea …) than the employee's."),
                    ("Employees (all statuses)", "Number of employees in this company code, including leavers"),
                    ("of which active", "Of those, how many have employment status 3 (active) today in H1P PA0000"),
                    ("How to read it", "Active employees in a NO / Not in table company code get no ITT vendor by design. "
                                       "Check the top rows with the business: if they should be live, ZHUM_LIVENESS needs "
                                       "updating."),
                ], steps=[
                    ("ZHUM_LIVENESS", "Read the liveness rules per company code (with optional personnel area / subarea "
                                      "etc.); 'Live ITT' ticked = in scope."),
                    ("H1P PA0001", "Took each employee's record valid today: company code and org fields."),
                    ("Match", "Applied the most specific matching liveness rule to each employee → Yes / NO / No matching "
                              "rule; company code not in the table → Not in table."),
                    ("H1P PA0000", "Read the employment status valid today; status 3 = active."),
                    ("Result", "Kept only employees whose result is not Yes, then counted employees and active employees "
                               "per company code and result; sorted by active employees."),
                ])
                lv = live.copy()
                for dc in ("Start", "End"):
                    if dc in lv.columns:   # show SAP's open end date as 9999-12-31 instead of the technical 2262-04-11
                        lv[dc] = lv[dc].map(lambda d: "" if pd.isna(d) else
                                            ("9999-12-31" if d >= pd.Timestamp("2262-01-01") else d.strftime("%Y-%m-%d")))
                write_df(xw, lv, "Liveness (as read)")
                PROG.note("sheet 'Liveness (as read)': %s rows" % format(len(lv), ","))
                add_legend(xw.sheets["Liveness (as read)"], len(lv.columns) + 2, [
                    ("What this sheet shows", "The ZHUM_LIVENESS table exactly as the script understood it – one row per "
                                              "liveness rule. Use it to check that the extract was read correctly."),
                    ("CoCd / Country", "Company code and country of the rule"),
                    ("WERKS … GSBER", "Optional org fields (personnel area, subarea, employee group / subgroup, payroll "
                                      "area, business area). Blank = the rule applies to every value."),
                    ("Start / End", "Validity of the rule; 9999-12-31 = open-ended"),
                    ("Live ITT / Live on EC / Live on PY", "The liveness flags. The script uses 'Live ITT' to decide whether "
                                                           "an employee is in scope."),
                    ("Specificity", "How many org fields the rule fills in (0 = whole company code). When several rules fit an "
                                    "employee, the one with the highest specificity wins – e.g. a rule for one personnel area "
                                    "overrides the company-code-level rule."),
                ], steps=[
                    ("ZHUM_LIVENESS", "Read the extract; kept only rules valid today."),
                    ("Specificity", "Counted the filled org fields per rule and sorted each company code's rules from most to "
                                    "least specific."),
                    ("Used by", "Every employee is matched against these rules (see 'Not live or not in table' for the "
                                "employees whose result is not Yes)."),
                ])
            if len(active_scope):                                     # v24
                write_dashboard(xw, full_scope)
            write_categories(xw)                                      # v28
            _wb = xw.book                                             # v28: right after the Dashboard / detail
            _wb.move_sheet("Categories explained",
                           offset=min(2, len(_wb.sheetnames) - 1) - _wb.sheetnames.index("Categories explained"))
            PROG.note("formatting sheets (freeze header, filters, column widths)")
            from openpyxl.styles import Alignment as _A, Font as _F
            for ws in xw.book.worksheets:
                if ws.title in DASH_SHEETS:                               # v24: Dashboard keeps its own layout
                    continue
                ws.freeze_panes = "A2"
                keep = LEGEND_COLS.get(ws.title, {})
                # v21 layout: bold, wrapped header row; data columns sized to their values (header wraps instead of
                # making the column wide); explanation tables keep their fixed widths and wrapped text
                for col in ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)):
                    idx = col[0].column
                    letter = col[0].column_letter
                    hdr = col[0]
                    if hdr.value is not None:
                        hdr.font = _F(name="Calibri", size=11, bold=True)
                        hdr.alignment = _A(wrap_text=True, vertical="center",
                                           horizontal="left" if idx in keep else "center")
                    if idx in keep:
                        ws.column_dimensions[letter].width = keep[idx]
                        continue
                    data_w = max((len(str(c.value)) for c in col[1:] if c.value is not None), default=0)
                    head_w = min(len(str(hdr.value or "")), 28)
                    ws.column_dimensions[letter].width = min(max(10, data_w + 2, head_w + 4), 60)
                ws.row_dimensions[1].height = 45
                if ws.max_row > 1:
                    ws.auto_filter.ref = ws.dimensions
        PROG.note("workbook saved")
        print(f"\nDone: {out}")
    summary = _orig["summary"]
    for _it, _v in zip(summary["Item"], summary["Value"]):
        print(f"{str(_it):<85} {_v}")
    PROG.done()


if __name__ == "__main__":
    _args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if len(_args) != 1:
        sys.exit(__doc__)
    run(Path(_args[0]).expanduser())