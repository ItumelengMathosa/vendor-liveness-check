#!/usr/bin/env python3
"""
case_lookup.py – look up one incident's IDs in every extract in the VendorData folder.

Give it any mix of PERNRs, vendor numbers (EV80202040 / E02276327) or GINs. It searches every
extract (H1P_*, E1P_*, zhum_liveness, error list, the latest Vendor_Liveness_Check workbook …)
and prints every row that mentions one of them, so you see the whole picture for one case in
one place. Nothing is changed in any file.

Run:
    python3 case_lookup.py ~/Documents/VendorData 80202040 EV80202040

Matching:
    * leading zeros and the EV / E prefix are ignored: 80202040 also finds 00080202040,
      EV80202040 and E80202040 (and the other way round)
    * date / time columns are skipped so a PERNR is not matched against a date
    * if PA0709 links a PERNR to a GIN, the person's other PERNRs are searched too (marked
      'related')
Output: printed, and also saved as case_<first id>_<date>.txt in the same folder.

Incident-specific checks live in incident_checks.py (same folder as this script): every
function there whose name starts with 'check_' runs after the lookup. New incident = add a
function there; this file stays unchanged.
"""
import importlib.util
import re
import sys
import time
from datetime import date
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from vendor_check_v19 import read_table, nkey  # noqa: E402

ID_RX = re.compile(r"^(?:EV?)?0*(\d+)$")
SKIP_COL = re.compile(r"date|datum|begda|endda|aedtm|erdat|updat|time|uzeit|uptim|credat|cretim|logdat|logtim|"
                      r"start|end$|^ende|^von$|^bis$", re.I)
SKIP_FILE = re.compile(r"^(~\$|case_|\.)|Jobs_IDoc_Summary", re.I)
MAX_ROWS = 40          # rows printed per file (all rows are counted)


def key_of(v):
    """Comparable key: digits without zeros / prefix for IDs, upper-case text otherwise."""
    s = str(v).strip().upper()
    m = ID_RX.match(s)
    return m.group(1) if m else s


def search(df, keys):
    """Boolean mask of rows where any (non-date) column matches one of the keys."""
    mask = pd.Series(False, index=df.index)
    for i, c in enumerate(df.columns):
        if SKIP_COL.search(str(c)):
            continue
        s = df.iloc[:, i].astype(str)
        sample = s[s.str.strip() != ""].head(2000)
        if sample.empty or not sample.str.contains(r"\d{4,}").any():
            continue
        k = s.str.strip().str.upper()
        dig = k.str.extract(r"^(?:EV?)?0*(\d+)$")[0]
        mask |= dig.isin(keys) | k.isin(keys)
    return mask


def show(df, rows, out):
    sub = df.loc[rows]
    keep = [i for i in range(sub.shape[1]) if sub.iloc[:, i].astype(str).str.strip().ne("").any()]
    sub = sub.iloc[:, keep]
    with pd.option_context("display.max_columns", 40, "display.width", 250, "display.max_colwidth", 40):
        out(sub.head(MAX_ROWS).to_string(index=False))
    if len(sub) > MAX_ROWS:
        out(f"   … {len(sub) - MAX_ROWS} more rows")


CACHE_DIR = ".case_cache"          # parsed extracts, reused until the source file changes


def _cache_key(p: Path) -> str:
    """File name + size + modification time + parser version: any change to the extract or to
    read_table (vendor_check_v19.py) gives a new key, so a cached table is never stale."""
    st = p.stat()
    parser = Path(__file__).resolve().parent / "vendor_check_v19.py"
    pv = int(parser.stat().st_mtime) if parser.exists() else 0
    return f"{p.name}.{st.st_size}.{st.st_mtime_ns}.{pv}.pkl"


def _cached(p: Path, loader):
    cdir = p.parent / CACHE_DIR
    cdir.mkdir(exist_ok=True)
    f = cdir / _cache_key(p)
    if f.exists():
        try:
            return pd.read_pickle(f), True
        except Exception:  # noqa: BLE001 - corrupt cache: rebuild
            pass
    obj = loader(p)
    for old in cdir.glob(p.name + ".*.pkl"):      # drop older versions of this file
        old.unlink(missing_ok=True)
    pd.to_pickle(obj, f)
    return obj, False


def tables(folder, with_report=True):
    """(label, DataFrame) for every extract, plus every sheet of the newest liveness workbook."""
    files = sorted(p for p in folder.iterdir()
                   if p.is_file() and p.suffix.lower() in (".tsv", ".txt", ".csv", ".xlsx", ".xls")
                   and not SKIP_FILE.search(p.name))
    reports = sorted((p for p in files if p.name.startswith("Vendor_Liveness_Check_")),
                     key=lambda p: p.stat().st_mtime)
    hits = misses = 0
    t0 = time.time()
    for p in files:
        if p.name.startswith("Vendor_Liveness_Check_") or p.name.startswith("RPRAPA00_variants"):
            continue
        try:
            df, hit = _cached(p, read_table)
            hits, misses = hits + hit, misses + (not hit)
            if not hit:
                print(f"   reading {p.name} …", flush=True)
            yield p.name, df
        except Exception as e:  # noqa: BLE001
            print(f"   (could not read {p.name}: {e})")
    print(f"   extracts: {hits} from cache, {misses} parsed ({time.time() - t0:.1f}s)", flush=True)
    if reports and with_report:
        rep = reports[-1]
        t1 = time.time()
        def load_sheets(path):
            out = {}
            for sheet, df in pd.read_excel(path, sheet_name=None, dtype=str).items():
                if sheet in ("Summary", "Liveness (as read)"):
                    continue
                df = df.fillna("")
                # drop the explanation tables written to the right of the data
                if "Column" in df.columns:
                    df = df.loc[:, :df.columns[list(df.columns).index("Column") - 1]]
                out[sheet] = df
            return out
        sheets, hit = _cached(rep, load_sheets)
        print(f"   {rep.name}: {'from cache' if hit else 'all sheets read (slowest part, cached for next time)'}"
              f" ({time.time() - t1:.1f}s)", flush=True)
        for sheet, df in sheets.items():
            yield f"{rep.name} › {sheet}", df
    elif reports:
        print(f"   {reports[-1].name}: skipped (--checks-only; add --with-report to include it)", flush=True)


def main(folder: Path, ids, checks_only=False, with_report=False):
    lines = []
    show_rows = [not checks_only]

    def out(x="", rows=False):
        if show_rows[0] or not rows:
            print(x)
        lines.append(str(x))

    keys = {key_of(i) for i in ids}
    out(f"Case lookup {date.today():%Y-%m-%d} | IDs: {', '.join(ids)} | keys searched: {', '.join(sorted(keys))}")
    data = list(tables(folder, with_report=not checks_only or with_report))

    # expand via GIN (PA0709): the person's other PERNRs
    related = set()
    for name, df in data:
        if "0709" not in name:
            continue
        gin_cols = [c for c in df.columns if nkey(c) in ("personid", "gin", "personidexternal", "pernrexternal")]
        if not gin_cols:
            continue
        hit = df[search(df, keys)]
        gins = {key_of(v) for c in gin_cols for v in hit[c] if str(v).strip()}
        if gins:
            other = df[df[gin_cols].apply(lambda col: col.map(key_of)).isin(gins).any(axis=1)]
            for _, r in other.iterrows():
                for v in r.values:
                    k = key_of(v)
                    if k.isdigit() and 5 <= len(k) <= 8 and k not in keys and k not in gins:
                        related.add(k)
            keys |= gins
    if related:
        out(f"Related PERNRs via GIN (PA0709): {', '.join(sorted(related))} – searched too")
        keys |= related

    found = {}
    for name, df in data:
        m = search(df, keys)
        n = int(m.sum())
        if not n:
            continue
        found[name] = df[m]
        out(rows=True)
        out(f"=== {name}: {n} row(s)", rows=True)
        show(df, m[m].index, lambda x="": out(x, rows=True))
    out()
    out("Not found in: " + (", ".join(n for n, _ in data if n not in found) or "–"))

    # incident-specific checks
    spec = Path(__file__).resolve().parent / "incident_checks.py"
    if spec.exists():
        s = importlib.util.spec_from_file_location("incident_checks", spec)
        mod = importlib.util.module_from_spec(s)
        s.loader.exec_module(mod)
        for fn in sorted(n for n in dir(mod) if n.startswith("check_")):
            out()
            out(f"--- {fn} ---")
            try:
                getattr(mod, fn)(ids=ids, keys=keys, found=found, data=dict(data), out=out, folder=folder)
            except Exception as e:  # noqa: BLE001
                out(f"   (check failed: {e})")

    txt = folder / f"case_{re.sub(r'[^A-Za-z0-9]', '', ids[0])}_{date.today():%Y%m%d}.txt"
    txt.write_text("\n".join(lines), encoding="utf-8")
    print(f"\nSaved: {txt}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    args = [a for a in sys.argv[2:] if not a.startswith("--")]
    t0 = time.time()
    main(Path(sys.argv[1]).expanduser(), args, checks_only="--checks-only" in sys.argv,
         with_report="--with-report" in sys.argv)
    print(f"Total run time: {time.time() - t0:.1f}s")
