#!/usr/bin/env python3
"""Describe extract files WITHOUT showing their data – safe to copy into a chat.

For each file: name, size, delimiter, number of rows, and per column the header plus the
SHAPE of up to 3 sample values (letters -> A, digits -> 9, other characters kept, max 25 chars),
the number of distinct values and how many are empty. Short code columns (<= 15 distinct
values, each <= 5 characters, e.g. employee group, company code, status) also show those
values in full, since they are codes, not personal data – pass --no-codes to hide them.

Usage:
  python3 describe_extracts.py <folder> [name filter] [--no-codes] [--labels]
  --labels: also show the values of code / label columns (type, group, method, country, currency,
            status) with at most 15 distinct values – never names, accounts, IBANs or card numbers.
  python3 describe_extracts.py ~/Documents/VendorData PC
"""
import csv
import io
import re
import sys
from pathlib import Path

LABELS = re.compile(r"label|externalname|externalcode|type|method|group|country|currency|status|class", re.I)
PERSONAL = re.compile(r"name|vorna|nachn|first|last|mail|phone|tel|birth|gbdat|street|stras|address|"
                      r"addr|iban|bankn|account|acct|ssn|perid|passport|city|ort01|pstlz|postal|zip", re.I)


LABELS_ON = False


def shape(v):
    v = str(v).strip()
    s = re.sub(r"[A-Za-zÀ-ÿ]", "A", v)
    s = re.sub(r"\d", "9", s)
    return (s[:25] + "…") if len(s) > 25 else s


def read_rows(path):
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-16", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    first = text.splitlines()[0] if text else ""
    delim = max(["\t", ";", ",", "|"], key=first.count)
    csv.field_size_limit(sys.maxsize)
    rows = list(csv.reader(io.StringIO(text), delimiter=delim, quoting=csv.QUOTE_NONE))
    rows = [r for r in rows if any(c.strip() for c in r)]
    # SAP list exports: a date / title line above the real header – use the fullest of the top 15 rows
    top = rows[:15]
    best = max(range(len(top)), key=lambda i: (sum(1 for c in top[i] if c.strip()), -i)) if top else 0
    if best:
        print(f"  skipped {best} title row(s) above the header")
    return delim, rows[best:]


def read_xlsx(path):
    try:
        import pandas as pd
    except ImportError:
        return None
    out = {}
    for sheet, df in pd.read_excel(path, sheet_name=None, dtype=str, header=None).items():
        rows = df.fillna("").astype(str).values.tolist()
        # skip title lines above the real header: the header is the first of the top 15 rows with the
        # most filled cells (a title line like 'Exported to Excel on …' fills only one cell)
        top = rows[:15]
        best = max(range(len(top)), key=lambda i: (sum(1 for c in top[i] if c.strip()), -i)) if top else 0
        if best:
            print(f"  sheet '{sheet}': skipped {best} title row(s) above the header")
        out[sheet] = rows[best:]
    return out


def describe(name, rows, delim, show_codes):
    if not rows:
        print(f"  (empty)")
        return
    hdr, data = rows[0], rows[1:]
    print(f"  delimiter {repr(delim)} | data rows: {len(data):,} | header columns: {len(hdr)}")
    from collections import Counter
    widths = Counter(len(r) for r in data)
    print(f"  fields per data row: {dict(widths.most_common(6))}"
          + ("   <-- data rows do NOT match the header" if set(widths) != {len(hdr)} else ""))
    dup = [h for h, n in Counter(h.strip() for h in hdr).items() if n > 1]
    if dup:
        print(f"  repeated header names: {dup}")
    ncol = max([len(hdr)] + list(widths))
    hdr = hdr + [f"(no header – field {j + 1})" for j in range(len(hdr), ncol)]
    for i, h in enumerate(hdr):
        vals = [r[i].strip() if i < len(r) else "" for r in data]
        filled = [v for v in vals if v]
        distinct = set(filled)
        samples = list(dict.fromkeys(shape(v) for v in filled))[:3]
        line = f"  {i + 1:>3}. {h.strip()[:40]:<40} empty {len(vals) - len(filled):>7,} | distinct {len(distinct):>7,} | shapes {samples}"
        if show_codes and 0 < len(distinct) <= 15 and max(map(len, distinct)) <= 5 and not PERSONAL.search(h):
            line += f" | values {sorted(distinct)}"
        elif LABELS_ON and 0 < len(distinct) <= 15 and LABELS.search(h) and not re.search(
                r"first name|last name|payee|account|iban|card|worker", h, re.I):
            line += f" | values {sorted(v[:60] for v in distinct)}"
        print(line)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    show_codes = "--no-codes" not in sys.argv
    global LABELS_ON
    LABELS_ON = "--labels" in sys.argv
    if not args:
        sys.exit(__doc__)
    folder = Path(args[0]).expanduser()
    flt = args[1].lower() if len(args) > 1 else ""
    files = sorted(p for p in folder.iterdir() if p.is_file() and not p.name.startswith(".")
                   and flt in p.name.lower())
    print(f"Folder: {folder}  ({len(files)} files{', filter ' + repr(flt) if flt else ''})\n")
    for p in files:
        print(f"== {p.name}  ({p.stat().st_size / 1024:,.0f} KB)")
        if p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
            sheets = read_xlsx(p)
            if sheets is None:
                print("  (pandas not available – save as tab-delimited text instead)")
                continue
            for sh, rows in sheets.items():
                print(f"  sheet '{sh}'")
                describe(p.name, rows, "xlsx", show_codes)
        else:
            try:
                delim, rows = read_rows(p)
            except Exception as e:                                   # noqa: BLE001
                print(f"  could not read: {e}")
                continue
            describe(p.name, rows, delim, show_codes)
        print()


if __name__ == "__main__":
    main()
