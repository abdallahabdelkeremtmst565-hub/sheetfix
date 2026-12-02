#!/usr/bin/env python3
"""sheetfix: clean a messy Excel/CSV sheet and log every change. Standard library only, local, no network.

  sheetfix.py clean --file F --out DIR [--phone COL] [--date COL] [--number COL] [--case COL:lower|upper|title]
                    [--dedupe COL[,COL]]

Writes cleaned.csv, changes.csv (every edit: row, column, before, after, rule), duplicates.csv and summary.md.
It never edits your file and never deletes a duplicate silently: duplicates move to duplicates.csv.
Inputs: .csv or .xlsx (first sheet).
"""
import argparse, contextlib, csv, io, json, os, re, sys, zipfile, posixpath, zlib
import xml.etree.ElementTree as ET
from datetime import date
from decimal import Decimal, InvalidOperation

__version__ = "0.1.6"
AR = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,")
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


class UserError(Exception):
    pass


def clip(v, n=200):
    """Shorten an untrusted value for messages and finding details; flatten control characters."""
    v = re.sub(r"[\x00-\x1f\x7f]+", " ", str(v))
    return v if len(v) <= n else v[:n] + f"... ({len(v) - n} more characters)"


# ---------- reading ----------
# Limits. Tests and users can change them on the module (sheetfix.MAX_ROWS = ...).
MAX_FILE_MB = 50        # size of the file on disk
MAX_PART_MB = 100       # decompressed size of any one part inside an .xlsx
MAX_ROWS = 200000       # data rows per file
MAX_CELLS = 3000000     # rows x columns
MAX_DATA_MB = 200       # total text in all cells of one file (memory budget)
WARNINGS = []           # notes about the file just read (shown on screen and in summary.md)
MAX_COLS = 1000
MAX_SHARED_STRINGS = 1000000


def _limit(n_mb):
    return int(n_mb * 1024 * 1024)


class _Capped:
    """File-like wrapper that refuses to hand out more than `cap` bytes."""

    def __init__(self, f, cap, label):
        self.f, self.left, self.label, self.tail = f, cap, label, b""

    def read(self, n=-1):
        data = self.f.read(65536 if n is None or n < 0 else min(n, 65536))
        window = self.tail + data
        if b"<!DOCTYPE" in window or b"<!ENTITY" in window:
            raise UserError(f"{self.label}: contains a DOCTYPE/entity declaration, refusing to read it")
        self.tail = window[-16:]
        self.left -= len(data)
        if self.left < 0:
            raise UserError(f"{self.label}: more than {MAX_PART_MB} MB after unzipping, refusing to read it")
        return data

    def close(self):
        self.f.close()


def _col(ref):
    m = re.match(r"[A-Z]+", ref or "")
    if not m or len(m.group(0)) > 3:
        raise ValueError("bad cell reference")
    n = 0
    for ch in m.group(0):
        n = n * 26 + ord(ch) - 64
    return n - 1


def _xml_stream(z, name, path):
    info = z.getinfo(name)
    if info.file_size > _limit(MAX_PART_MB):
        raise UserError(f"{path}: part {name} is {info.file_size // 1048576} MB after unzipping (limit {MAX_PART_MB} MB)")
    with z.open(name) as head:  # quick refusal; the stream wrapper checks every byte as well
        if b"<!DOCTYPE" in head.read(65536):
            raise UserError(f"{path}: part {name} contains a DOCTYPE declaration, refusing to read it")
    return _Capped(z.open(name), _limit(MAX_PART_MB), f"{path}:{name}")


META_MAX_MB = 2  # workbook.xml and its relationships are tiny; anything bigger is refused, never read


def _read_meta(z, name, path):
    """Read a small workbook metadata part with the same protections as the data parts:
    declared size and real bytes are capped, DOCTYPE/entity declarations refused."""
    cap = _limit(META_MAX_MB)
    if z.getinfo(name).file_size > cap:
        raise UserError(f"{clip(path)}: part {name} is larger than {META_MAX_MB} MB after unzipping, refusing to read it")
    buf, total = [], 0
    with z.open(name) as f:
        while True:
            c = f.read(65536)
            if not c:
                break
            total += len(c)
            if total > cap:
                raise UserError(f"{clip(path)}: part {name} is larger than {META_MAX_MB} MB after unzipping, refusing to read it")
            buf.append(c)
    data = b"".join(buf)
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise UserError(f"{clip(path)}: part {name} contains a DOCTYPE/entity declaration, refusing to read it")
    return data


def _first_sheet(z, names, path):
    """The workbook's first tab, found through workbook.xml and its relationships. If that cannot be
    resolved the file is refused: guessing by file name can read the wrong tab and give a wrong answer."""
    sheets = [n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]
    if not sheets:
        raise UserError(f"{clip(path)}: no worksheet found")
    if "xl/workbook.xml" not in names:
        if len(sheets) == 1:
            return sheets[0]
        raise UserError(f"{clip(path)}: the workbook has no tab list and several sheets, so the first tab cannot be told. Save it again as .xlsx or CSV")
    why = "tab list not found"
    try:
        wb = ET.fromstring(_read_meta(z, "xl/workbook.xml", path))
        first = wb.find("m:sheets/m:sheet", NS)
        rid = first.get("{%s}id" % NS["r"]) if first is not None else None
        if rid:
            rels = ET.fromstring(_read_meta(z, "xl/_rels/workbook.xml.rels", path))
            for rel in rels:
                if rel.get("Id") == rid:
                    t = posixpath.normpath((rel.get("Target") or "").lstrip("/"))
                    if not t.startswith("xl/"):
                        t = posixpath.normpath("xl/" + t)
                    if t in names:
                        return t
            why = "the first tab points to a sheet that is not in the file"
    except (ET.ParseError, OSError, KeyError, zipfile.BadZipFile, zlib.error, AttributeError) as e:
        why = f"workbook metadata unreadable ({type(e).__name__})"
    raise UserError(f"{clip(path)}: cannot tell which sheet is the first tab ({why}). Save it again as .xlsx or CSV rather than risk reading the wrong sheet")


def iter_xlsx(path):
    """Yield rows (lists of str) from the first sheet, with size caps and clean errors."""
    nof = 0
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        raise UserError(f"{path}: not a valid .xlsx file")
    try:
        with z:
            names = z.namelist()
            ss = []
            if "xl/sharedStrings.xml" in names:
                cur = None
                with contextlib.closing(_xml_stream(z, "xl/sharedStrings.xml", path)) as src:
                    for ev, el in ET.iterparse(src, events=("start", "end")):
                        if ev == "start" and el.tag == "{%s}si" % NS["m"]:
                            cur = []
                        elif ev == "end" and el.tag == "{%s}t" % NS["m"] and cur is not None:
                            cur.append(el.text or "")
                        elif ev == "end" and el.tag == "{%s}si" % NS["m"]:
                            ss.append("".join(cur or []))
                            cur = None
                            el.clear()
                            if len(ss) > MAX_SHARED_STRINGS:
                                raise UserError(f"{path}: more than {MAX_SHARED_STRINGS} shared strings")
            with contextlib.closing(_xml_stream(z, _first_sheet(z, names, path), path)) as src:
                for ev, r in ET.iterparse(src, events=("end",)):
                    if r.tag != "{%s}row" % NS["m"]:
                        continue
                    row, pos = [], 0
                    for c in r.findall("m:c", NS):
                        i = _col(c.get("r")) if c.get("r") else pos
                        if i >= MAX_COLS:
                            raise UserError(f"{path}: more than {MAX_COLS} columns")
                        row.extend([""] * (i - len(row)))
                        t, v = c.get("t"), c.find("m:v", NS)
                        if t == "inlineStr":
                            val = "".join(x.text or "" for x in c.iter("{%s}t" % NS["m"]))
                        elif v is None:
                            val = ""
                            if c.find("m:f", NS) is not None:
                                nof += 1   # a formula the file never calculated: its value is unknown, not empty
                        elif t == "s":
                            idx = int(v.text)
                            if idx < 0 or idx >= len(ss):
                                raise ValueError("shared string index out of range")
                            val = ss[idx]
                        else:
                            val = v.text or ""
                        if i < len(row):
                            row[i] = val
                        else:
                            row.append(val)
                        pos = i + 1
                    r.clear()
                    yield row
            if nof:
                WARNINGS.append(f"{nof} formula cell(s) have no saved result (the file was never calculated in Excel), so they were read as empty. Open the file in Excel, save it, and run again.")
    except UserError:
        raise
    except (ET.ParseError, ValueError, KeyError, IndexError, TypeError, AttributeError,
            zipfile.BadZipFile, NotImplementedError, RuntimeError, OSError) as e:
        raise UserError(f"{clip(path)}: damaged or unsupported .xlsx ({type(e).__name__}: {clip(e)})")


def _sniff_encoding(path):
    with open(path, "rb") as f:
        head = f.read(65536)
    if head.startswith((b"\xff\xfe", b"\xfe\xff")):
        return ["utf-16"]
    if b"\x00" in head:
        raise UserError(f"{path}: looks like a binary or UTF-16 file without a BOM. Save it as CSV UTF-8 and try again")
    import codecs
    dec = codecs.getincrementaldecoder("utf-8-sig")()
    try:
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                dec.decode(chunk)
            dec.decode(b"", final=True)
        return ["utf-8-sig"]
    except UnicodeDecodeError:
        return ["cp1256"]


def iter_csv(path):
    encs = _sniff_encoding(path)
    for k, enc in enumerate(encs):
        try:
            with open(path, "r", encoding=enc, errors="strict", newline="") as f:
                sample = f.read(4096)
                f.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
                except csv.Error:
                    dialect = csv.excel
                for row in csv.reader(f, dialect):
                    yield row
                return
        except UnicodeDecodeError:
            if k == len(encs) - 1:
                raise UserError(f"{path}: cannot decode the file text")
            continue
        except csv.Error as e:
            raise UserError(f"{clip(path)}: CSV problem ({clip(e)})")


def iter_rows(path):
    if not os.path.exists(path):
        raise UserError(f"file not found: {path}")
    if os.path.getsize(path) > _limit(MAX_FILE_MB):
        raise UserError(f"{path}: file is larger than {MAX_FILE_MB} MB, split it first")
    return iter_xlsx(path) if path.lower().endswith(".xlsx") else iter_csv(path)


def read_table(path):
    del WARNINGS[:]
    """Return (header, list of dict rows). Row numbers count the rows that have data, header = row 1. Empty rows are skipped, so a number can be lower than the Excel row."""
    header, out, cells, seen, chars = None, [], 0, 0, 0
    # A cp1256 retry restarts the generator, so collect afresh each time it is created.
    for r in iter_rows(path):
        if not any(c.strip() for c in r):
            continue
        if header is None:
            header = [h.strip() for h in r]
            if len(header) > MAX_COLS:
                raise UserError(f"{path}: more than {MAX_COLS} columns")
            if header.count("") > 1:
                raise UserError(f"{clip(path)}: more than one column has no name in the header; name them so no data is lost")
            names = [h for h in header if h]
            dup = sorted({h for h in names if names.count(h) > 1})
            if dup:
                raise UserError(f"{clip(path)}: the column name \"{clip(dup[0], 80)}\" appears more than once; rename one so no data is lost")
            seen = 1
            continue
        seen += 1
        if len(out) >= MAX_ROWS:
            raise UserError(f"{path}: more than {MAX_ROWS} rows, split the file")
        cells += len(header)
        if cells > MAX_CELLS:
            raise UserError(f"{path}: more than {MAX_CELLS} cells, split the file")
        if len(r) > len(header):
            raise UserError(f"{clip(path)}: row {seen} has {len(r)} fields but the header has {len(header)} columns; "
                            "the extra data would be silently lost. Fix the row or add a column name")
        r = list(r) + [""] * (len(header) - len(r))
        vals = [c.strip() for c in r]
        chars += sum(len(v) for v in vals)
        if chars > MAX_DATA_MB * 1024 * 1024:
            raise UserError(f"{clip(path)}: more than {MAX_DATA_MB} MB of text in the cells, split the file")
        d = dict(zip(header, vals))
        d["\x00row"] = seen
        out.append(d)
    if header is None:
        raise UserError(f"{path}: file is empty")
    return header, out


def read_header(path):
    for r in iter_rows(path):
        if any(c.strip() for c in r):
            return [h.strip() for h in r]
    raise UserError(f"{path}: file is empty")


def load_map(path):
    try:
        with open(path, encoding="utf-8-sig") as f:
            m = json.load(f)
    except (OSError, ValueError) as e:
        raise UserError(f"cannot read map file {clip(path)}: {clip(e)}")
    if not isinstance(m, dict):
        raise UserError(f"map file {path}: top level must be a JSON object")
    return m


def map_get(m, path, *keys, kind=dict):
    """Fetch m[k1][k2]... with a clear error. Checks the final type."""
    cur = m
    for k in keys:
        if not isinstance(cur, dict) or k not in cur:
            raise UserError(f'map file {path}: missing key "{"/".join(keys)}"')
        cur = cur[k]
    if not isinstance(cur, kind):
        raise UserError(f'map file {path}: "{"/".join(keys)}" must be a {kind.__name__}')
    return cur


def need(header, name, what, path):
    if name not in header:
        raise UserError(f'{clip(path)}: column "{clip(name, 80)}" ({what}) not found. Columns present: {clip(", ".join(header), 400)}')


SAFE_CELLS = True  # --raw turns this off
_NUMLIKE = re.compile(r"^[-+]?[\d.,]+$")


def safe_cell(v):
    """Stop spreadsheets from running a cell as a formula: prefix an apostrophe when
    it starts with = + - @ (or tab / CR) and is not a plain number."""
    if isinstance(v, str) and v and v[0] in "=+-@\t\r" and not _NUMLIKE.match(v.translate(AR)):
        return "'" + v
    return v


def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=header, extrasaction="ignore")
        w.writerow({h: (safe_cell(h) if SAFE_CELLS else h) for h in header})  # header cells can be formula-like too
        for r in rows:
            w.writerow({k: (safe_cell(v) if SAFE_CELLS else v) for k, v in r.items()})





# ---------- cleaning rules ----------
_INVIS = re.compile("[\u200b\u200c\u200d\u200e\u200f\u202a-\u202e\u2060\ufeff\u00a0\u2007\u202f]")
MONTHS = {m: i + 1 for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split())}
MAX_NUM_CHARS = 100  # longer text is not a number (also keeps int conversion far below Python's digit limit)
MAX_CELL = 2000  # longer cells are cut in cleaned.csv and noted in the log
CASES = ("lower", "upper", "title")


def tidy(s):
    """Invisible characters out, runs of whitespace to one space."""
    return re.sub(r"\s+", " ", _INVIS.sub(" ", s)).strip()


def fix_phone(s, cc="20"):
    """Return (new, why). new is None when the value cannot be read as a phone number."""
    raw = s.translate(AR)
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("00"):
        digits = digits[2:]
        lead = True
    else:
        lead = raw.lstrip().startswith("+")
    if not 8 <= len(digits) <= 15:
        return None, "not 8 to 15 digits"
    if not digits.strip("0"):
        return None, "all zeros"
    if digits.startswith("0") and not lead:
        digits = cc + digits.lstrip("0")
    elif not lead and not digits.startswith(cc):
        return None, "no country code and no leading 0, cannot tell the country"
    return "+" + digits, ""


def fix_date(s, mdy=False):
    s = s.translate(AR).strip()
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d.*)?", s)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})", s)
        if m:
            a, b, y = m.groups()
            d, mo = (int(b), int(a)) if mdy else (int(a), int(b))
            y = int(y) + (2000 if int(y) < 100 else 0)
        else:
            m = re.fullmatch(r"(\d{1,2})\s+([A-Za-z]{3})[A-Za-z]*\.?,?\s+(\d{4})", s)
            if not m or m.group(2).lower() not in MONTHS:
                return None, "date style not recognised"
            d, mo, y = int(m.group(1)), MONTHS[m.group(2).lower()], int(m.group(3))
    try:
        return date(y, mo, d).isoformat(), ""
    except ValueError:
        return None, "not a real date"


_CUR = re.compile(r"(?i)(egp|usd|sar|aed|eur|gbp|ج\.?\s?م\.?|جنيه|ريال|ر\.?\s?س\.?|درهم|[$€£])")


def fix_number(s):
    """'١٢٣٤٫٥٠', '1,234.50', '1.234,50', 'EGP 1 200' -> plain number text. Ambiguous '1.234' is left alone."""
    if len(s) > MAX_NUM_CHARS:
        return None, "too long to be a number"
    t = _CUR.sub("", s.translate(AR)).replace(" ", "")
    neg = t.startswith("(") and t.endswith(")")
    t = t.strip("()")
    if t.startswith("-") or t.startswith("−"):
        neg, t = True, t[1:]
    if not re.fullmatch(r"\d[\d.,]*", t):
        return None, "not a number"
    if "," in t and "." in t:
        dec = "," if t.rfind(",") > t.rfind(".") else "."
        thou = "." if dec == "," else ","
        if t.count(dec) > 1:
            return None, "more than one decimal mark"
        whole = t.split(dec)[0].split(thou)
        if not (1 <= len(whole[0]) <= 3 and all(len(p) == 3 for p in whole[1:])) or t.rfind(thou) > t.rfind(dec):
            return None, "separators do not form a clean number"
        t = t.replace(thou, "").replace(dec, ".")
    elif "," in t or "." in t:
        mark = "," if "," in t else "."
        parts = t.split(mark)
        if len(parts) > 2:
            if not all(len(p) == 3 for p in parts[1:]):
                return None, "ambiguous separators"
            t = "".join(parts)
        elif len(parts[1]) == 3:
            if mark == ".":
                return None, "ambiguous: 1.234 could be 1234 or 1.234"
            t = "".join(parts)
        else:
            t = parts[0] + "." + parts[1]
    try:
        v = Decimal(t)
    except InvalidOperation:
        return None, "not a number"
    out = format(v.normalize(), "f") if v != v.to_integral() else str(int(v))
    return ("-" + out if neg and v != 0 else out), ""


def fix_case(s, how):
    return {"lower": s.lower, "upper": s.upper, "title": s.title}[how]()


def dedupe_key(row, cols, kinds):
    parts = []
    for c in cols:
        v = row[c]
        if kinds.get(c) == "phone":
            v = re.sub(r"\D", "", v.translate(AR)).lstrip("0")  # full digits: last-9 merges different countries
        parts.append(re.sub(r"\s+", " ", v).casefold().strip())
    return tuple(parts)


def refuse_overwrite(out_path, input_path):
    """Refuse to write out_path when it is the input file, a hard link to it, or any symlink."""
    if os.path.normcase(os.path.realpath(out_path)) == os.path.normcase(os.path.realpath(input_path)):
        raise UserError(f"the output file {clip(out_path)} is your input file; choose a different --out folder so nothing is overwritten")
    if os.path.islink(out_path):
        raise UserError(f"{clip(out_path)}: a symlink already exists there; refusing to write through it")
    try:
        if os.path.samefile(out_path, input_path):
            raise UserError(f"the output file {clip(out_path)} is your input file (hard link); choose a different --out folder")
    except OSError:
        pass


def do_clean(a):
    header, rows = read_table(a.file)
    spec = {}  # column -> list of (kind, arg)
    kinds = {}
    for flag, kind in (("phone", "phone"), ("date", "date"), ("number", "number")):
        for c in getattr(a, flag) or []:
            need(header, c, kind, a.file)
            spec.setdefault(c, []).append((kind, None))
            kinds[c] = kind
    for item in a.case or []:
        c, _, how = item.rpartition(":")
        if how not in CASES or not c:
            raise UserError(f'--case needs COL:lower, COL:upper or COL:title, got "{clip(item, 80)}"')
        need(header, c, "case", a.file)
        spec.setdefault(c, []).append(("case", how))
    dd = [x for x in (a.dedupe or "").split(",") if x]
    for c in dd:
        need(header, c, "dedupe", a.file)
    changes, dups, kept, seen = [], [], [], {}
    counts = {}
    unread = {}

    def log(r, c, before, after, rule):
        counts[rule] = counts.get(rule, 0) + 1
        if len(changes) < MAX_LOG:
            changes.append({"row": r["\x00row"], "column": c, "before": clip(before, 200), "after": clip(after, 200), "rule": rule})

    for r in rows:
        for c in header:
            v = r[c]
            t = tidy(v)
            if t != v:
                log(r, c, v, t, "whitespace")
                v = t
            for kind, arg in spec.get(c, []):
                if not v:
                    continue
                if kind == "case":
                    n = fix_case(v, arg)
                    why = ""
                elif kind == "phone":
                    n, why = fix_phone(v, a.country_code)
                elif kind == "date":
                    n, why = fix_date(v, a.mdy)
                else:
                    n, why = fix_number(v)
                if n is None:
                    unread.setdefault(c, []).append(r["\x00row"])
                    log(r, c, v, v, f"{kind}: left as is ({why})")
                elif n != v:
                    log(r, c, v, n, kind)
                    v = n
            if len(v) > MAX_CELL:
                log(r, c, v, v[:MAX_CELL], "cut to 2000 characters")
                v = v[:MAX_CELL]
            r[c] = v
        if dd:
            k = dedupe_key(r, dd, kinds)
            if any(k) and k in seen:
                dups.append([r["\x00row"], seen[k]] + [r[c] for c in header])  # positional: a user column may be named "row"
                continue
            seen.setdefault(k, r["\x00row"])
        kept.append(r)
    os.makedirs(a.out, exist_ok=True)
    for name in ("cleaned.csv", "changes.csv", "duplicates.csv", "summary.md"):
        refuse_overwrite(os.path.join(a.out, name), a.file)
    write_csv(os.path.join(a.out, "cleaned.csv"), header, kept)
    write_csv(os.path.join(a.out, "changes.csv"), ["row", "column", "before", "after", "rule"], changes)
    with open(os.path.join(a.out, "duplicates.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow([safe_cell(v) if SAFE_CELLS else v for v in ["row", "duplicate_of_row"] + header])
        for d in dups:
            w.writerow([safe_cell(v) if SAFE_CELLS and isinstance(v, str) else v for v in d])
    for w in WARNINGS:
        print("warning:", w, file=sys.stderr)
    n_changes = sum(v for k, v in counts.items() if "left as is" not in k)
    lines = ["# Clean summary", "",
             f"Rows read: {len(rows)}. Rows in cleaned.csv: {len(kept)}. Duplicates moved to duplicates.csv: {len(dups)}.",
             f"Cells changed: {n_changes}. Cells left as they were because they could not be read: "
             f"{sum(v for k, v in counts.items() if 'left as is' in k)}.", "", "| rule | cells |", "|---|---|"]
    lines += [f"| {k} | {v} |" for k, v in sorted(counts.items())]
    if len(changes) >= MAX_LOG:
        lines += ["", f"changes.csv lists the first {MAX_LOG} changes only; the counts above are complete."]
    for w in WARNINGS:
        lines += ["", "Warning: " + w]
    lines += ["", "Cells with leading or trailing spaces are always trimmed when the file is read (not counted above).",
              "Row numbers count rows that have data (header is row 1); empty rows are skipped, so a number can be lower than the Excel row. Your original file is not changed.", ""]
    with open(os.path.join(a.out, "summary.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"{len(rows)} rows, {n_changes} cells changed, {len(dups)} duplicates moved, "
          f"{sum(len(v) for v in unread.values())} cells could not be read. Wrote {a.out}/cleaned.csv, changes.csv, duplicates.csv, summary.md")
    return 0


MAX_LOG = 50000


def main(argv=None):
    p = argparse.ArgumentParser(prog="sheetfix", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--version", action="version", version=__version__)
    sp = p.add_subparsers(dest="cmd", required=True)
    c = sp.add_parser("clean", help="clean one file")
    c.add_argument("--file", required=True)
    c.add_argument("--out", required=True)
    c.add_argument("--phone", action="append", metavar="COL", help="phone column (repeatable)")
    c.add_argument("--date", action="append", metavar="COL", help="date column, written as YYYY-MM-DD (repeatable)")
    c.add_argument("--number", action="append", metavar="COL", help="number column, written as plain digits (repeatable)")
    c.add_argument("--case", action="append", metavar="COL:how", help="lower, upper or title for Latin text (repeatable)")
    c.add_argument("--dedupe", metavar="COLS", help="comma-separated key columns; later repeats go to duplicates.csv")
    c.add_argument("--country-code", default="20", help="country code for numbers starting with 0 (default 20)")
    c.add_argument("--mdy", action="store_true", help="read 01/02/2027 as month first")
    c.add_argument("--raw", action="store_true", help="do not prefix formula-like cells with an apostrophe")
    a = p.parse_args(argv)
    if not re.fullmatch(r"\d{1,3}", a.country_code):
        print("error: --country-code must be 1 to 3 digits", file=sys.stderr)
        return 2
    global SAFE_CELLS
    SAFE_CELLS = not a.raw
    try:
        return do_clean(a)
    except (KeyError, TypeError, AttributeError, ValueError, OSError) as e:
        print(f"error: unexpected problem with the input ({type(e).__name__}: {clip(e, 200)})", file=sys.stderr)
        return 2
    except UserError as e:
        print("error:", e, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
