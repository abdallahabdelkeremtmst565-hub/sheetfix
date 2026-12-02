"""Repeatable before/after on the invented sample (truth: 80 customers, total balance printed by make_sample.py).
BEFORE: what a spreadsheet does with the raw file: distinct customers by exact text, dates that are ISO,
        balances that a plain number parse accepts.
AFTER:  the same three counts on sheetfix's cleaned.csv (deduped on customer and phone).
Run: python3 examples/before_after.py"""
import csv, os, re, sys, tempfile
here = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(here, ".."))
import sheetfix as sf


def rd(p):
    with open(p, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def measure(rows):
    people = {(r["customer"], r["phone"]) for r in rows}
    iso = sum(1 for r in rows if re.fullmatch(r"\d{4}-\d\d-\d\d", r["signup_date"]))
    total, ok = 0.0, 0
    for r in rows:
        try:
            total += float(r["balance"]); ok += 1
        except ValueError:
            pass
    return len(people), iso, ok, total, len(rows)


def run():
    src = os.path.join(here, "..", "sample", "customers_messy.csv")
    raw = rd(src)
    out = tempfile.mkdtemp()
    sf.main(["clean", "--file", src, "--out", out, "--phone", "phone", "--date", "signup_date", "--number", "balance",
             "--case", "customer:title", "--dedupe", "customer,phone"])
    return measure(raw), measure(rd(os.path.join(out, "cleaned.csv")))


if __name__ == "__main__":
    (b, a) = run()
    print(f"BEFORE: {b[0]} distinct customers (truth 80), {b[1]}/{b[4]} ISO dates, {b[2]}/{b[4]} balances readable")
    print(f"AFTER:  {a[0]} distinct customers (truth 80), {a[1]}/{a[4]} ISO dates, {a[2]}/{a[4]} balances readable, total balance {a[3]:,.0f}")
