"""Regenerates sample/customers_messy.csv: 120 invented customer rows. 80 distinct customers, the other 40 rows are repeats typed
differently (phone styles, spacing, case). Signup dates and balances come in mixed styles. The truth (80 customers and the
total balance of those 80) is printed.
Run: python3 examples/make_sample.py"""
import csv, os, random
from datetime import date, timedelta
random.seed(11)
AR = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
first = ["Omar", "Sara", "Karim", "Nour", "Hana", "Youssef", "Mona", "Tarek", "Dina", "Ali"]
last = ["Hassan", "Fouad", "Samir", "Adel", "Nabil", "Lotfy", "Said", "Gamal"]
custs = []
for i in range(80):
    custs.append((f"{first[i % 10]} {last[(i * 3) % 8]} {i // 10 + 1}", "01" + random.choice("0125") + "".join(random.choice("0123456789") for _ in range(8)), random.randrange(2, 12) * 50))
def phone(p, k):
    return [p, "+2" + p, "+20 " + p[1:4] + " " + p[4:7] + " " + p[7:], "002" + p, p.translate(AR), p[:4] + "-" + p[4:]][k % 6]
def datef(d, k):
    return [d.isoformat(), d.strftime("%d/%m/%Y"), f"{d.day}-{d.month}-{d.year}", d.strftime("%d %b %Y"), d.strftime("%d/%m/%Y").translate(AR)][k % 5]
def amt(n, k):
    s = f"{n:,}"
    return [str(n), s, f"EGP {s}", str(n).translate(AR), f"{s}.00"][k % 5]
order = list(range(80)) + [random.randrange(80) for _ in range(40)]
random.shuffle(order)
rows = []
for k, ci in enumerate(order):
    name, p, n = custs[ci]
    nm = [name, "  " + name, name.upper(), name.lower(), name.replace(" ", "  ")][k % 5]
    rows.append([1000 + k, nm, phone(p, k + ci), datef(date(2027, 1, 1) + timedelta(days=k % 60), k), amt(n, k)])
here = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(here, "..", "sample", "customers_messy.csv"), "w", encoding="utf-8", newline="") as f:
    w = csv.writer(f)
    w.writerow(["id", "customer", "phone", "signup_date", "balance"])
    w.writerows(rows)
print("customers", len(custs), "total balance", sum(c[2] for c in custs))
