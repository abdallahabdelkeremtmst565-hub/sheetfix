# sheetfix

Clean a messy Excel or CSV sheet and see every change. Mixed phone styles, five date formats, Arabic digits, `EGP 1,200` amounts, stray spaces and repeated customers become one tidy file. Python 3.9+, standard library only, local, no upload.

```
python3 sheetfix.py clean --file customers.xlsx --out out \
  --phone phone --date signup_date --number balance --case customer:title --dedupe customer,phone
```

Writes to `out/`:

| file | what it is |
|---|---|
| cleaned.csv | the cleaned rows (UTF-8, opens in Excel) |
| changes.csv | every edit: row, column, before, after, rule |
| duplicates.csv | rows moved out as repeats, with the row they repeat |
| summary.md | counts per rule |

Your file is never changed. Nothing is deleted silently: duplicates go to `duplicates.csv`, and a cell that cannot be read is left as it was and logged.

## What each option does

| option | result |
|---|---|
| (always) | invisible characters removed, runs of spaces become one, leading and trailing spaces trimmed |
| `--phone COL` | `+201012345678`. Reads `01012345678`, `+20 101 234 5678`, `00201012345678`, Arabic digits. `--country-code` sets the code used for numbers that start with 0 (default 20) |
| `--date COL` | `2027-01-31`. Reads `31/01/2027`, `31-1-27`, `31 Jan 2027`, Arabic digits. Day first; `--mdy` for month first |
| `--number COL` | plain number: `1,234.50`, `1.234,50`, `١٢٣٤٫٥٠`, `EGP 1 200`, `(300)` become `1234.5`, `1234.5`, `1234.5`, `1200`, `-300`. `1.234` is ambiguous (1234 or 1.234) and is left alone |
| `--case COL:lower\|upper\|title` | changes Latin letters only; Arabic text is not touched |
| `--dedupe COLS` | rows with the same key (case, spacing and phone style ignored) after the first go to `duplicates.csv` |

Each of `--phone`, `--date`, `--number`, `--case` can be repeated for more columns.

## Worked example and before/after

`sample/customers_messy.csv` is invented: 120 rows, 80 real customers, the rest repeats typed differently. `python3 examples/before_after.py` counts what a spreadsheet sees in the raw file and in `cleaned.csv`:

```
BEFORE: 120 distinct customers (truth 80), 24/120 ISO dates, 96/120 balances readable
AFTER:  80 distinct customers (truth 80), 80/80 ISO dates, 80/80 balances readable, total balance 24,850
```

The truth (80 customers, balance total 24,850) comes from the generator, `examples/make_sample.py`. "Before" is a plain exact-text count, not a claim about any particular program. Output is in `examples/output/`.

## Limits

- Phone numbers are formatted, not checked against a real network. A number with no leading 0, no `+` and no country code is left alone.
- Two different people with the same name and phone number are treated as one. Check `duplicates.csv`.
- Two columns with the same name, or more than one column with an empty header, are refused (name them), so no data is silently lost. Text longer than 100 characters is never treated as a number.
- Row numbers count rows that have data (empty rows are skipped), so a number can be lower than the Excel row.
- Reads `.csv` and the first tab of `.xlsx` (workbook tab order; cached values, formulas not recalculated). Writes CSV only. Rows wider than the header are refused, the output never overwrites the input (symlinks and hard links included), and formula-like headers are apostrophe-guarded.
- Memory: measured on invented data, a 200,000-row, 10-column file (about 19 MB CSV) peaked at about 230 MB during `clean` (Python 3.10, Linux). A file may hold up to 3,000,000 cells and 200 MB of cell text; bigger files are refused with a message to split them.
- The first sheet is found through the workbook's own tab list. If that cannot be resolved the file is refused, never guessed. A formula with no saved result (file never calculated in Excel) is read as empty and a warning says how many.
- Limits: 50 MB file, 200,000 rows, 3,000,000 cells, 1,000 columns. A cell is cut at 2,000 characters (and logged). `changes.csv` lists the first 50,000 changes; the counts in `summary.md` are complete.
- Output cells starting with `=`, `+`, `-` or `@` get an apostrophe so a spreadsheet cannot run them. `--raw` turns this off.

## Tests

`python3 -W error -m unittest discover -s tests`
