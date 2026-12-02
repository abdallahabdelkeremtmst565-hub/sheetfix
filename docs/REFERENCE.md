# sheetfix reference

`sheetfix.py clean --file F --out DIR [options]`. Exit 0 on success, 2 on a bad option, a missing column, an unreadable file or a file over a limit.

## Rules, in the order they run on each cell

1. Whitespace: zero-width and bidi marks, no-break spaces become spaces, runs of whitespace become one, ends trimmed. Logged as `whitespace`.
2. The column rules you asked for (`phone`, `date`, `number`, `case`), in the order phone/date/number then case.
3. A cell longer than 2,000 characters is cut and logged.

A rule that cannot read a cell leaves it as it was and logs `<kind>: left as is (<reason>)`.

## Phone

Digits are taken after Arabic digits are converted. A `00` prefix means international. Between 8 and 15 digits are needed. With a leading `+` or `00` the digits are kept as they are. A leading `0` is replaced by the country code. Digits that already start with the country code get a `+`. Anything else is left alone.

## Date

Accepted: `YYYY-MM-DD` (also `YYYY/MM/DD`, `YYYY.MM.DD`, with an optional time that is dropped), `D/M/YYYY`, `D-M-YY`, `D.M.YYYY` (day first unless `--mdy`), `D Mon YYYY` with English month names. Two-digit years mean 20xx. Impossible dates (31/02) are left alone.

## Number

Currency words and symbols (EGP, USD, SAR, AED, EUR, GBP, ج.م, جنيه, ريال, درهم, $, €, £) are removed. Brackets or a leading minus mean negative. With both `.` and `,` present the later one is the decimal mark and the other must group digits in threes. With one mark: several marks must group digits in threes; exactly three digits after a single comma means thousands; exactly three digits after a single dot is ambiguous and left alone; otherwise it is a decimal mark.

## Dedupe key

Each key column is compared with case ignored and spaces collapsed. A column you passed to `--phone` is compared by its full digits (leading zeros ignored), so two different countries never merge. A row whose key columns are all empty is never treated as a duplicate. The first row stays in `cleaned.csv`.

## Limits

50 MB file, 100 MB per unzipped xlsx part (counted on real bytes), 200,000 rows, 3,000,000 cells, 200 MB of cell text, 1,000 columns. XML with a DOCTYPE or entity declaration is refused. Names, column names and paths in messages are cut to a few hundred characters.

## Tests

`python3 -W error -m unittest discover -s tests` (53 tests). A test regenerates `examples/output/` and compares it with the committed files.
