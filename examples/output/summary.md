# Clean summary

Rows read: 120. Rows in cleaned.csv: 80. Duplicates moved to duplicates.csv: 40.
Cells changed: 339. Cells left as they were because they could not be read: 0.

| rule | cells |
|---|---|
| case | 48 |
| date | 96 |
| number | 72 |
| phone | 99 |
| whitespace | 24 |

Cells with leading or trailing spaces are always trimmed when the file is read (not counted above).
Row numbers count rows that have data (header is row 1); empty rows are skipped, so a number can be lower than the Excel row. Your original file is not changed.
