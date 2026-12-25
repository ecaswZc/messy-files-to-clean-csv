# messy-files-to-clean-csv

Takes a folder of CSV, Excel and text-PDF files that describe the same thing in different
layouts, and writes one clean CSV plus a file with every row it left out and why.

```
pip install -r requirements.txt
python3 clean.py samples --rules rules.json --out out
```

On the bundled samples this prints:

```
73 rows read = 64 clean + 9 rejected
```

## What it writes

| File | Contents |
|---|---|
| `out/clean.csv` | Rows that passed every rule, in one schema, with the file and row they came from |
| `out/rejects.csv` | Every other row: source file, row number, reason, original values |
| `out/report.json` | Counts per file and per reason, plus columns that were ignored |

If rows read does not equal clean plus rejected, the run stops and writes nothing.

## What it handles

- Different column names for the same field, mapped in `rules.json`
- UTF-8 or Windows-1252 text; comma, semicolon, tab or pipe separators
- `1.234,50` and `1,234.50` as the same number
- Dates in the formats you list, and real Excel dates
- PDF tables that repeat their header on every page
- Exact duplicates on the key you choose

## What it does not do

- **It does not guess.** `1,250` could be a thousand or a decimal, so it goes to `rejects.csv`.
- No OCR: a scanned or photographed PDF stops the run with a message.
- No fuzzy matching: `ACME Ltd` and `ACME Limited` stay separate.
- Only the first sheet of an Excel file is read.
- When two files repeat a key, the first one in file-name order is kept.
- It holds the data in memory. The largest run tested is 50,000 rows across five files.

## About the samples

All names, addresses and amounts in `samples/` are invented. This is a demonstration, not client
work. `python3 make_samples.py` rebuilds the files.

## Tests

```
python3 -m unittest discover -b tests
```
