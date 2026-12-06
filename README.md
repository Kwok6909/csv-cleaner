# csv-cleaner

Clean a messy invoice CSV into a clean CSV + Excel file, with bad rows flagged.

## What it does
- Normalises headers: ` Vendor Name ` → `vendor`
- Trims whitespace, fixes case on names
- Parses amounts like `$1,234.50` → `1234.5`
- Parses mixed dates (`2026/11/01`, `01-11-2026`, `Nov 2, 2026`) → ISO `2026-11-01`
- Removes duplicates (same invoice_no + vendor + amount)
- Flags bad rows (missing invoice_no, bad amount, bad date) into `flagged.csv`
- Writes `summary.json` with counts and total amount

## Run it
```bash
python3 clean_csv.py sample_messy.csv -o output/
cat output/summary.json
# Excel output (needs openpyxl):
pip install openpyxl
python3 clean_csv.py sample_messy.csv -o output/ --excel
```

Sample result (10 rows in):
- 6 cleaned, 1 duplicate removed, 3 flagged, total $5,208.75

## Test it
```bash
python3 test_clean_csv.py
```

## Requirements
Python 3.9+. Stdlib only for CSV output. `openpyxl` only if you want Excel output.
