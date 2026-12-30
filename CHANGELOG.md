# Changelog

## 1.0.0 — 2026-12-30

- `check`: audit a CSV for every value Excel would corrupt — leading-zero
  codes, 13+ digit IDs, scientific-notation codes, date-like codes and
  formula-injection cells; delimiter, encoding and BOM detection; exit
  code 1 when corruption would happen.
- `protect`: write an Excel-safe `.safe.xlsx` (code columns as text,
  genuine numbers numeric, frozen header) plus a plain-language
  `.audit.md` report. Original file never touched; no overwrite without
  `--force`; `--dry-run` preview.
- `repair`: opt-in restoration of stripped Pakistani mobiles
  (`3001234567` → `03001234567`) and 12-digit CNICs padded to 13, with
  every change listed.
- Sample `examples/contacts.csv` and 15 unit tests. Zero dependencies,
  Python 3.9+.
