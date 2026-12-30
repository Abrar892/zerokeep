# Changelog

## 1.2.0 — 2026-12-30

- Batch mode: `check` / `protect` / `repair` accept many CSVs in one run;
  one bad file never stops the rest, batch `--json` prints one array,
  exit code is the worst per-file result.
- Structural warnings: duplicate/blank headers and ragged rows flagged in
  the human report, the `.audit.md` and JSON `warnings`.
- The safe XLSX now embeds a **ZeroKeep Audit** sheet (counts by class,
  warnings, repairs, at-risk values) so the report travels with the file.
- Tests: 30 (was 21).

## 1.1.0 — 2026-12-30

- `--json`: machine-readable audit output for scripts/CI (stdout stays
  pure JSON; `check` exit codes unchanged).
- `--text-columns`: force named columns to text even when current values
  look safe; unknown column names error out instead of being ignored.
- `--out-dir`: write the safe copy and audit report to another folder.
- Safe XLSX polish: bold header, content-sized column widths, autofilter.
- Tests: 21 (was 15).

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
