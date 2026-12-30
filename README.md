# ZeroKeep — Stop Excel From Corrupting Your CSV (Leading Zeros, CNICs, Long IDs)

**Excel eats the first zero of every Pakistani phone number and turns CNICs into `3.52E+12`. ZeroKeep checks your CSV first and hands you a copy Excel can't corrupt.**

Double-clicking a CSV makes Excel guess types. Your data pays for it:

| You saved | Excel shows | What happened |
|---|---|---|
| `03001234567` | `3001234567` | leading zero dropped |
| `3520212345678` (CNIC) | `3.52E+12` | scientific notation |
| `1234567890123456` (account no.) | `1234567890123450` | digits past the 15th lost **forever** |
| `MARCH1` (student code) | `1-Mar` | converted to a date |
| `1-2` (batch) | `2-Jan` | converted to a date |
| `12E5` (code) | `1200000` | read as a number |

Save over the file and the damage is permanent. Schools, clinics, shops and offices in Pakistan keep exactly these lists — `03…` mobiles and 13-digit CNICs — and lose them the same way every term.

## What ZeroKeep does

ZeroKeep is a small, offline Python tool with **zero dependencies**. It never touches your original file.

```bash
# 1. Audit only — see every value Excel would corrupt
python zerokeep.py check contacts.csv

# 2. Write an Excel-safe copy (contacts.safe.xlsx) + audit report
python zerokeep.py protect contacts.csv

# 3. Already stripped? Restore 03… mobiles and 13-digit CNICs (opt-in,
#    every change listed — never silent), then protect
python zerokeep.py repair contacts.csv
```

- **`check`** lists every at-risk value by class: leading-zero codes, 13+ digit IDs, scientific-notation codes (`12E5`), date-like codes (`MARCH1`, `1-2`), and formula-injection cells (`=`, `+`, `@`). It also detects delimiter (`;`, tab, `|`), encoding and BOM. Exit code `1` when corruption would happen, so scripts can gate on it.
- **`protect`** writes `contacts.safe.xlsx` where code columns are stored as **text** (Excel can never re-interpret them) while genuine numbers like fees stay **numeric** and summable. Header row is frozen. It also writes `contacts.audit.md`, a plain-language report of what was at risk.
- **`repair`** restores two unambiguous stripped patterns — 10-digit mobiles starting with `3` in a phone/mobile column → `03…`, and 12-digit values in a CNIC column → padded to 13 — and lists every change. It never guesses anywhere else.
- `--dry-run` previews without writing. Existing outputs are never overwritten without `--force`.
- `--json` prints the audit as machine-readable JSON (findings, counts by class, text columns) for scripts and CI — stdout stays pure JSON, and `check` still exits `1` when corruption would happen.
- `--text-columns roll_no,account_no` force-protects named columns as text even when today's values look safe (a roll number `59` is fine; tomorrow's `059` is not). A misspelled column name is an error, never silently ignored.
- `--out-dir protected/` writes the `.safe.xlsx` and `.audit.md` to another folder instead of next to the CSV.
- The safe copy opens ready to use: bold frozen header, column widths sized to the content (no `###` hiding a CNIC), and filters on.
- **Batch mode:** pass many files at once — `python zerokeep.py protect class-a.csv class-b.csv class-c.csv` — a whole term's lists in one run. One bad file never stops the rest; `--json` prints one parseable array for the batch.
- **Structural warnings:** duplicate or blank headers and ragged rows (values possibly shifted into the wrong column) are flagged in the report and JSON, even when no value would be corrupted.
- **Audit sheet inside the workbook:** every `.safe.xlsx` carries a second **ZeroKeep Audit** sheet listing what was protected and why, so the explanation travels with the file you share.

## Try it in 10 seconds

```bash
git clone https://github.com/Abrar892/zerokeep
cd zerokeep
python zerokeep.py check examples/contacts.csv
python zerokeep.py protect examples/contacts.csv
```

Open `examples/contacts.safe.xlsx` in Excel: mobiles keep their zero, CNICs stay 13 digits, fees still add up.

## Requirements

Python 3.9+. No packages to install, no internet, no account. Works on Windows, macOS and Linux.

## Run the tests

```bash
python -m unittest discover -s tests -v   # 30 tests
```

## Honest limits

- Digits already truncated past the 15th in a saved file **cannot** be recovered — no tool can invent them back. ZeroKeep prevents the loss; `repair` only restores the two patterns above.
- The `.safe.xlsx` is for safe viewing and sharing. Your original CSV stays the system of record.
- ZeroKeep assumes the first row is a header.

## FAQ

**Why not just format the column as Text in Excel?**
Because by the time you see the column, Excel has already converted the values — the zero is gone before formatting can help. You would have to import through the Text Import Wizard and set every column by hand, every time. ZeroKeep does it in one command, before Excel ever sees the file.

**Does it upload my contacts anywhere?**
No. It runs entirely on your machine, offline, with no dependencies. Your CNICs and phone numbers never leave your computer.

**What about Google Sheets / LibreOffice?**
They guess types the same way. The `.safe.xlsx` copy is safe in all three.

## License

MIT — see [LICENSE](LICENSE).

---

Built by [Muhammad Abrar](https://www.linkedin.com/in/muhammad-abrar-281987399/) · More small tools: [FigureFlow](https://github.com/Abrar892/figureflow) · [AI Context Guard](https://github.com/Abrar892/ai-context-guard)
