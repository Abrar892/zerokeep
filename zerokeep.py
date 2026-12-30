#!/usr/bin/env python3
"""ZeroKeep — stop Excel corrupting your CSV.

Excel guesses types when it opens a CSV. A Pakistani mobile like
03001234567 loses its leading zero, a 13-digit CNIC turns into 3.52E+12,
16+ digit account numbers lose digits past the 15th forever, and codes
like MARCH1 or 1-2 become dates. Saving over the file makes it permanent.

ZeroKeep checks a CSV first, reports every value Excel would corrupt,
and writes an Excel-safe .xlsx copy where code columns stay text and
genuine numbers stay numeric. Your original file is never touched.

Offline, zero dependencies, Python 3.9+.

Usage:
    python zerokeep.py check   contacts.csv
    python zerokeep.py protect contacts.csv [--force] [--dry-run]
    python zerokeep.py repair  contacts.csv [--force] [--dry-run]
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape

__version__ = "1.1.0"

# --------------------------------------------------------------------------
# Corruption classes Excel applies to CSV values
# --------------------------------------------------------------------------

LEADING_ZERO = "leading-zero"        # 03001234567 -> 3001234567
LONG_NUMBER = "long-number"          # 13+ digits -> 3.52E+12, 16+ truncated
SCIENTIFIC_CODE = "scientific-code"  # 12E5 -> 1200000
DATE_LIKE = "date-like"              # MARCH1 / 1-2 / 12/3 -> a date
FORMULA = "formula-injection"        # =cmd / +cmd / @cmd run as formulas

RISK_DESCRIPTIONS = {
    LEADING_ZERO: "Excel drops the leading zero",
    LONG_NUMBER: "Excel shows scientific notation / truncates past 15 digits",
    SCIENTIFIC_CODE: "Excel reads this code as a number in scientific notation",
    DATE_LIKE: "Excel converts this code into a date",
    FORMULA: "Excel may run this cell as a formula",
}

_LEADING_ZERO_RE = re.compile(r"^[+-]?0\d+$")
_DIGITS_RE = re.compile(r"^\d+$")
_SCIENTIFIC_RE = re.compile(r"^[+-]?\d+(\.\d+)?[eE][+-]?\d+$")
_MONTHS = ("jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec|"
           "january|february|march|april|june|july|august|september|"
           "october|november|december")
_DATE_LIKE_RES = [
    re.compile(rf"^({_MONTHS})[- ]?\d{{1,4}}$", re.IGNORECASE),   # MARCH1, Sep-24
    re.compile(r"^\d{1,2}[-/]\d{1,2}([-/]\d{2,4})?$"),            # 1-2, 12/3/24
    re.compile(r"^\d{1,2}[- ](" + _MONTHS + r")([ -]\d{2,4})?$", re.IGNORECASE),
]
_NUMBER_RE = re.compile(r"^[+-]?(\d+\.\d*|\.\d+|\d+)$")


def classify(value: str) -> str | None:
    """Return the corruption class Excel would apply, or None if safe."""
    v = value.strip()
    if not v:
        return None
    if v[0] in "=+@" or (v[0] == "-" and len(v) > 1 and not v[1].isdigit()):
        return FORMULA
    if _LEADING_ZERO_RE.match(v):
        return LEADING_ZERO
    if _DIGITS_RE.match(v) and len(v) >= 13:
        return LONG_NUMBER
    if _SCIENTIFIC_RE.match(v) and not _NUMBER_RE.match(v):
        # A code like 12E5. Plain decimals never contain E.
        return SCIENTIFIC_CODE
    for rx in _DATE_LIKE_RES:
        if rx.match(v):
            return DATE_LIKE
    return None


def is_number(value: str) -> bool:
    """True for a genuine number that is safe to keep numeric in Excel."""
    v = value.strip()
    return bool(_NUMBER_RE.match(v)) and classify(v) is None


# --------------------------------------------------------------------------
# Reading a CSV without guessing
# --------------------------------------------------------------------------

@dataclass
class Table:
    header: list[str]
    rows: list[list[str]]
    delimiter: str = ","
    encoding: str = "utf-8"
    has_bom: bool = False
    ragged_rows: list[int] = field(default_factory=list)  # 1-based data rows


def read_csv(path: Path) -> Table:
    raw = path.read_bytes()
    has_bom = raw.startswith(b"\xef\xbb\xbf")
    encoding = "utf-8-sig" if has_bom else "utf-8"
    try:
        text = raw.decode(encoding)
    except UnicodeDecodeError:
        text = raw.decode("cp1252")
        encoding = "cp1252"
    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ","
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    all_rows = [row for row in reader if any(cell.strip() for cell in row)]
    if not all_rows:
        return Table(header=[], rows=[], delimiter=delimiter,
                     encoding=encoding, has_bom=has_bom)
    header, rows = all_rows[0], all_rows[1:]
    width = len(header)
    # Rows shorter/longer than the header are padded/truncated to fit, but
    # never silently: their numbers are kept for a structural warning.
    ragged = [i for i, row in enumerate(rows, start=1) if len(row) != width]
    rows = [(row + [""] * width)[:width] for row in rows]
    return Table(header=header, rows=rows, delimiter=delimiter,
                 encoding=encoding, has_bom=has_bom, ragged_rows=ragged)


# --------------------------------------------------------------------------
# Audit
# --------------------------------------------------------------------------

@dataclass
class Finding:
    row: int          # 1-based data row
    column: str
    value: str
    risk: str


@dataclass
class Audit:
    findings: list[Finding] = field(default_factory=list)
    text_columns: set[int] = field(default_factory=set)
    warnings: list[str] = field(default_factory=list)

    @property
    def by_risk(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for f in self.findings:
            counts[f.risk] = counts.get(f.risk, 0) + 1
        return counts


def audit(table: Table) -> Audit:
    """Find every value Excel would corrupt. A column with any at-risk
    value is treated as a code column and stored as text when protected."""
    result = Audit()
    # Structural problems Excel will not warn about either: duplicate or
    # blank headers make columns impossible to tell apart downstream, and
    # ragged rows mean values may have shifted into the wrong column.
    seen: dict[str, int] = {}
    for c, name in enumerate(table.header, start=1):
        key = name.strip().lower()
        if not key:
            result.warnings.append(f"column {c} has a blank header")
        elif key in seen:
            result.warnings.append(
                f"duplicate header {name.strip()!r} "
                f"(columns {seen[key]} and {c})")
        else:
            seen[key] = c
    if table.ragged_rows:
        shown = ", ".join(str(r) for r in table.ragged_rows[:10])
        more = (f" and {len(table.ragged_rows) - 10} more"
                if len(table.ragged_rows) > 10 else "")
        result.warnings.append(
            f"{len(table.ragged_rows)} row(s) do not match the header "
            f"width (data rows {shown}{more}) — values may be shifted")
    for r, row in enumerate(table.rows, start=1):
        for c, value in enumerate(row):
            risk = classify(value)
            if risk:
                result.findings.append(
                    Finding(row=r, column=table.header[c], value=value.strip(),
                            risk=risk))
                result.text_columns.add(c)
    # Columns that mix numbers and text are code columns too: storing the
    # numeric-looking cells as numbers would split one column into two types.
    for c in range(len(table.header)):
        values = [row[c].strip() for row in table.rows if row[c].strip()]
        if values and any(not _NUMBER_RE.match(v) for v in values) \
                and any(_NUMBER_RE.match(v) for v in values):
            result.text_columns.add(c)
    return result


def format_audit(table: Table, result: Audit, source_name: str) -> str:
    lines = [f"ZeroKeep audit — {source_name}",
             f"Rows: {len(table.rows)}  Columns: {len(table.header)}  "
             f"Delimiter: {table.delimiter!r}  Encoding: {table.encoding}"
             + ("  (BOM present)" if table.has_bom else ""), ""]
    if result.warnings:
        lines.append("Structural warnings:")
        lines += [f"  ! {w}" for w in result.warnings]
        lines.append("")
    if not result.findings:
        lines.append("No at-risk values found. Excel should open this file "
                     "without corrupting codes.")
        return "\n".join(lines) + "\n"
    lines.append(f"{len(result.findings)} value(s) Excel would corrupt:")
    for risk, count in sorted(result.by_risk.items()):
        lines.append(f"  {risk}: {count} — {RISK_DESCRIPTIONS[risk]}")
    lines.append("")
    for f in result.findings[:50]:
        lines.append(f"  row {f.row}, column {f.column!r}: {f.value!r} "
                     f"[{f.risk}]")
    if len(result.findings) > 50:
        lines.append(f"  … and {len(result.findings) - 50} more")
    code_cols = [table.header[c] for c in sorted(result.text_columns)]
    if code_cols:
        lines += ["", "Code columns that will be stored as text: "
                  + ", ".join(code_cols)]
    return "\n".join(lines) + "\n"


def audit_to_dict(table: Table, result: Audit, source_name: str,
                  changes: list[str] | None = None) -> dict:
    """Machine-readable audit, so scripts and CI can gate on the details,
    not just the exit code. Same findings as the human report."""
    return {
        "tool": "zerokeep",
        "version": __version__,
        "source": source_name,
        "rows": len(table.rows),
        "columns": table.header,
        "delimiter": table.delimiter,
        "encoding": table.encoding,
        "bom": table.has_bom,
        "at_risk": len(result.findings),
        "warnings": list(result.warnings),
        "by_risk": dict(sorted(result.by_risk.items())),
        "text_columns": [table.header[c]
                         for c in sorted(result.text_columns)],
        "findings": [
            {"row": f.row, "column": f.column, "value": f.value,
             "risk": f.risk, "description": RISK_DESCRIPTIONS[f.risk]}
            for f in result.findings
        ],
        "repairs": list(changes or []),
    }


# --------------------------------------------------------------------------
# Writing an Excel-safe .xlsx with zero dependencies (zipfile + XML)
# --------------------------------------------------------------------------

def _col_letter(index: int) -> str:
    letters = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def write_xlsx(table: Table, text_columns: set[int], out_path: Path,
               audit_result: Audit | None = None, source_name: str = "",
               changes: list[str] | None = None) -> None:
    """Write a minimal valid .xlsx. Code columns are inline strings, so
    Excel can never re-interpret them; genuine numbers stay numeric.
    When an audit is given, a second "ZeroKeep Audit" sheet travels inside
    the workbook, so whoever receives the safe copy can see exactly what
    was protected and why — no separate report file to lose."""
    def cell_xml(r: int, c: int, value: str, force_text: bool,
                 style: int = 0) -> str:
        ref = f"{_col_letter(c)}{r}"
        v = value.strip()
        s_attr = f' s="{style}"' if style else ""
        if v == "":
            return f'<c r="{ref}"{s_attr}/>'
        if not force_text and is_number(v):
            return f'<c r="{ref}"{s_attr}><v>{escape(v)}</v></c>'
        return (f'<c r="{ref}"{s_attr} t="inlineStr"><is>'
                f'<t xml:space="preserve">{escape(value)}</t></is></c>')

    rows_xml = []
    header_cells = "".join(cell_xml(1, c, h, True, style=1)
                           for c, h in enumerate(table.header))
    rows_xml.append(f'<row r="1">{header_cells}</row>')
    for r, row in enumerate(table.rows, start=2):
        cells = "".join(cell_xml(r, c, value, c in text_columns)
                        for c, value in enumerate(row))
        rows_xml.append(f'<row r="{r}">{cells}</row>')

    # Widths sized to the longest value per column (clamped 10..42), so a
    # 13-digit CNIC is readable on open instead of hidden behind ###.
    cols_xml = ""
    for c, header in enumerate(table.header):
        longest = max([len(header)]
                      + [len(row[c].strip()) for row in table.rows])
        width = min(42, max(10, longest + 2))
        cols_xml += (f'<col min="{c + 1}" max="{c + 1}" '
                     f'width="{width}" customWidth="1"/>')
    last_col = _col_letter(len(table.header) - 1) if table.header else "A"
    auto_filter = (f'<autoFilter ref="A1:{last_col}{len(table.rows) + 1}"/>'
                   if table.header and table.rows else "")

    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
        'state="frozen"/></sheetView></sheetViews>'
        f'<cols>{cols_xml}</cols>'
        f'<sheetData>{"".join(rows_xml)}</sheetData>'
        f'{auto_filter}</worksheet>')
    audit_sheet = ""
    if audit_result is not None:
        a_rows: list[tuple[str, str]] = [
            ("ZeroKeep Audit", source_name),
            ("Rows / columns",
             f"{len(table.rows)} / {len(table.header)}"),
            ("Values Excel would have corrupted",
             str(len(audit_result.findings))),
        ]
        for risk, count in sorted(audit_result.by_risk.items()):
            a_rows.append((risk, f"{count} — {RISK_DESCRIPTIONS[risk]}"))
        for w in audit_result.warnings:
            a_rows.append(("warning", w))
        for ch in (changes or []):
            a_rows.append(("repair", ch))
        if audit_result.findings:
            a_rows.append(("", ""))
            a_rows.append(("Row / column", "Value [risk]"))
            for f in audit_result.findings[:200]:
                a_rows.append((f"row {f.row}, {f.column}",
                               f"{f.value} [{f.risk}]"))
            if len(audit_result.findings) > 200:
                a_rows.append(("", f"… and "
                               f"{len(audit_result.findings) - 200} more "
                               "(see the .audit.md report)"))
        a_xml = []
        for r, (label, value) in enumerate(a_rows, start=1):
            style = 1 if r == 1 else 0
            a_xml.append(
                f'<row r="{r}">{cell_xml(r, 0, label, True, style=style)}'
                f'{cell_xml(r, 1, value, True, style=style)}</row>')
        audit_sheet = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/'
            'spreadsheetml/2006/main">'
            '<cols><col min="1" max="1" width="34" customWidth="1"/>'
            '<col min="2" max="2" width="72" customWidth="1"/></cols>'
            f'<sheetData>{"".join(a_xml)}</sheetData></worksheet>')

    sheets_xml = '<sheet name="Data" sheetId="1" r:id="rId1"/>'
    if audit_sheet:
        sheets_xml += '<sheet name="ZeroKeep Audit" sheetId="2" r:id="rId3"/>'
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.'
        'org/officeDocument/2006/relationships"><sheets>'
        f'{sheets_xml}</sheets></workbook>')
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
        '2006/relationships"><Relationship Id="rId1" Type="http://schemas.'
        'openxmlformats.org/officeDocument/2006/relationships/officeDocument"'
        ' Target="xl/workbook.xml"/></Relationships>')
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
        '2006/relationships"><Relationship Id="rId1" Type="http://schemas.'
        'openxmlformats.org/officeDocument/2006/relationships/worksheet"'
        ' Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        + ('<Relationship Id="rId3" Type="http://schemas.openxmlformats.'
           'org/officeDocument/2006/relationships/worksheet" '
           'Target="worksheets/sheet2.xml"/>' if audit_sheet else "")
        + '</Relationships>')
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/'
        'spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" '
        'borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" '
        'applyFont="1"/></cellXfs></styleSheet>')
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
        'content-types"><Default Extension="rels" ContentType="application/'
        'vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType='
        '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
        'worksheet+xml"/>'
        + ('<Override PartName="/xl/worksheets/sheet2.xml" ContentType='
           '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
           'worksheet+xml"/>' if audit_sheet else "")
        + '<Override PartName="/xl/styles.xml" ContentType='
          '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
          'styles+xml"/></Types>')

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet)
        if audit_sheet:
            z.writestr("xl/worksheets/sheet2.xml", audit_sheet)
        z.writestr("xl/styles.xml", styles)


# --------------------------------------------------------------------------
# Opt-in repair of already-stripped values (never silent, always listed)
# --------------------------------------------------------------------------

_PK_MOBILE_STRIPPED = re.compile(r"^3\d{9}$")     # 3001234567 -> 03001234567
_CNIC_STRIPPED = re.compile(r"^\d{12}$")         # 12 digits -> pad to 13


def repair(table: Table) -> list[str]:
    """Restore known stripped patterns in place; return a change list.
    Only two unambiguous patterns, only when the user runs `repair`."""
    changes: list[str] = []
    for r, row in enumerate(table.rows, start=1):
        for c, value in enumerate(row):
            v = value.strip()
            header = table.header[c].lower()
            if _PK_MOBILE_STRIPPED.match(v) and any(
                    k in header for k in ("phone", "mobile", "cell", "contact")):
                row[c] = "0" + v
                changes.append(f"row {r}, column {table.header[c]!r}: "
                               f"{v!r} -> {row[c]!r} (restored leading zero)")
            elif _CNIC_STRIPPED.match(v) and "cnic" in header:
                row[c] = v.zfill(13)
                changes.append(f"row {r}, column {table.header[c]!r}: "
                               f"{v!r} -> {row[c]!r} (padded to 13 digits)")
    return changes


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def _outputs(source: Path, out_dir: Path | None = None) -> tuple[Path, Path]:
    folder = out_dir if out_dir is not None else source.parent
    return (folder / (source.stem + ".safe.xlsx"),
            folder / (source.stem + ".audit.md"))


def forced_text_columns(table: Table, names: list[str]) -> set[int]:
    """Resolve --text-columns names to indexes. Unknown names are an error:
    silently ignoring a typo would leave that column unprotected."""
    indexes: set[int] = set()
    for name in names:
        if name not in table.header:
            raise ValueError(
                f"unknown column {name!r} — columns are: "
                + ", ".join(table.header))
        indexes.add(table.header.index(name))
    return indexes


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="zerokeep",
        description="Stop Excel corrupting your CSV: check for at-risk "
                    "codes and write an Excel-safe copy.")
    parser.add_argument("--version", action="version",
                        version=f"zerokeep {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)
    for name, help_text in [
            ("check", "audit only — report values Excel would corrupt"),
            ("protect", "write an Excel-safe .xlsx copy + audit report"),
            ("repair", "restore stripped 03… mobiles / 13-digit CNICs, "
                       "then protect (changes are listed, never silent)")]:
        p = sub.add_parser(name, help=help_text)
        p.add_argument("csv_files", type=Path, nargs="+", metavar="CSV",
                       help="one or more CSV files (batch: a whole term's "
                            "class lists in one run)")
        p.add_argument("--dry-run", action="store_true",
                       help="preview only, write nothing")
        p.add_argument("--force", action="store_true",
                       help="overwrite existing .safe.xlsx / .audit.md")
        p.add_argument("--json", action="store_true",
                       help="print the audit as JSON (for scripts/CI)")
        p.add_argument("--text-columns", default="",
                       help="comma-separated columns to always store as "
                            "text, even if no value looks at-risk yet "
                            "(e.g. --text-columns roll_no,account_no)")
        p.add_argument("--out-dir", type=Path, default=None,
                       help="write .safe.xlsx/.audit.md here instead of "
                            "next to the CSV")
    args = parser.parse_args(argv)
    codes: list[int] = []
    payloads: list[dict] = []
    batch_json = args.json and len(args.csv_files) > 1
    for source in args.csv_files:
        # Batch: one bad file never stops the rest — an office protecting
        # twenty class lists should not lose nineteen to one typo.
        code, payload = _run_one(args, source, batch_json)
        codes.append(code)
        if payload is not None:
            payloads.append(payload)
    if batch_json:
        print(json.dumps(payloads, indent=2, ensure_ascii=False))
    if 2 in codes:
        return 2
    return 1 if 1 in codes else 0


def _run_one(args, source: Path, batch_json: bool) -> tuple[int, dict | None]:

        if not source.is_file():
            print(f"zerokeep: file not found: {source}", file=sys.stderr)
            return 2, None
        table = read_csv(source)
        if not table.header:
            print("zerokeep: file is empty or has no header row", file=sys.stderr)
            return 2, None

        changes: list[str] = []
        if args.command == "repair":
            changes = repair(table)

        result = audit(table)
        if args.text_columns.strip():
            try:
                result.text_columns |= forced_text_columns(
                    table, [n.strip() for n in args.text_columns.split(",")
                            if n.strip()])
            except ValueError as exc:
                print(f"zerokeep: {exc}", file=sys.stderr)
                return 2, None
        report = format_audit(table, result, source.name)
        if changes:
            report += "\nRepairs applied (opt-in):\n" + "".join(
                f"  {c}\n" for c in changes)
        payload = audit_to_dict(table, result, source.name, changes)
        if batch_json:
            pass  # collected by main(); stdout gets one JSON array
        elif args.json:
            print(json.dumps(payload, indent=2, ensure_ascii=False))
        else:
            print(report, end="")

        if args.command == "check":
            # Exit 1 when corruption would happen, so scripts can gate on it.
            return (1 if result.findings else 0), payload
        if args.dry_run:
            xlsx_path, audit_path = _outputs(source, args.out_dir)
            if not args.json:  # keep stdout parseable JSON
                print(f"[dry-run] would write {xlsx_path.name} and "
                      f"{audit_path.name}; original untouched.")
            return 0, payload

        xlsx_path, audit_path = _outputs(source, args.out_dir)
        for out in (xlsx_path, audit_path):
            if out.exists() and not args.force:
                print(f"zerokeep: {out.name} already exists — use --force to "
                      "overwrite. Nothing written.", file=sys.stderr)
                return 2, None
        if args.out_dir is not None:
            args.out_dir.mkdir(parents=True, exist_ok=True)
        write_xlsx(table, result.text_columns, xlsx_path,
                   audit_result=result, source_name=source.name,
                   changes=changes)
        audit_path.write_text(
            "# " + report.replace("\n", "\n", 1), encoding="utf-8")
        if not args.json:
            print(f"Wrote {xlsx_path.name} (Excel-safe copy) and "
                  f"{audit_path.name}. Original {source.name} untouched.")
        return 0, payload


if __name__ == "__main__":
    raise SystemExit(main())
