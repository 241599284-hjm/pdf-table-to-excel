"""Extract tables from a PDF into a formatted Excel workbook.

What it does
------------
- Finds tables on every page of a text-based PDF with pdfplumber
  (ruled/bordered tables first, then a text-position fallback)
- Cleans common extraction problems: empty rows/columns, stray
  whitespace and line breaks inside cells, a merged title row above
  the header, blank or duplicate header cells, and header rows
  repeated in the middle of a table
- Converts numeric-looking cells (``1,234``, ``$1,234.50``, ``12.5%``,
  ``(1,234)`` for negatives) into real Excel numbers so they can be
  summed and sorted; codes with leading zeros stay as text
- Writes one sheet per table (``Page1_Table1``, ``Page2_Table1``, ...)
  plus a ``Summary`` sheet, with styled headers, frozen header row,
  filters, borders, and auto-sized columns

Note: scanned/image-only PDFs contain no extractable text or table
structure and need OCR first; this tool reports that instead of
producing an empty workbook.

Usage
-----
    python pdf_table_to_excel.py [input.pdf] [output.xlsx]

Defaults: sample_data/sample_report.pdf -> output/sample_report_tables.xlsx
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def _app_dir() -> Path:
    """Folder the program lives in (the .exe folder when frozen)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_dir() -> Path:
    """Folder holding bundled files (PyInstaller one-file extraction dir)."""
    return Path(getattr(sys, "_MEIPASS", _app_dir()))


__version__ = "0.1.0"

BASE_DIR = _app_dir()
SAMPLE_NAME = "sample_report.pdf"

# Silent by default; `main --verbose` enables diagnostic logging to stderr.
# The normal run summary is printed to stdout either way.
logger = logging.getLogger(__name__)
logger.addHandler(logging.NullHandler())

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TOTAL_FONT = Font(bold=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)


def default_input() -> Path:
    """Find the default PDF: next to the program first, then bundled sample.

    Any PDF in a ``sample_data`` folder next to the program wins over the
    bundled sample (``sample_report.pdf`` first if several are present),
    so users of the .exe can drop in their own file and double-click.
    If no PDF exists anywhere (e.g. the .exe was moved on its own), ask
    the user to type or paste a path instead of crashing.
    """
    for folder in (BASE_DIR / "sample_data", _resource_dir() / "sample_data"):
        if not folder.is_dir():
            continue
        preferred = folder / SAMPLE_NAME
        if preferred.exists():
            return preferred
        pdfs = sorted(folder.glob("*.pdf"))
        if pdfs:
            return pdfs[0]
    entered = input("Input PDF not found. Enter the path to your "
                    "PDF file: ").strip().strip('"')
    return Path(entered)


def pause_if_double_clicked() -> None:
    """Keep the console open when run by double-clicking the .exe."""
    if getattr(sys, "frozen", False) and len(sys.argv) == 1:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass


def clean_cell(value: object) -> str:
    """Normalize one extracted cell to a single-line trimmed string."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def clean_table(raw: list[list[str | None]]) -> list[list[str]]:
    """Clean one raw extracted table into rows of strings.

    Drops fully empty rows and columns, pads short rows, removes a
    merged title row sitting above the header, gives blank/duplicate
    header cells usable unique names, and drops header rows repeated
    in the body (common when a table breaks across pages).
    """
    rows = [[clean_cell(cell) for cell in row] for row in raw]
    rows = [row for row in rows if any(row)]
    if not rows:
        return []

    width = max(len(row) for row in rows)
    rows = [row + [""] * (width - len(row)) for row in rows]

    # Drop columns that are empty in every row.
    keep = [i for i in range(width) if any(row[i] for row in rows)]
    rows = [[row[i] for i in keep] for row in rows]

    # A first row with a single filled cell above a fuller row is a
    # merged title, not the header.
    if len(rows) >= 2:
        filled = [cell for cell in rows[0] if cell]
        if len(filled) == 1 and sum(1 for cell in rows[1] if cell) >= 2:
            rows = rows[1:]

    # Make header names non-blank and unique.
    header, seen = [], {}
    for i, name in enumerate(rows[0], start=1):
        name = name or f"Column {i}"
        if name in seen:
            seen[name] += 1
            name = f"{name} ({seen[name]})"
        else:
            seen[name] = 1
        header.append(name)
    rows[0] = header

    # Drop body rows that just repeat the header.
    body = [row for row in rows[1:] if row != header]
    return [header] + body


_NUMBER_RE = re.compile(
    r"^(?P<neg>\()?\s*(?P<currency>[$€£])?\s*"
    r"(?P<digits>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"\s*(?P<percent>%)?\s*(?(neg)\))$"
)


def parse_number(text: str) -> tuple[float | int | None, str | None]:
    """Return (value, Excel number format) if text is a number, else (None, None).

    Handles thousands separators, a leading currency symbol, a trailing
    percent sign, and accounting-style ``(1,234)`` negatives. Plain
    codes with a leading zero (e.g. ``00123``) stay text so the zero
    is not lost.
    """
    match = _NUMBER_RE.match(text)
    if not match:
        return None, None
    digits = match.group("digits").replace(",", "")
    if re.fullmatch(r"0\d+", digits):
        return None, None
    value = float(digits)
    if match.group("neg"):
        value = -value
    if match.group("percent"):
        return value / 100, "0.00%"
    if match.group("currency"):
        return value, '"$"#,##0.00'
    if "." in digits:
        return value, "#,##0.00"
    return int(value), "#,##0"


def extract_tables(pdf_path: Path) -> tuple[int, list[tuple[int, int, list[list[str]]]]]:
    """Return (page count, [(page number, table number, cleaned rows), ...]).

    Only results with at least a header row plus one data row and at
    least two columns count as tables. Raises whatever pdfplumber
    raises for a missing or unreadable file (e.g. FileNotFoundError).
    """
    tables: list[tuple[int, int, list[list[str]]]] = []
    with pdfplumber.open(pdf_path) as pdf:
        page_count = len(pdf.pages)
        for page_number, page in enumerate(pdf.pages, start=1):
            found = page.extract_tables() or []
            if not found:
                # No ruled lines: fall back to text positioning, and
                # only keep results that still look like a table.
                found = page.extract_tables({
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                }) or []
            table_number = 0
            for raw in found:
                rows = clean_table(raw)
                if len(rows) >= 2 and len(rows[0]) >= 2:
                    table_number += 1
                    tables.append((page_number, table_number, rows))
    return page_count, tables


def write_workbook(pdf_path: Path, page_count: int,
                   tables: list[tuple[int, int, list[list[str]]]],
                   out_path: Path) -> list[dict[str, int | str]]:
    """Write the Summary sheet plus one formatted sheet per table.

    Returns one dict per sheet with its name, source page, data-row
    count and column count (the same numbers shown on Summary).
    """
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"

    sheet_info: list[dict[str, int | str]] = []
    for page_number, table_number, rows in tables:
        sheet_name = f"Page{page_number}_Table{table_number}"
        ws = wb.create_sheet(sheet_name)
        header, body = rows[0], rows[1:]

        for col_idx, name in enumerate(header, start=1):
            cell = ws.cell(row=1, column=col_idx, value=name)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)
            cell.border = THIN_BORDER

        for row_idx, row in enumerate(body, start=2):
            is_total = bool(row) and row[0].strip().lower().startswith("total")
            for col_idx, text in enumerate(row, start=1):
                value, number_format = parse_number(text) if text else (None, None)
                cell = ws.cell(row=row_idx, column=col_idx,
                               value=value if value is not None else (text or None))
                cell.border = THIN_BORDER
                if number_format:
                    cell.number_format = number_format
                    cell.alignment = Alignment(horizontal="right")
                if is_total:
                    cell.font = TOTAL_FONT

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col_idx in range(1, len(header) + 1):
            width = max(len(str(ws.cell(row=r, column=col_idx).value or ""))
                        for r in range(1, len(rows) + 1)) + 2
            ws.column_dimensions[get_column_letter(col_idx)].width = \
                max(10, min(width, 45))

        sheet_info.append({
            "sheet": sheet_name,
            "page": page_number,
            "rows": len(body),
            "columns": len(header),
        })

    summary_rows = [
        ("Source PDF", pdf_path.name),
        ("Pages in PDF", page_count),
        ("Tables extracted", len(tables)),
        ("", ""),
        ("Sheet", "Source page / data rows / columns"),
    ] + [
        (info["sheet"],
         f"page {info['page']} / {info['rows']} rows / {info['columns']} columns")
        for info in sheet_info
    ]
    for row_idx, (label, value) in enumerate(summary_rows, start=1):
        summary.cell(row=row_idx, column=1, value=label)
        summary.cell(row=row_idx, column=2, value=value)
    for cell in summary[1]:
        cell.font = TOTAL_FONT
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 48

    wb.save(out_path)
    return sheet_info


def main(argv: list[str] | None = None) -> int:
    """CLI entry point. Returns 0 on success; raises on bad input/no tables.

    The __main__ wrapper below turns those exceptions into a printed
    error plus exit code 1, which keeps the double-clicked .exe console
    readable while letting tests call main() directly.
    """
    parser = argparse.ArgumentParser(
        description="Extract tables from a PDF into a formatted Excel workbook.")
    parser.add_argument("input", nargs="?", help="input PDF "
                        "(default: sample_data/sample_report.pdf)")
    parser.add_argument("output", nargs="?", help="output .xlsx "
                        "(default: output/<pdf name>_tables.xlsx)")
    parser.add_argument("--version", action="version",
                        version=f"pdf_table_to_excel {__version__}")
    parser.add_argument("--verbose", action="store_true",
                        help="also emit diagnostic logging to stderr")
    args = parser.parse_args(argv)
    if args.verbose:
        logging.basicConfig(level=logging.DEBUG,
                            format="%(levelname)s %(name)s: %(message)s")

    in_path = Path(args.input) if args.input else default_input()
    if not in_path.exists():
        raise FileNotFoundError(f"Input PDF not found: {in_path}")
    out_path = Path(args.output) if args.output else \
        BASE_DIR / "output" / f"{in_path.stem}_tables.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        page_count, tables = extract_tables(in_path)
    except Exception as exc:
        raise RuntimeError(
            f"Could not read '{in_path.name}'. It may be corrupt, "
            f"password-protected, or not a real PDF. ({exc})") from exc

    if not tables:
        raise RuntimeError(
            f"No tables found in '{in_path.name}' ({page_count} page(s)). "
            "This tool works on text-based PDFs with real table structure. "
            "Scanned or image-only PDFs need OCR first, which is outside "
            "this tool's scope.")

    sheet_info = write_workbook(in_path, page_count, tables, out_path)
    total_rows = sum(info["rows"] for info in sheet_info)

    def display(path: Path) -> Path:
        try:
            return path.resolve().relative_to(Path.cwd())
        except ValueError:
            return path

    logger.debug("extracted %d table(s), %d data row(s) from %s",
                 len(tables), total_rows, in_path)
    print(f"Input : {display(in_path)} ({page_count} pages)")
    print(f"Output: {display(out_path)}")
    print(f"Tables extracted: {len(tables)} "
          f"({', '.join(str(info['sheet']) for info in sheet_info)})")
    print(f"Data rows extracted: {total_rows}")
    return 0


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:  # keep the error visible on double-click
        print(f"\nError: {exc}")
        pause_if_double_clicked()
        raise SystemExit(1)
    pause_if_double_clicked()
