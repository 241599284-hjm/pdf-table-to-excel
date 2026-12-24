"""Tests for pdf_table_to_excel: number parsing, table cleaning, extraction.

Extraction tests use the bundled sample PDF read-only plus small PDFs
generated in tmp_path; sample_data is never modified.
"""

from pathlib import Path

import pytest
from openpyxl import load_workbook

import pdf_table_to_excel as tool

SAMPLE_PDF = Path(__file__).resolve().parent.parent / "sample_data" / "sample_report.pdf"

# Minimal one-page text-only PDF (no table): same hand-written shape the
# desktop tool uses for its sample invoice.
TEXT_ONLY_PDF = (
    b"%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n"
    b"2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n"
    b"3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]"
    b"/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>endobj\n"
    b"4 0 obj<</Length 58>>stream\nBT /F1 18 Tf 72 720 Td "
    b"(Sample invoice - fictional) Tj ET\nendstream endobj\n"
    b"5 0 obj<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>endobj\n"
    b"trailer<</Root 1 0 R>>\n%%EOF\n"
)


# ------------------------------------------------------------ parse_number

@pytest.mark.parametrize("text, value, fmt", [
    ("1,234", 1234, "#,##0"),                    # thousands separator
    ("$1,234.50", 1234.50, '"$"#,##0.00'),       # currency
    ("12.5%", 0.125, "0.00%"),                   # percent
    ("(1,234)", -1234, "#,##0"),                 # accounting negative
    ("($300.00)", -300.00, '"$"#,##0.00'),       # accounting negative money
    ("49.50", 49.50, "#,##0.00"),                # plain decimal
    ("0", 0, "#,##0"),
])
def test_parse_number_formats(text, value, fmt):
    assert tool.parse_number(text) == (value, fmt)


@pytest.mark.parametrize("text", [
    "00123",          # leading-zero code must stay text
    "ORD-1001",       # identifier
    "2025-01-15",     # date stays text
    "Delivered",
    "",
    "1,23,4",         # malformed grouping
])
def test_parse_number_leaves_non_numbers_as_text(text):
    assert tool.parse_number(text) == (None, None)


# -------------------------------------------------------------- clean_table

def test_clean_table_drops_empty_rows_columns_and_title():
    raw = [
        ["Monthly Sales", None, None, None],          # merged title row
        ["Month", "Units", "", "Revenue"],
        ["Jan", " 120 ", "", "$3,000.00"],
        [None, None, None, None],                     # empty row
        ["Month", "Units", "", "Revenue"],            # repeated header
        ["Feb", "80", "", "$3,960.00"],
    ]
    assert tool.clean_table(raw) == [
        ["Month", "Units", "Revenue"],
        ["Jan", "120", "$3,000.00"],
        ["Feb", "80", "$3,960.00"],
    ]


def test_clean_table_makes_blank_and_duplicate_headers_unique():
    raw = [["Name", "", "Name"], ["a", "1", "2"]]
    assert tool.clean_table(raw)[0] == ["Name", "Column 2", "Name (2)"]


def test_clean_table_empty_input():
    assert tool.clean_table([]) == []
    assert tool.clean_table([[None, ""], ["", None]]) == []


def test_clean_cell_collapses_whitespace():
    assert tool.clean_cell("  a\n b\t c ") == "a b c"
    assert tool.clean_cell(None) == ""


# --------------------------------------------------------------- extraction

def test_extract_bundled_sample_pdf():
    page_count, tables = tool.extract_tables(SAMPLE_PDF)
    assert page_count == 3
    assert [(page, num, len(rows) - 1, len(rows[0]))
            for page, num, rows in tables] == [
        (1, 1, 14, 6),   # monthly sales incl. returns + Total row
        (2, 1, 11, 7),   # inventory incl. Total row
        (3, 1, 8, 7),    # supplier orders incl. Discount column
    ]
    sales = tables[0][2]
    assert sales[0] == ["Month", "Region", "Product Category", "Units Sold",
                        "Unit Price (USD)", "Revenue (USD)"]
    assert ["Jun", "South", "Widgets (returns)", "(12)", "$25.00",
            "($300.00)"] in sales
    assert sales[-1][0] == "Total" and sales[-1][3] == "1,187"
    assert sales[-1][5] == "$40,675.50"


def test_main_writes_workbook_with_real_numbers(tmp_path, capsys):
    out = tmp_path / "out.xlsx"
    assert tool.main([str(SAMPLE_PDF), str(out)]) == 0
    printed = capsys.readouterr().out
    assert "Tables extracted: 3" in printed
    assert "Data rows extracted: 33" in printed

    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "Page1_Table1", "Page2_Table1",
                             "Page3_Table1"]
    sales = wb["Page1_Table1"]
    # Returns row is second-to-last: negative numbers, not text.
    returns = [c.value for c in sales[sales.max_row - 1]]
    assert returns[3] == -12 and returns[5] == -300
    total = [c.value for c in sales[sales.max_row]]
    assert total[3] == 1187 and total[5] == 40675.50
    orders = wb["Page3_Table1"]
    assert orders["F2"].value == 0.05          # 5.0% -> 0.05
    assert orders["F2"].number_format == "0.00%"
    assert orders["E2"].value == 3120           # $3,120.00 -> number


def test_no_table_pdf_reports_ocr_limitation(tmp_path):
    pdf = tmp_path / "text_only.pdf"
    pdf.write_bytes(TEXT_ONLY_PDF)
    page_count, tables = tool.extract_tables(pdf)
    assert page_count == 1 and tables == []

    with pytest.raises(RuntimeError, match="OCR"):
        tool.main([str(pdf), str(tmp_path / "out.xlsx")])
    assert not (tmp_path / "out.xlsx").exists()  # no empty workbook


def test_missing_input_file_raises(tmp_path):
    with pytest.raises(FileNotFoundError, match="not found"):
        tool.main([str(tmp_path / "missing.pdf"), str(tmp_path / "out.xlsx")])


def test_corrupt_pdf_raises_runtime_error(tmp_path):
    pdf = tmp_path / "corrupt.pdf"
    pdf.write_bytes(b"this is not a pdf at all")
    with pytest.raises(RuntimeError, match="Could not read"):
        tool.main([str(pdf), str(tmp_path / "out.xlsx")])
