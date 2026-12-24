"""Generate the fictional sample PDF used by pdf_table_to_excel.py.

Writes sample_data/sample_report.pdf (3 pages, one table per page):
monthly sales, inventory status, and supplier orders for an invented
company. All names and numbers are made up; totals are computed here
so the PDF is internally consistent.

This script is only for regenerating the sample data. It needs
reportlab, which the extractor itself does not use.

Usage:
    python tools/make_sample_pdf.py
"""

from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

OUT_PATH = Path(__file__).resolve().parent.parent / "sample_data" / "sample_report.pdf"
COMPANY = "Northwind Trading Co. (fictional sample data)"


def money(value: float) -> str:
    """USD amount with thousands separators; negatives accounting-style.

    ``money(1234.5)`` -> ``$1,234.50``; ``money(-300)`` -> ``($300.00)``,
    the format real statements use and the extractor must parse back.
    """
    if value < 0:
        return f"(${abs(value):,.2f})"
    return f"${value:,.2f}"


def qty(value: int) -> str:
    """Integer quantity with thousands separators; negatives in parentheses."""
    if value < 0:
        return f"({abs(value):,})"
    return f"{value:,}"


def sales_table() -> list[list[str]]:
    rows = [
        ("Jan", "North", "Widgets", 120, 25.00),
        ("Jan", "South", "Widgets", 95, 25.00),
        ("Feb", "North", "Gadgets", 80, 49.50),
        ("Feb", "South", "Gadgets", 64, 49.50),
        ("Mar", "North", "Widgets", 150, 25.00),
        ("Mar", "East", "Gadgets", 72, 49.50),
        ("Apr", "East", "Widgets", 110, 25.00),
        ("Apr", "West", "Gadgets", 58, 49.50),
        ("May", "West", "Widgets", 135, 25.00),
        ("May", "North", "Gadgets", 90, 49.50),
        ("Jun", "South", "Widgets", 140, 25.00),
        ("Jun", "East", "Gadgets", 85, 49.50),
        # Returns are reported as negative units/revenue in parentheses,
        # as on a real sales statement.
        ("Jun", "South", "Widgets (returns)", -12, 25.00),
    ]
    table = [["Month", "Region", "Product Category", "Units Sold",
              "Unit Price (USD)", "Revenue (USD)"]]
    for month, region, category, units, price in rows:
        table.append([month, region, category, qty(units),
                      money(price), money(units * price)])
    table.append(["Total", "", "", qty(sum(r[3] for r in rows)), "",
                  money(sum(r[3] * r[4] for r in rows))])
    return table


def inventory_table() -> list[list[str]]:
    rows = [
        ("WDG-001", "Standard Widget", "North", 450, 100, 12.50),
        ("WDG-002", "Deluxe Widget", "North", 180, 80, 18.75),
        ("GDT-001", "Mini Gadget", "South", 320, 120, 22.00),
        ("GDT-002", "Pro Gadget", "East", 95, 60, 35.40),
        ("ACC-001", "Carry Case", "West", 600, 200, 4.25),
        ("ACC-002", "Charging Cable", "South", 850, 300, 3.80),
        ("WDG-003", "Compact Widget", "East", 210, 90, 9.90),
        ("GDT-003", "Smart Gadget", "West", 140, 50, 41.20),
        ("ACC-003", "Travel Adapter", "North", 275, 100, 6.60),
        ("ACC-004", "Storage Box", "South", 500, 150, 2.40),
    ]
    table = [["SKU", "Product", "Warehouse", "Stock on Hand",
              "Reorder Level", "Unit Cost (USD)", "Stock Value (USD)"]]
    for sku, product, warehouse, stock, reorder, cost in rows:
        table.append([sku, product, warehouse, f"{stock:,}", f"{reorder:,}",
                      money(cost), money(stock * cost)])
    table.append(["Total", "", "", f"{sum(r[3] for r in rows):,}", "", "",
                  money(sum(r[3] * r[5] for r in rows))])
    return table


def orders_table() -> list[list[str]]:
    # Discount is a percent string ("5.0%"), another format the extractor
    # converts to a real Excel percentage.
    rows = [
        ("ORD-1001", "Acme Supply Co.", "2025-01-15", 240, 3120.00, "5.0%", "Delivered"),
        ("ORD-1002", "Bright Parts Ltd.", "2025-02-03", 150, 2475.50, "0.0%", "Delivered"),
        ("ORD-1003", "Acme Supply Co.", "2025-03-10", 320, 4800.00, "7.5%", "Delivered"),
        ("ORD-1004", "Northgate Wholesale", "2025-04-08", 90, 1935.25, "2.5%", "Shipped"),
        ("ORD-1005", "Bright Parts Ltd.", "2025-05-12", 210, 3150.00, "5.0%", "Shipped"),
        ("ORD-1006", "Pioneer Components", "2025-05-28", 175, 2625.75, "10.0%", "Pending"),
        ("ORD-1007", "Northgate Wholesale", "2025-06-05", 260, 3900.00, "12.5%", "Pending"),
        ("ORD-1008", "Pioneer Components", "2025-06-20", 130, 1820.00, "0.0%", "Pending"),
    ]
    table = [["Order ID", "Supplier", "Order Date", "Items",
              "Total (USD)", "Discount", "Status"]]
    for order_id, supplier, date, items, total, discount, status in rows:
        table.append([order_id, supplier, date, qty(items),
                      money(total), discount, status])
    return table


def styled_table(data: list[list[str]], col_widths: list[float],
                 numeric_cols: list[int]) -> Table:
    table = Table(data, colWidths=col_widths, repeatRows=1)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B4C6E7")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]
    for col in numeric_cols:
        style.append(("ALIGN", (col, 1), (col, -1), "RIGHT"))
    if data[-1][0] == "Total":
        style.append(("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"))
    table.setStyle(TableStyle(style))
    return table


def footer(canvas, doc) -> None:
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.grey)
    canvas.drawString(15 * mm, 10 * mm, COMPANY)
    canvas.drawRightString(landscape(A4)[0] - 15 * mm, 10 * mm,
                           f"Page {doc.page}")
    canvas.restoreState()


def main() -> None:
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(str(OUT_PATH), pagesize=landscape(A4),
                            leftMargin=15 * mm, rightMargin=15 * mm,
                            topMargin=15 * mm, bottomMargin=15 * mm,
                            title="Sample Report (fictional)",
                            author="Portfolio sample generator")
    story = []
    pages = [
        ("Monthly Sales Report — Jan to Jun 2025", sales_table(),
         [30 * mm, 35 * mm, 50 * mm, 35 * mm, 45 * mm, 45 * mm], [3, 4, 5]),
        ("Inventory Status — 30 Jun 2025", inventory_table(),
         [30 * mm, 50 * mm, 35 * mm, 38 * mm, 38 * mm, 42 * mm, 45 * mm],
         [3, 4, 5, 6]),
        ("Supplier Orders — Jan to Jun 2025", orders_table(),
         [32 * mm, 55 * mm, 35 * mm, 25 * mm, 38 * mm, 28 * mm, 32 * mm],
         [3, 4, 5]),
    ]
    for i, (title, data, widths, numeric_cols) in enumerate(pages):
        if i:
            story.append(PageBreak())
        story.append(Paragraph(title, styles["Title"]))
        story.append(Paragraph(COMPANY, styles["Normal"]))
        story.append(Spacer(1, 6 * mm))
        story.append(styled_table(data, widths, numeric_cols))
    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    print(f"Wrote {OUT_PATH}")


if __name__ == "__main__":
    main()
