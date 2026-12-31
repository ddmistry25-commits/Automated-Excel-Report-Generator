"""
create_report.py
----------------
Builds the final Excel report with OpenPyXL: 5 sheets, 4 charts, and formatting.

Words you will see:
    Workbook  = the whole Excel file
    Worksheet = one sheet (tab) inside the file
    Cell      = one box, e.g. "A1" (column A, row 1)
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter

# ---------- Styles (decided once, used everywhere) ----------
HEADER_FONT = Font(bold=True, color="FFFFFF")                 # white bold text
HEADER_FILL = PatternFill("solid", start_color="1F4E78")      # dark blue background
TITLE_FONT = Font(bold=True, size=16, color="1F4E78")
SUBTITLE_FONT = Font(italic=True, size=10, color="666666")
STRIPE_FILL = PatternFill("solid", start_color="EAF1FB")      # light blue for every other row
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# Number formats (how Excel shows the number; the real value does not change)
MONEY = '"₹"#,##0.00'      # 12345.5 -> ₹12,345.50
WHOLE = "#,##0"            # 12345   -> 12,345
PERCENT = "0.0%"           # 0.256   -> 25.6%
DATE = "DD-MMM-YYYY"       # 2024-03-05 -> 05-Mar-2024
AXIS_MONEY = '"₹"#,##0'    # shorter format for chart axes (no paise)


def write_title(ws, title, subtitle):
    """Big title in A1 and a small grey line under it in A2."""
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = subtitle
    ws["A2"].font = SUBTITLE_FONT


def write_table(ws, df, start_row, start_col, formats=None):
    """
    Write a pandas table onto the sheet, starting at (start_row, start_col).
    formats = {"Column Name": MONEY, ...} tells which number format each column gets.
    Returns the last row number used (handy for charts).
    """
    if formats is None:
        formats = {}

    # 1. Header row
    for i, column_name in enumerate(df.columns):
        cell = ws.cell(row=start_row, column=start_col + i, value=column_name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # 2. Data rows
    row_number = start_row
    for row_values in df.itertuples(index=False):      # one row at a time
        row_number += 1
        for i, value in enumerate(row_values):
            column_name = df.columns[i]
            cell = ws.cell(row=row_number, column=start_col + i, value=value)
            cell.border = BORDER
            if column_name in formats:
                cell.number_format = formats[column_name]
            # Colour every other row, so long tables are easier to read
            if (row_number - start_row) % 2 == 0:
                cell.fill = STRIPE_FILL
    return row_number


def set_column_widths(ws, widths):
    """widths = {"A": 15, "B": 20, ...}"""
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width


def auto_column_widths(ws):
    """Make each column wide enough for its longest value."""
    for column_cells in ws.columns:
        longest = 0
        for cell in column_cells:
            if cell.value is not None and cell.row > 2:   # skip title rows
                longest = max(longest, len(str(cell.value)))
        letter = get_column_letter(column_cells[0].column)
        ws.column_dimensions[letter].width = min(longest + 6, 40)   # +6 leaves room for the filter arrow


# ---------------- The 5 sheets ----------------

def sheet_kpi_summary(wb, kpis):
    ws = wb.active                       # the first sheet already exists
    ws.title = "KPI Summary"
    write_title(ws, "Sales Report - KPI Summary", "Key numbers for the whole year")

    formats_by_kpi = {
        "Total Sales": MONEY,
        "Average Order Value": MONEY,
        "Total Orders": WHOLE,
        "Total Quantity Sold": WHOLE,
        "Unique Customers": WHOLE,
    }
    last_row = write_table(ws, kpis, start_row=4, start_col=1)
    # Each KPI row needs its own format, so we set them one by one
    for row in range(5, last_row + 1):
        kpi_name = ws.cell(row=row, column=1).value
        value_cell = ws.cell(row=row, column=2)
        value_cell.font = Font(bold=True, size=12)
        value_cell.alignment = Alignment(horizontal="right")
        if kpi_name in formats_by_kpi:
            value_cell.number_format = formats_by_kpi[kpi_name]
        ws.row_dimensions[row].height = 22

    set_column_widths(ws, {"A": 26, "B": 24})
    ws.freeze_panes = "A5"               # keep the header row visible when scrolling


def sheet_cleaned_data(wb, df):
    ws = wb.create_sheet("Cleaned Data")
    formats = {"Order Date": DATE, "Quantity": WHOLE, "Price": MONEY, "Total Sales": MONEY}
    # Write the table from row 1 so the header is the very top row
    last_row = write_table(ws, df, start_row=1, start_col=1, formats=formats)
    auto_column_widths(ws)
    set_column_widths(ws, {"B": 15})
    ws.freeze_panes = "A2"                                    # freeze the header row
    ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{last_row}"   # filter arrows


def sheet_trend_and_top(wb, monthly, top_products):
    ws = wb.create_sheet("Monthly Trend & Top 10")
    write_title(ws, "Monthly Sales Trend & Top 10 Products", "Sales per month and best-selling products")

    # Table 1: Monthly trend in columns A-C
    month_last = write_table(ws, monthly, start_row=4, start_col=1,
                             formats={"Orders": WHOLE, "Total Sales": MONEY})
    # Table 2: Top 10 products in columns E-G
    top_last = write_table(ws, top_products, start_row=4, start_col=5,
                           formats={"Quantity Sold": WHOLE, "Total Sales": MONEY})
    set_column_widths(ws, {"A": 12, "B": 10, "C": 18, "D": 4, "E": 22, "F": 15, "G": 18})
    ws.freeze_panes = "A5"

    # Chart 1: LINE chart for monthly trend
    line = LineChart()
    line.title = "Monthly Sales Trend"
    line.height, line.width = 8, 18
    data = Reference(ws, min_col=3, min_row=4, max_row=month_last)     # Total Sales (with header)
    labels = Reference(ws, min_col=1, min_row=5, max_row=month_last)   # Month names
    line.add_data(data, titles_from_data=True)
    line.set_categories(labels)
    line.series[0].marker.symbol = "circle"
    line.series[0].smooth = False   # straight lines between months
    line.y_axis.numFmt = AXIS_MONEY
    line.legend = None
    line.y_axis.delete = False      # make sure both axes are visible
    line.x_axis.delete = False
    line.varyColors = False         # one colour for the whole line
    ws.add_chart(line, "I4")

    # Chart 2: BAR chart for top 10 products
    bar = BarChart()
    bar.type = "bar"                # "bar" = horizontal bars (easier to read long names)
    bar.title = "Top 10 Products by Sales"
    bar.height, bar.width = 9, 18
    data = Reference(ws, min_col=7, min_row=4, max_row=top_last)
    labels = Reference(ws, min_col=5, min_row=5, max_row=top_last)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(labels)
    bar.x_axis.scaling.orientation = "maxMin"   # biggest product at the top
    bar.y_axis.crosses = "max"                  # keep the number axis at the bottom
    bar.y_axis.numFmt = AXIS_MONEY
    bar.legend = None
    bar.y_axis.delete = False
    bar.x_axis.delete = False
    bar.varyColors = False          # all bars the same colour
    ws.add_chart(bar, "I22")


def sheet_region_category(wb, region, category):
    ws = wb.create_sheet("Region & Category")
    write_title(ws, "Sales by Region & Category", "Where and what we sell the most")

    formats = {"Orders": WHOLE, "Total Sales": MONEY, "Share %": PERCENT}
    region_last = write_table(ws, region, start_row=4, start_col=1, formats=formats)
    category_last = write_table(ws, category, start_row=4, start_col=6, formats=formats)
    set_column_widths(ws, {"A": 14, "B": 10, "C": 18, "D": 10, "E": 4,
                           "F": 18, "G": 10, "H": 18, "I": 10})
    ws.freeze_panes = "A5"

    # Chart 3: PIE chart for category sales
    pie = PieChart()
    pie.title = "Sales Share by Category"
    pie.height, pie.width = 9, 15
    data = Reference(ws, min_col=8, min_row=4, max_row=category_last)
    labels = Reference(ws, min_col=6, min_row=5, max_row=category_last)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True           # show only "25%" on each slice
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLegendKey = False
    ws.add_chart(pie, "A14")

    # Chart 4: BAR chart for region sales
    bar = BarChart()
    bar.type = "col"                # "col" = vertical bars
    bar.title = "Sales by Region"
    bar.y_axis.numFmt = AXIS_MONEY
    bar.height, bar.width = 9, 15
    data = Reference(ws, min_col=3, min_row=4, max_row=region_last)
    labels = Reference(ws, min_col=1, min_row=5, max_row=region_last)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(labels)
    bar.legend = None
    bar.y_axis.delete = False
    bar.x_axis.delete = False
    bar.varyColors = False
    ws.add_chart(bar, "G14")


def sheet_cleaning_log(wb, log_df):
    ws = wb.create_sheet("Data Cleaning Log")
    write_title(ws, "Data Cleaning Log", "Every fix made to the raw data, with counts")
    last_row = write_table(ws, log_df, start_row=4, start_col=1, formats={"Count": WHOLE})
    # Make the Start and End rows bold so they stand out
    for row in range(5, last_row + 1):
        if ws.cell(row=row, column=1).value in ("Start", "End"):
            for col in range(1, 4):
                ws.cell(row=row, column=col).font = Font(bold=True)
    set_column_widths(ws, {"A": 18, "B": 55, "C": 10})
    ws.freeze_panes = "A5"


def create_report(clean_df, results, log_df, output_file):
    """Build all 5 sheets and save the Excel file."""
    wb = Workbook()
    sheet_kpi_summary(wb, results["kpis"])
    sheet_cleaned_data(wb, clean_df)
    sheet_trend_and_top(wb, results["monthly"], results["top_products"])
    sheet_region_category(wb, results["region"], results["category"])
    sheet_cleaning_log(wb, log_df)
    wb.save(output_file)
