"""
report_generator.py
Core module for generating automated Excel reports.
"""

import os
import logging
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint

logger = logging.getLogger(__name__)


COLORS = {
    "header_bg":    "1F3864",
    "header_font":  "FFFFFF",
    "subheader_bg": "2E75B6",
    "row_alt":      "D9E1F2",
    "row_normal":   "FFFFFF",
    "accent":       "4472C4",
    "success":      "70AD47",
    "warning":      "FFC000",
    "danger":       "FF0000",
    "title_bg":     "0D1F3C",
}

THIN_BORDER = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


def _header_style(ws, cell_ref, text, bg=COLORS["header_bg"], font_color=COLORS["header_font"], size=11, bold=True):
    cell = ws[cell_ref]
    cell.value = text
    cell.font = Font(bold=bold, color=font_color, size=size, name="Arial")
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    return cell


def _data_cell(ws, row, col, value, num_format=None, bold=False, align="center", alt=False):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name="Arial", size=10, bold=bold)
    cell.fill = PatternFill("solid", fgColor=COLORS["row_alt"] if alt else COLORS["row_normal"])
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border = THIN_BORDER
    if num_format:
        cell.number_format = num_format
    return cell


class ExcelReportGenerator:
    """Main class to orchestrate all report sheet generation."""

    def __init__(self, output_dir="reports"):
        self.output_dir = output_dir
        os.makedirs(output_dir, exist_ok=True)
        self.wb = Workbook()
        self.wb.remove(self.wb.active)  # remove default blank sheet

    def generate(self, data: dict, filename: str = None) -> str:
        if filename is None:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"Excel_Report_{ts}.xlsx"

        self._build_summary_sheet(data)
        self._build_sales_sheet(data)
        self._build_product_sheet(data)
        self._build_regional_sheet(data)
        self._build_charts_sheet(data)
        self._build_kpi_dashboard(data)

        path = os.path.join(self.output_dir, filename)
        self.wb.save(path)
        logger.info("Report saved: %s", path)
        return path

    # ------------------------------------------------------------------ #
    #  Sheet 1 – Executive Summary
    # ------------------------------------------------------------------ #
    def _build_summary_sheet(self, data):
        ws = self.wb.create_sheet("Executive Summary")
        ws.sheet_view.showGridLines = False
        ws.column_dimensions["A"].width = 28
        ws.column_dimensions["B"].width = 22
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 22

        # Title banner
        ws.merge_cells("A1:D1")
        cell = ws["A1"]
        cell.value = "📊  AUTOMATED EXCEL REPORT GENERATOR"
        cell.font = Font(bold=True, size=18, color=COLORS["header_font"], name="Arial")
        cell.fill = PatternFill("solid", fgColor=COLORS["title_bg"])
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 45

        ws.merge_cells("A2:D2")
        sub = ws["A2"]
        sub.value = f"Generated: {datetime.now().strftime('%d %B %Y, %H:%M')}  |  Period: {data.get('period','Q4 2024')}"
        sub.font = Font(size=10, color="FFFFFF", name="Arial")
        sub.fill = PatternFill("solid", fgColor=COLORS["subheader_bg"])
        sub.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 22

        # KPI cards (row 4 onward)
        kpis = data.get("kpis", {})
        kpi_items = [
            ("Total Revenue",    kpis.get("total_revenue", 0),     "#,##0.00",  COLORS["accent"]),
            ("Units Sold",       kpis.get("units_sold", 0),        "#,##0",     COLORS["success"]),
            ("Avg Order Value",  kpis.get("avg_order_value", 0),   "#,##0.00",  COLORS["warning"]),
            ("Net Profit",       kpis.get("net_profit", 0),        "#,##0.00",  COLORS["subheader_bg"]),
        ]
        ws.row_dimensions[3].height = 10
        ws.row_dimensions[4].height = 30
        ws.row_dimensions[5].height = 30

        for idx, (label, value, fmt, color) in enumerate(kpi_items, start=1):
            col_letter = get_column_letter(idx)
            lbl_cell = ws[f"{col_letter}4"]
            lbl_cell.value = label
            lbl_cell.font = Font(bold=True, size=10, color="FFFFFF", name="Arial")
            lbl_cell.fill = PatternFill("solid", fgColor=color)
            lbl_cell.alignment = Alignment(horizontal="center", vertical="center")

            val_cell = ws[f"{col_letter}5"]
            val_cell.value = value
            val_cell.font = Font(bold=True, size=14, color=color, name="Arial")
            val_cell.fill = PatternFill("solid", fgColor="F2F2F2")
            val_cell.alignment = Alignment(horizontal="center", vertical="center")
            val_cell.number_format = fmt
            val_cell.border = THIN_BORDER

        # Monthly summary table
        ws.row_dimensions[7].height = 20
        headers = ["Month", "Revenue ($)", "Units Sold", "Growth (%)"]
        for c, h in enumerate(headers, 1):
            _header_style(ws, ws.cell(row=7, column=c).coordinate, h)

        monthly = data.get("monthly_summary", [])
        for r, row in enumerate(monthly, start=8):
            alt = r % 2 == 0
            _data_cell(ws, r, 1, row.get("month"),   bold=True, align="left", alt=alt)
            _data_cell(ws, r, 2, row.get("revenue"),  num_format="#,##0.00", alt=alt)
            _data_cell(ws, r, 3, row.get("units"),    num_format="#,##0",    alt=alt)
            _data_cell(ws, r, 4, row.get("growth"),   num_format="0.00%",    alt=alt)
            ws.row_dimensions[r].height = 18

        # Totals row using Excel formula
        tr = 8 + len(monthly)
        ws.row_dimensions[tr].height = 20
        _header_style(ws, ws.cell(row=tr, column=1).coordinate, "TOTAL", bg=COLORS["subheader_bg"])
        for c, formula in enumerate([
            f"=SUM(B8:B{tr-1})", f"=SUM(C8:C{tr-1})", f"=AVERAGE(D8:D{tr-1})"
        ], start=2):
            cell = ws.cell(row=tr, column=c)
            cell.value = formula
            cell.font = Font(bold=True, size=11, color="FFFFFF", name="Arial")
            cell.fill = PatternFill("solid", fgColor=COLORS["subheader_bg"])
            cell.alignment = Alignment(horizontal="center")
            cell.border = THIN_BORDER
            cell.number_format = "#,##0.00" if c in (2, 4) else "#,##0"

    # ------------------------------------------------------------------ #
    #  Sheet 2 – Sales Data
    # ------------------------------------------------------------------ #
    def _build_sales_sheet(self, data):
        ws = self.wb.create_sheet("Sales Data")
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A2"

        headers = ["Order ID", "Date", "Salesperson", "Region", "Product",
                   "Qty", "Unit Price ($)", "Discount (%)", "Revenue ($)", "Status"]
        col_widths = [12, 14, 18, 14, 20, 8, 14, 12, 14, 12]
        for c, (h, w) in enumerate(zip(headers, col_widths), 1):
            ws.column_dimensions[get_column_letter(c)].width = w
            _header_style(ws, ws.cell(row=1, column=c).coordinate, h)
        ws.row_dimensions[1].height = 24

        sales = data.get("sales", [])
        for r, row in enumerate(sales, start=2):
            alt = r % 2 == 0
            cols = [
                (row.get("order_id"),    None,         "left"),
                (row.get("date"),        "DD-MMM-YYYY","center"),
                (row.get("salesperson"), None,         "left"),
                (row.get("region"),      None,         "center"),
                (row.get("product"),     None,         "left"),
                (row.get("qty"),         "#,##0",      "center"),
                (row.get("unit_price"),  "#,##0.00",   "center"),
                (row.get("discount"),    "0.00%",      "center"),
                (None,                   "#,##0.00",   "center"),  # formula
                (row.get("status"),      None,         "center"),
            ]
            for c, (val, fmt, align) in enumerate(cols, 1):
                if c == 9:   # Revenue formula
                    val = f"=F{r}*G{r}*(1-H{r})"
                _data_cell(ws, r, c, val, num_format=fmt, align=align, alt=alt)
                ws.row_dimensions[r].height = 16

            # Colour-code status
            status_cell = ws.cell(row=r, column=10)
            status = row.get("status", "")
            if status == "Completed":
                status_cell.font = Font(bold=True, color=COLORS["success"], name="Arial", size=10)
            elif status == "Pending":
                status_cell.font = Font(bold=True, color=COLORS["warning"], name="Arial", size=10)
            else:
                status_cell.font = Font(bold=True, color=COLORS["danger"], name="Arial", size=10)

        # Auto-filter
        ws.auto_filter.ref = f"A1:J{1+len(sales)}"

    # ------------------------------------------------------------------ #
    #  Sheet 3 – Product Analysis
    # ------------------------------------------------------------------ #
    def _build_product_sheet(self, data):
        ws = self.wb.create_sheet("Product Analysis")
        ws.sheet_view.showGridLines = False

        ws.merge_cells("A1:F1")
        t = ws["A1"]
        t.value = "Product Performance Analysis"
        t.font = Font(bold=True, size=14, color="FFFFFF", name="Arial")
        t.fill = PatternFill("solid", fgColor=COLORS["header_bg"])
        t.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30

        headers = ["Product", "Category", "Units Sold", "Revenue ($)", "Margin (%)", "Rank"]
        widths  = [22, 18, 14, 16, 14, 8]
        for c, (h, w) in enumerate(zip(headers, widths), 1):
            ws.column_dimensions[get_column_letter(c)].width = w
            _header_style(ws, ws.cell(row=2, column=c).coordinate, h)
        ws.row_dimensions[2].height = 22

        products = data.get("products", [])
        for r, row in enumerate(products, start=3):
            alt = r % 2 == 0
            vals = [
                (row.get("name"),     None,        "left"),
                (row.get("category"), None,        "center"),
                (row.get("units"),    "#,##0",     "center"),
                (row.get("revenue"),  "#,##0.00",  "center"),
                (row.get("margin"),   "0.00%",     "center"),
                (row.get("rank"),     None,        "center"),
            ]
            for c, (val, fmt, align) in enumerate(vals, 1):
                _data_cell(ws, r, c, val, num_format=fmt, align=align, alt=alt)
            ws.row_dimensions[r].height = 16

    # ------------------------------------------------------------------ #
    #  Sheet 4 – Regional Breakdown
    # ------------------------------------------------------------------ #
    def _build_regional_sheet(self, data):
        ws = self.wb.create_sheet("Regional Breakdown")
        ws.sheet_view.showGridLines = False

        headers = ["Region", "Sales Rep Count", "Total Revenue ($)", "Avg Revenue ($)",
                   "Highest Sale ($)", "Target ($)", "Achieved (%)"]
        widths  = [16, 18, 18, 18, 16, 16, 14]
        for c, (h, w) in enumerate(zip(headers, widths), 1):
            ws.column_dimensions[get_column_letter(c)].width = w
            _header_style(ws, ws.cell(row=1, column=c).coordinate, h)
        ws.row_dimensions[1].height = 24

        regions = data.get("regions", [])
        for r, row in enumerate(regions, start=2):
            alt = r % 2 == 0
            vals = [
                (row.get("region"),       None,        "left"),
                (row.get("reps"),         "#,##0",     "center"),
                (row.get("revenue"),      "#,##0.00",  "center"),
                (None,                    "#,##0.00",  "center"),   # avg formula
                (row.get("highest"),      "#,##0.00",  "center"),
                (row.get("target"),       "#,##0.00",  "center"),
                (None,                    "0.00%",     "center"),   # achieved formula
            ]
            for c, (val, fmt, align) in enumerate(vals, 1):
                if c == 4:
                    val = f"=C{r}/B{r}"
                elif c == 7:
                    val = f"=C{r}/F{r}"
                _data_cell(ws, r, c, val, num_format=fmt, align=align, alt=alt)
            ws.row_dimensions[r].height = 18

    # ------------------------------------------------------------------ #
    #  Sheet 5 – Charts
    # ------------------------------------------------------------------ #
    def _build_charts_sheet(self, data):
        ws = self.wb.create_sheet("Charts")
        ws.sheet_view.showGridLines = False

        # Write hidden data for charts
        ws["A1"] = "Month"; ws["B1"] = "Revenue"
        monthly = data.get("monthly_summary", [])
        for i, m in enumerate(monthly, start=2):
            ws[f"A{i}"] = m["month"]
            ws[f"B{i}"] = m["revenue"]

        ws["D1"] = "Product"; ws["E1"] = "Units"
        products = data.get("products", [])
        for i, p in enumerate(products, start=2):
            ws[f"D{i}"] = p["name"]
            ws[f"E{i}"] = p["units"]

        n = len(monthly)
        # Line Chart – Monthly Revenue
        lc = LineChart()
        lc.title = "Monthly Revenue Trend"
        lc.style = 10
        lc.y_axis.title = "Revenue ($)"
        lc.x_axis.title = "Month"
        lc.width = 18; lc.height = 10
        data_ref = Reference(ws, min_col=2, min_row=1, max_row=n+1)
        cats    = Reference(ws, min_col=1, min_row=2, max_row=n+1)
        lc.add_data(data_ref, titles_from_data=True)
        lc.set_categories(cats)
        ws.add_chart(lc, "G1")

        # Bar Chart – Product Units
        bc = BarChart()
        bc.title = "Units Sold by Product"
        bc.style = 10
        bc.y_axis.title = "Units"
        bc.width = 18; bc.height = 10
        pd_ref = Reference(ws, min_col=5, min_row=1, max_row=len(products)+1)
        pc_ref = Reference(ws, min_col=4, min_row=2, max_row=len(products)+1)
        bc.add_data(pd_ref, titles_from_data=True)
        bc.set_categories(pc_ref)
        ws.add_chart(bc, "G20")

        # Pie Chart – Revenue share
        pie = PieChart()
        pie.title = "Revenue Share by Product"
        pie.width = 16; pie.height = 10
        pie_data = Reference(ws, min_col=5, min_row=1, max_row=len(products)+1)
        pie_cats = Reference(ws, min_col=4, min_row=2, max_row=len(products)+1)
        pie.add_data(pie_data, titles_from_data=True)
        pie.set_categories(pie_cats)
        pie.dataLabels = None
        ws.add_chart(pie, "G39")

    # ------------------------------------------------------------------ #
    #  Sheet 6 – KPI Dashboard
    # ------------------------------------------------------------------ #
    def _build_kpi_dashboard(self, data):
        ws = self.wb.create_sheet("KPI Dashboard")
        ws.sheet_view.showGridLines = False

        ws.merge_cells("A1:H1")
        t = ws["A1"]
        t.value = "🏆  KEY PERFORMANCE INDICATOR DASHBOARD"
        t.font = Font(bold=True, size=16, color="FFFFFF", name="Arial")
        t.fill = PatternFill("solid", fgColor=COLORS["title_bg"])
        t.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 40

        kpis = data.get("kpis", {})
        targets = data.get("targets", {})

        kpi_definitions = [
            ("Total Revenue ($)",  kpis.get("total_revenue", 0),  targets.get("revenue", 1),    "#,##0.00"),
            ("Units Sold",         kpis.get("units_sold", 0),     targets.get("units", 1),      "#,##0"),
            ("Net Profit ($)",     kpis.get("net_profit", 0),     targets.get("profit", 1),     "#,##0.00"),
            ("Avg Order Value ($)", kpis.get("avg_order_value",0), targets.get("aov", 1),       "#,##0.00"),
            ("Customer Count",     kpis.get("customers", 0),      targets.get("customers", 1),  "#,##0"),
            ("Return Rate (%)",    kpis.get("return_rate", 0),    targets.get("return_rate", 1),"0.00%"),
        ]

        for idx, (name, actual, target, fmt) in enumerate(kpi_definitions):
            row = 3 + idx * 3
            ws.merge_cells(f"A{row}:B{row}")
            ws.merge_cells(f"C{row}:D{row}")
            ws.merge_cells(f"E{row}:F{row}")
            ws.merge_cells(f"G{row}:H{row}")

            for c_ref, label, val, num_fmt, bg in [
                (f"A{row}", "KPI",       name,   None,   COLORS["header_bg"]),
                (f"C{row}", "Actual",    actual, fmt,    COLORS["accent"]),
                (f"E{row}", "Target",    target, fmt,    COLORS["subheader_bg"]),
                (f"G{row}", "Achieved",  f"=C{row}/E{row}", "0.00%", COLORS["success"]),
            ]:
                cell = ws[c_ref]
                cell.value = val
                cell.font = Font(bold=True, size=11, color="FFFFFF", name="Arial")
                cell.fill = PatternFill("solid", fgColor=bg)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = THIN_BORDER
                if num_fmt:
                    cell.number_format = num_fmt
            ws.row_dimensions[row].height = 24

        for col in ["A","B","C","D","E","F","G","H"]:
            ws.column_dimensions[col].width = 16
