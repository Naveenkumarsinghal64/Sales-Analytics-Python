import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
import os, datetime

def _side(color="CCCCDD"):
    return Side(style="thin", color=color)

def _border(color="CCCCDD"):
    s = _side(color)
    return Border(left=s, right=s, top=s, bottom=s)

def _hdr(cell, bg="12121A", fg="F5C842", size=10, center=True):
    cell.font = Font(name="Arial", bold=True, color=fg, size=size)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center" if center else "left",
                               vertical="center", wrap_text=True)
    cell.border = _border("A08020")

def _dat(cell, bg="FFFFFF", fg="1A1A26", center=False, bold=False,
         size=10, fmt=None):
    cell.font = Font(name="Arial", color=fg, size=size, bold=bold)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center" if center else "left",
                               vertical="center")
    cell.border = _border()
    if fmt:
        cell.number_format = fmt

def _col(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width

def export_report(df_raw, mo, pr, rg, sr, ch, kpi, filepath):
    wb = Workbook()

    # ── Sheet 1: Dashboard ────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Dashboard"
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "F5C842"

    # Title
    ws.merge_cells("A1:H1")
    ws.row_dimensions[1].height = 46
    c = ws["A1"]
    c.value = "📊  SALES DATA ANALYSIS REPORT  —  FY 2024"
    c.font = Font(name="Arial", bold=True, size=18, color="F5C842")
    c.fill = PatternFill("solid", fgColor="0A0A0F")
    c.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:H2")
    ws.row_dimensions[2].height = 20
    c2 = ws["A2"]
    ts = datetime.datetime.now().strftime("%d %b %Y, %I:%M %p")
    c2.value = f"Generated: {ts}  ·  480 Transactions  ·  10 Products  ·  5 Regions  ·  8 Sales Reps"
    c2.font = Font(name="Arial", size=9, color="888888")
    c2.fill = PatternFill("solid", fgColor="0A0A0F")
    c2.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[3].height = 10

    # KPI Cards (row 4-6)
    kpi_items = [
        ("TOTAL REVENUE", f"₹{kpi['total_revenue']:,.0f}", "F5C842"),
        ("GROSS PROFIT",  f"₹{kpi['total_profit']:,.0f}",  "22C55E"),
        ("NET MARGIN",    f"{kpi['avg_margin']:.1f}%",      "2DD4BF"),
        ("TOTAL ORDERS",  f"{kpi['total_orders']:,}",       "A78BFA"),
        ("UNITS SOLD",    f"{kpi['total_units']:,}",        "EC4899"),
        ("AVG ORDER",     f"₹{kpi['avg_order']:,.0f}",      "F59E0B"),
        ("BEST MONTH",    kpi["best_month"],                "6366F1"),
        ("BEST PRODUCT",  kpi["best_product"][:14],         "F97316"),
    ]
    col_widths = [16,16,14,14,13,14,14,18]
    for ci, (label, val, color) in enumerate(kpi_items, 1):
        _col(ws, ci, col_widths[ci-1])
        ws.row_dimensions[4].height = 20
        ws.row_dimensions[5].height = 34
        ws.row_dimensions[6].height = 8
        lbl = ws.cell(row=4, column=ci, value=label)
        lbl.font = Font(name="Arial", size=8, bold=True, color="888888")
        lbl.fill = PatternFill("solid", fgColor="1A1A26")
        lbl.alignment = Alignment(horizontal="center", vertical="center")
        lbl.border = _border("2E2E48")
        v = ws.cell(row=5, column=ci, value=val)
        v.font = Font(name="Arial", size=14, bold=True, color=color)
        v.fill = PatternFill("solid", fgColor="1A1A26")
        v.alignment = Alignment(horizontal="center", vertical="center")
        v.border = _border("2E2E48")

    ws.row_dimensions[7].height = 14

    # Monthly table in dashboard
    mo_hdrs = ["Month","Orders","Revenue (₹)","Profit (₹)","Margin %","MoM Growth %"]
    mo_ws_cols = [12,9,16,15,12,15]
    ws.row_dimensions[8].height = 28
    for ci, (h, w) in enumerate(zip(mo_hdrs, mo_ws_cols), 1):
        _hdr(ws.cell(row=8, column=ci, value=h))
        _col(ws, ci, w)

    for ri, (_, row) in enumerate(mo.iterrows(), 9):
        bg = "F8F7FF" if ri % 2 == 0 else "FFFFFF"
        ws.row_dimensions[ri].height = 20
        mom = row.get("MoM Growth %", 0)
        mom_str = f"{mom:+.1f}%" if pd.notna(mom) else "—"
        vals = [row["Month"], int(row["Orders"]),
                row["Revenue"], row["Profit"],
                row["Margin %"] / 100, mom_str]
        fmts = [None,"#,##0","₹#,##0","₹#,##0","0.0%",None]
        for ci, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            _dat(cell, bg=bg, center=(ci in [1,2,5,6]))
            if fmt: cell.number_format = fmt

    # ── Sheet 2: Monthly ──────────────────────────────────────────────────
    ws2 = wb.create_sheet("Monthly Summary")
    ws2.sheet_view.showGridLines = False
    ws2.freeze_panes = "A2"
    ws2.row_dimensions[1].height = 30
    hdrs = ["Month","Orders","Qty Sold","Revenue (₹)","Cost (₹)",
            "Profit (₹)","Margin %","Avg Order (₹)","MoM Growth %"]
    wds  = [12,9,12,18,16,16,12,18,16]
    for ci, (h, w) in enumerate(zip(hdrs, wds), 1):
        _hdr(ws2.cell(row=1, column=ci, value=h))
        _col(ws2, ci, w)
    for ri, (_, row) in enumerate(mo.iterrows(), 2):
        bg = "F8F7FF" if ri % 2 == 0 else "FFFFFF"
        ws2.row_dimensions[ri].height = 20
        mom = row.get("MoM Growth %", None)
        vals = [row["Month"], int(row["Orders"]), int(row["Quantity"]),
                row["Revenue"], row["Cost"], row["Profit"],
                row["Margin %"] / 100, row["Avg Order"],
                mom / 100 if pd.notna(mom) else None]
        fmts = [None,"#,##0","#,##0","₹#,##0","₹#,##0",
                "₹#,##0","0.0%","₹#,##0","0.0%"]
        for ci, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws2.cell(row=ri, column=ci, value=val)
            _dat(cell, bg=bg, center=(ci in [1,2,3,7,9]))
            if fmt and val is not None: cell.number_format = fmt
    # Total row
    tr = len(mo) + 2
    ws2.row_dimensions[tr].height = 24
    tot_vals = ["TOTAL", mo["Orders"].sum(), mo["Quantity"].sum(),
            mo["Revenue"].sum(), mo["Cost"].sum(), mo["Profit"].sum(),
            (mo["Profit"].sum()/(mo["Revenue"].sum() if mo["Revenue"].sum()!=0 else 1)),
            mo["Avg Order"].mean(), ""]
    tot_fmts = [None,"#,##0","#,##0","₹#,##0","₹#,##0","₹#,##0","0.0%","₹#,##0",None]
    for ci, (val, fmt) in enumerate(zip(tot_vals, tot_fmts), 1):
        cell = ws2.cell(row=tr, column=ci, value=val)
        cell.font = Font(name="Arial", bold=True, color="0A0A0F", size=10)
        cell.fill = PatternFill("solid", fgColor="F5C842")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _border("A08020")
        if fmt: cell.number_format = fmt

    # Chart: Revenue bar
    ch1 = BarChart(); ch1.type = "col"
    ch1.title = "Monthly Revenue vs Profit"; ch1.style = 10
    ch1.width = 22; ch1.height = 14
    dr = Reference(ws2, min_col=4, max_col=6, min_row=1, max_row=13)
    ct = Reference(ws2, min_col=1, min_row=2, max_row=13)
    ch1.add_data(dr, titles_from_data=True); ch1.set_categories(ct)
    ch1.series[0].graphicalProperties.solidFill = "6366F1"
    ch1.series[1].graphicalProperties.solidFill = "EF4444"
    ch1.series[2].graphicalProperties.solidFill = "22C55E"
    ws2.add_chart(ch1, "K2")

    # ── Sheet 3: Product ──────────────────────────────────────────────────
    ws3 = wb.create_sheet("Product Analysis")
    ws3.sheet_view.showGridLines = False
    ws3.freeze_panes = "A2"
    ws3.row_dimensions[1].height = 30
    p_hdrs = ["Product","Units","Revenue (₹)","Cost (₹)","Profit (₹)",
              "Margin %","Rev Share %","Orders"]
    p_wds  = [24,12,18,16,16,13,14,10]
    for ci, (h, w) in enumerate(zip(p_hdrs, p_wds), 1):
        _hdr(ws3.cell(row=1, column=ci, value=h))
        _col(ws3, ci, w)
    for ri, (_, row) in enumerate(pr.iterrows(), 2):
        bg = "F8F7FF" if ri % 2 == 0 else "FFFFFF"
        ws3.row_dimensions[ri].height = 20
        vals = [row["Product"], int(row["Units"]), row["Revenue"],
                row["Cost"], row["Profit"], row["Margin %"]/100,
                row["Revenue Share %"]/100, int(row["Orders"])]
        fmts = [None,"#,##0","₹#,##0","₹#,##0","₹#,##0","0.0%","0.0%","#,##0"]
        for ci, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws3.cell(row=ri, column=ci, value=val)
            _dat(cell, bg=bg, center=(ci in [2,6,7,8]))
            if fmt: cell.number_format = fmt

    # Pie chart
    ch2 = PieChart(); ch2.title = "Revenue by Product"
    ch2.style = 10; ch2.width = 18; ch2.height = 14
    dr2 = Reference(ws3, min_col=3, min_row=1, max_row=len(pr)+1)
    ct2 = Reference(ws3, min_col=1, min_row=2, max_row=len(pr)+1)
    ch2.add_data(dr2, titles_from_data=True); ch2.set_categories(ct2)
    ws3.add_chart(ch2, "J2")

    # ── Sheet 4: Region ───────────────────────────────────────────────────
    ws4 = wb.create_sheet("Region Analysis")
    ws4.sheet_view.showGridLines = False
    ws4.freeze_panes = "A2"
    ws4.row_dimensions[1].height = 30
    r_hdrs = ["Region","Orders","Units","Revenue (₹)","Profit (₹)","Margin %"]
    r_wds  = [14,10,12,18,16,14]
    for ci, (h, w) in enumerate(zip(r_hdrs, r_wds), 1):
        _hdr(ws4.cell(row=1, column=ci, value=h))
        _col(ws4, ci, w)
    for ri, (_, row) in enumerate(rg.iterrows(), 2):
        bg = "F8F7FF" if ri % 2 == 0 else "FFFFFF"
        ws4.row_dimensions[ri].height = 20
        vals = [row["Region"], int(row["Orders"]), int(row["Units"]),
                row["Revenue"], row["Profit"], row["Margin %"]/100]
        fmts = [None,"#,##0","#,##0","₹#,##0","₹#,##0","0.0%"]
        for ci, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws4.cell(row=ri, column=ci, value=val)
            _dat(cell, bg=bg, center=(ci in [2,3,6]))
            if fmt: cell.number_format = fmt

    ch3 = BarChart(); ch3.type = "bar"
    ch3.title = "Revenue by Region"; ch3.style = 10
    ch3.width = 18; ch3.height = 12
    dr3 = Reference(ws4, min_col=4, max_col=5, min_row=1, max_row=len(rg)+1)
    ct3 = Reference(ws4, min_col=1, min_row=2, max_row=len(rg)+1)
    ch3.add_data(dr3, titles_from_data=True); ch3.set_categories(ct3)
    ch3.series[0].graphicalProperties.solidFill = "6366F1"
    ch3.series[1].graphicalProperties.solidFill = "22C55E"
    ws4.add_chart(ch3, "H2")

    # ── Sheet 5: Sales Rep ────────────────────────────────────────────────
    ws5 = wb.create_sheet("Sales Rep Leaderboard")
    ws5.sheet_view.showGridLines = False
    ws5.freeze_panes = "A2"
    ws5.row_dimensions[1].height = 30
    s_hdrs = ["Rank","Sales Rep","Orders","Revenue (₹)","Profit (₹)","Margin %"]
    s_wds  = [8,22,10,18,16,13]
    for ci, (h, w) in enumerate(zip(s_hdrs, s_wds), 1):
        _hdr(ws5.cell(row=1, column=ci, value=h))
        _col(ws5, ci, w)
    icons = ["🥇","🥈","🥉","4","5","6","7","8"]
    for ri, (_, row) in enumerate(sr.iterrows(), 2):
        bg = "F8F7FF" if ri % 2 == 0 else "FFFFFF"
        ws5.row_dimensions[ri].height = 22
        vals = [icons[ri-2], row["Sales Rep"], int(row["Orders"]),
                row["Revenue"], row["Profit"], row["Margin %"]/100]
        fmts = [None,None,"#,##0","₹#,##0","₹#,##0","0.0%"]
        for ci, (val, fmt) in enumerate(zip(vals, fmts), 1):
            cell = ws5.cell(row=ri, column=ci, value=val)
            _dat(cell, bg=bg, center=(ci in [1,3,6]))
            if fmt: cell.number_format = fmt

    # ── Sheet 6: Raw Data ─────────────────────────────────────────────────
    ws6 = wb.create_sheet("Raw Data")
    ws6.sheet_view.showGridLines = False
    ws6.freeze_panes = "A2"
    ws6.row_dimensions[1].height = 30
    raw_hdrs = list(df_raw.columns)
    raw_wds  = [10,9,22,10,18,13,10,16,10,15,14,14]
    for ci, (h, w) in enumerate(zip(raw_hdrs, raw_wds), 1):
        _hdr(ws6.cell(row=1, column=ci, value=h))
        _col(ws6, ci, w)
    for ri, (_, row) in enumerate(df_raw.iterrows(), 2):
        bg = "F8F7FF" if ri % 2 == 0 else "FFFFFF"
        ws6.row_dimensions[ri].height = 18
        for ci, col in enumerate(df_raw.columns, 1):
            cell = ws6.cell(row=ri, column=ci, value=row[col])
            _dat(cell, bg=bg, center=(ci in [1,2,6,7,9]))
            if "Revenue" in col or "Cost" in col or "Profit" in col or "Price" in col:
                cell.number_format = "₹#,##0"
            elif "Discount" in col:
                cell.number_format = "0.0%"
            elif col == "Quantity":
                cell.number_format = "#,##0"
            if col == "Profit (₹)":
                cell.font = Font(name="Arial", size=10, bold=True,
                                 color="22C55E" if row[col] >= 0 else "EF4444")

    wb.save(filepath)
    return filepath
