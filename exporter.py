"""
Professional Excel export with 4 sheets, charts, and live formulas.
"""

import io
import openpyxl
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                               GradientFill)
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from datetime import datetime


# ── Style helpers ─────────────────────────────────────────────────────────────

def thin_border():
    s = Side(style="thin", color="D0D7E3")
    return Border(left=s, right=s, top=s, bottom=s)

def header_font(size=11, bold=True, color="FFFFFF"):
    return Font(bold=bold, size=size, color=color, name="Calibri")

def data_font(size=10, bold=False, color="1A1A2E"):
    return Font(bold=bold, size=size, color=color, name="Calibri")

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def left():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)

def style_cell(cell, font=None, fill_=None, align=None, border=None, num_fmt=None):
    if font:   cell.font      = font
    if fill_:  cell.fill      = fill_
    if align:  cell.alignment = align
    if border: cell.border    = border
    if num_fmt: cell.number_format = num_fmt


# ── Sheet 1: Financial Data ───────────────────────────────────────────────────
#
# Fixed layout (row numbers must stay stable — Ratio sheet formulas depend on them):
#
#  Row 1:  Title (merged A1:E1)
#  Row 2:  Subtitle (merged A2:E2)
#  Row 3:  Spacer
#  Row 4:  "▶ Income Statement" section header (merged A4:E4)
#  Row 5:  Column headers
#  Row 6:  revenue         — value in column B
#  Row 7:  gross_profit    — value in column B
#  Row 8:  ebit            — value in column B
#  Row 9:  interest_expense— value in column B
#  Row 10: net_income      — value in column B
#  Row 11: "▶ Balance Sheet" section header (merged A11:E11)
#  Row 12: current_assets  — value in column B
#  Row 13: inventory       — value in column B
#  Row 14: total_assets    — value in column B
#  Row 15: current_liabilities — value in column B
#  Row 16: total_debt      — value in column B
#  Row 17: total_equity    — value in column B
#  Row 18: cash            — value in column B
#  Row 19: long_term_debt  — value in column B

FIELD_META = {
    "revenue":             ("Revenue",             "Income Statement", "Total net revenues / sales"),
    "gross_profit":        ("Gross Profit",         "Income Statement", "Revenue minus cost of goods sold"),
    "ebit":                ("EBIT",                 "Income Statement", "Earnings before interest and taxes"),
    "interest_expense":    ("Interest Expense",     "Income Statement", "Cost of debt financing"),
    "net_income":          ("Net Income",           "Income Statement", "Bottom-line profit after all expenses and taxes"),
    "current_assets":      ("Current Assets",       "Balance Sheet",   "Assets convertible to cash within 12 months"),
    "inventory":           ("Inventory",            "Balance Sheet",   "Raw materials and finished goods"),
    "total_assets":        ("Total Assets",         "Balance Sheet",   "Sum of all company assets"),
    "current_liabilities": ("Current Liabilities",  "Balance Sheet",   "Obligations due within 12 months"),
    "total_debt":          ("Total Liabilities",    "Balance Sheet",   "All short and long-term obligations"),
    "total_equity":        ("Total Equity",         "Balance Sheet",   "Net assets attributable to shareholders"),
    "cash":                ("Cash & Equivalents",   "Balance Sheet",   "Liquid assets available immediately"),
    "long_term_debt":      ("Long-Term Debt",       "Balance Sheet",   "Debt obligations due beyond 12 months"),
}

# Explicit fixed row assignments — these drive the Excel formulas in build_ratio_sheet
FIELD_ROW = {
    "revenue":             6,
    "gross_profit":        7,
    "ebit":                8,
    "interest_expense":    9,
    "net_income":          10,
    "current_assets":      12,
    "inventory":           13,
    "total_assets":        14,
    "current_liabilities": 15,
    "total_debt":          16,
    "total_equity":        17,
    "cash":                18,
    "long_term_debt":      19,
}

# Excel formulas that reference the Financial Data sheet (column B, explicit rows above)
RATIO_FORMULAS = {
    "Current Ratio":           "=IFERROR('Financial Data'!B12/'Financial Data'!B15,\"N/A\")",
    "Quick Ratio":             "=IFERROR(('Financial Data'!B12-'Financial Data'!B13)/'Financial Data'!B15,\"N/A\")",
    "Net Profit Margin (%)":   "=IFERROR('Financial Data'!B10/'Financial Data'!B6*100,\"N/A\")",
    "Gross Profit Margin (%)": "=IFERROR('Financial Data'!B7/'Financial Data'!B6*100,\"N/A\")",
    "ROE (%)":                 "=IFERROR('Financial Data'!B10/'Financial Data'!B17*100,\"N/A\")",
    "ROA (%)":                 "=IFERROR('Financial Data'!B10/'Financial Data'!B14*100,\"N/A\")",
    "Operating Margin (%)":    "=IFERROR('Financial Data'!B8/'Financial Data'!B6*100,\"N/A\")",
    "Debt/Equity":             "=IFERROR('Financial Data'!B16/'Financial Data'!B17,\"N/A\")",
    "Debt/Assets":             "=IFERROR('Financial Data'!B16/'Financial Data'!B14,\"N/A\")",
    "Interest Coverage":       "=IFERROR('Financial Data'!B8/'Financial Data'!B9,\"N/A\")",
    "Asset Turnover":          "=IFERROR('Financial Data'!B6/'Financial Data'!B14,\"N/A\")",
}


def build_data_sheet(wb, company, year, unit, currency, input_data):
    ws = wb.active
    ws.title = "Financial Data"
    ws.sheet_view.showGridLines = False

    # Column widths
    for col, w in zip("ABCDE", [28, 20, 24, 42, 18]):
        ws.column_dimensions[get_column_letter(ord(col)-64)].width = w
    ws.row_dimensions[1].height = 50
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[5].height = 28

    # Row 1: Title
    ws.merge_cells("A1:E1")
    ws["A1"] = f"Financial Statement Analysis — {company} ({year})"
    style_cell(ws["A1"],
               font=Font(bold=True, size=20, color="FFFFFF", name="Calibri"),
               fill_=fill("0D47A1"),
               align=center())

    # Row 2: Subtitle
    ws.merge_cells("A2:E2")
    ws["A2"] = f"Prepared: {datetime.now().strftime('%B %d, %Y')}  |  Unit: {unit}  |  Currency: {currency}"
    style_cell(ws["A2"], font=Font(size=10, color="90CAF9", italic=True, name="Calibri"),
               fill_=fill("1565C0"), align=center())

    # Row 3: Spacer
    ws.merge_cells("A3:E3")
    ws["A3"].fill = fill("E3F2FD")

    # Row 4: Income Statement section header
    ws.merge_cells("A4:E4")
    sec_cell_is = ws.cell(row=4, column=1, value="▶  Income Statement")
    style_cell(sec_cell_is,
               font=Font(bold=True, size=11, color="0D47A1", name="Calibri"),
               fill_=fill("E3F2FD"),
               align=left())
    for c in range(2, 6):
        ws.cell(row=4, column=c).fill = fill("E3F2FD")

    # Row 5: Column headers
    headers = ["Financial Item", f"Value ({unit})", "Statement", "Description", "% of Revenue"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=5, column=col, value=h)
        style_cell(cell, font=header_font(11), fill_=fill("1565C0"), align=center(), border=thin_border())

    # Rows 6–10: Income Statement fields
    income_fields = ["revenue", "gross_profit", "ebit", "interest_expense", "net_income"]
    row_fills = ["F8FBFF", "EEF4FF"]
    revenue_val = input_data.get("revenue")

    for i, field in enumerate(income_fields):
        row = FIELD_ROW[field]  # 6..10
        label, section, desc = FIELD_META[field]
        value = input_data.get(field)
        rf = row_fills[i % 2]

        cells_data = [(1, label), (2, value if value else "N/A"), (3, section), (4, desc)]
        for col, val in cells_data:
            cell = ws.cell(row=row, column=col, value=val)
            style_cell(cell, font=data_font(), fill_=fill(rf),
                       align=center() if col in [2, 3] else left(), border=thin_border())

        # % of Revenue column
        if value and revenue_val and revenue_val != 0 and field != "revenue":
            pct = round(value / revenue_val * 100, 1)
            pct_cell = ws.cell(row=row, column=5, value=f"{pct}%")
        elif field == "revenue":
            pct_cell = ws.cell(row=row, column=5, value="100%")
        else:
            pct_cell = ws.cell(row=row, column=5, value="—")
        style_cell(pct_cell, font=data_font(bold=True, color="0D47A1"),
                   fill_=fill(rf), align=center(), border=thin_border())

        if not value:
            ws.cell(row=row, column=2).font = Font(color="FF6B6B", italic=True, name="Calibri")

    # Row 11: Balance Sheet section header
    ws.merge_cells("A11:E11")
    sec_cell_bs = ws.cell(row=11, column=1, value="▶  Balance Sheet")
    style_cell(sec_cell_bs,
               font=Font(bold=True, size=11, color="2E7D32", name="Calibri"),
               fill_=fill("E8F5E9"),
               align=left())
    for c in range(2, 6):
        ws.cell(row=11, column=c).fill = fill("E8F5E9")

    # Rows 12–19: Balance Sheet fields
    balance_fields = [
        "current_assets", "inventory", "total_assets",
        "current_liabilities", "total_debt", "total_equity",
        "cash", "long_term_debt",
    ]

    for i, field in enumerate(balance_fields):
        row = FIELD_ROW[field]  # 12..19
        label, section, desc = FIELD_META[field]
        value = input_data.get(field)
        rf = row_fills[i % 2]

        cells_data = [(1, label), (2, value if value else "N/A"), (3, section), (4, desc)]
        for col, val in cells_data:
            cell = ws.cell(row=row, column=col, value=val)
            style_cell(cell, font=data_font(), fill_=fill(rf),
                       align=center() if col in [2, 3] else left(), border=thin_border())

        pct_cell = ws.cell(row=row, column=5, value="—")
        style_cell(pct_cell, font=data_font(bold=True, color="0D47A1"),
                   fill_=fill(rf), align=center(), border=thin_border())

        if not value:
            ws.cell(row=row, column=2).font = Font(color="FF6B6B", italic=True, name="Calibri")

    ws.freeze_panes = "A6"
    return ws


# ── Sheet 2: Ratio Analysis ───────────────────────────────────────────────────

RATIO_META = {
    "Current Ratio":           ("Liquidity",    "> 1.5",  "current_assets",  "current_liabilities",  "division"),
    "Quick Ratio":             ("Liquidity",    "> 1.0",  None, None, None),
    "Net Profit Margin (%)":   ("Profitability","> 10%",  "net_income",      "revenue",               "pct"),
    "Gross Profit Margin (%)": ("Profitability","> 30%",  "gross_profit",    "revenue",               "pct"),
    "ROE (%)":                 ("Profitability","> 15%",  "net_income",      "total_equity",          "pct"),
    "ROA (%)":                 ("Profitability","> 5%",   "net_income",      "total_assets",          "pct"),
    "Operating Margin (%)":    ("Profitability","> 10%",  "ebit",            "revenue",               "pct"),
    "Debt/Equity":             ("Leverage",     "< 2.5",  "total_debt",      "total_equity",          "division"),
    "Debt/Assets":             ("Leverage",     "< 0.6",  "total_debt",      "total_assets",          "division"),
    "Interest Coverage":       ("Leverage",     "> 2.0",  "ebit",            "interest_expense",      "division"),
    "Asset Turnover":          ("Efficiency",   "> 0.5",  "revenue",         "total_assets",          "division"),
}

PERF_COLORS = {  # (good_color, ok_color, bad_color)
    "Current Ratio":           ("C8E6C9","FFF9C4","FFCDD2",1.5,1.0),
    "Quick Ratio":             ("C8E6C9","FFF9C4","FFCDD2",1.0,0.7),
    "Net Profit Margin (%)":   ("C8E6C9","FFF9C4","FFCDD2",10,5),
    "Gross Profit Margin (%)": ("C8E6C9","FFF9C4","FFCDD2",30,20),
    "ROE (%)":                 ("C8E6C9","FFF9C4","FFCDD2",15,8),
    "ROA (%)":                 ("C8E6C9","FFF9C4","FFCDD2",5,2),
    "Operating Margin (%)":    ("C8E6C9","FFF9C4","FFCDD2",10,5),
    "Debt/Equity":             ("FFCDD2","FFF9C4","C8E6C9",1.0,2.5),  # reversed
    "Debt/Assets":             ("FFCDD2","FFF9C4","C8E6C9",0.4,0.6),  # reversed
    "Interest Coverage":       ("C8E6C9","FFF9C4","FFCDD2",3.0,1.5),
    "Asset Turnover":          ("C8E6C9","FFF9C4","FFCDD2",0.8,0.5),
}


def build_ratio_sheet(wb, ratios, info, input_data, unit):
    ws = wb.create_sheet("Ratio Analysis")
    ws.sheet_view.showGridLines = False

    for col, w in zip(range(1,8), [22, 18, 14, 14, 22, 44, 14]):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 45
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[4].height = 26

    # Title
    ws.merge_cells("A1:G1")
    ws["A1"] = "Financial Ratio Analysis"
    style_cell(ws["A1"], font=Font(bold=True,size=18,color="FFFFFF",name="Calibri"),
               fill_=fill("1A237E"), align=center())

    ws.merge_cells("A2:G2")
    ws["A2"] = f"All values in {unit} · Formulas link live to 'Financial Data' sheet — edit source data and ratios recalculate"
    style_cell(ws["A2"], font=Font(size=9,color="9FA8DA",italic=True,name="Calibri"),
               fill_=fill("283593"), align=center())

    # Column headers
    hdrs = ["Category","Ratio","Value","Benchmark","Status","Interpretation","Formula"]
    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(row=4, column=c, value=h)
        style_cell(cell, font=header_font(), fill_=fill("283593"), align=center(), border=thin_border())

    cat_colors = {"Liquidity":"BBDEFB","Profitability":"C8E6C9","Leverage":"FFE0B2","Efficiency":"E1BEE7"}

    row = 5
    current_cat = None
    for name, (cat, bench, f1, f2, calc_type) in RATIO_META.items():
        if name not in ratios:
            continue

        # Category separator
        if cat != current_cat:
            current_cat = cat
            for c in range(1,8):
                cell = ws.cell(row=row, column=c)
                cell.fill = fill(cat_colors.get(cat,"EEEEEE"))
                cell.border = thin_border()
            ws.cell(row=row, column=1, value=f"▶  {cat}").font = Font(bold=True,size=11,color="1A237E",name="Calibri")
            ws.cell(row=row, column=1).alignment = left()
            row += 1

        val = ratios[name]
        perf = PERF_COLORS.get(name)

        # Determine status and color
        if perf:
            good_c, ok_c, bad_c, thresh_good, thresh_ok = perf
            is_reversed = name in ["Debt/Equity","Debt/Assets"]
            if is_reversed:
                if val <= thresh_good:    status, rc = "✅ Strong", good_c
                elif val <= thresh_ok:    status, rc = "⚠️ Moderate", ok_c
                else:                     status, rc = "🔴 Weak", bad_c
            else:
                if val >= thresh_good:    status, rc = "✅ Strong", good_c
                elif val >= thresh_ok:    status, rc = "⚠️ Moderate", ok_c
                else:                     status, rc = "🔴 Weak", bad_c
        else:
            status, rc = "—", "F5F5F5"

        expl = info.get(name, ("",""))[1]

        # Human-readable formula description for display column G
        formula_display_map = {
            "Current Ratio":           "Current Assets ÷ Current Liabilities",
            "Quick Ratio":             "(Current Assets − Inventory) ÷ Current Liabilities",
            "Net Profit Margin (%)":   "Net Income ÷ Revenue × 100",
            "Gross Profit Margin (%)": "Gross Profit ÷ Revenue × 100",
            "ROE (%)":                 "Net Income ÷ Total Equity × 100",
            "ROA (%)":                 "Net Income ÷ Total Assets × 100",
            "Operating Margin (%)":    "EBIT ÷ Revenue × 100",
            "Debt/Equity":             "Total Liabilities ÷ Total Equity",
            "Debt/Assets":             "Total Liabilities ÷ Total Assets",
            "Interest Coverage":       "EBIT ÷ Interest Expense",
            "Asset Turnover":          "Revenue ÷ Total Assets",
        }

        # Columns A, B, D, E, F, G — plain values
        plain_data = [
            (1, cat),
            (2, name),
            # column 3 (C) = live Excel formula — written separately below
            (4, bench),
            (5, status),
            (6, expl),
            (7, formula_display_map.get(name, "")),
        ]
        for c, v in plain_data:
            cell = ws.cell(row=row, column=c, value=v)
            style_cell(cell,
                       font=Font(bold=False, size=10, color="1A1A2E", name="Calibri"),
                       fill_=fill(rc),
                       align=center() if c in [1, 4, 5] else left(),
                       border=thin_border())

        # Column C: write the actual Excel formula that links back to Financial Data sheet
        excel_formula = RATIO_FORMULAS.get(name)
        val_cell = ws.cell(row=row, column=3)
        if excel_formula:
            val_cell.value = excel_formula
        else:
            val_cell.value = val  # fallback to Python float if no formula defined
        style_cell(val_cell,
                   font=Font(bold=True, size=12, color="1A237E", name="Calibri"),
                   fill_=fill(rc),
                   align=center(),
                   border=thin_border())

        row += 1

    ws.freeze_panes = "A5"
    return ws


# ── Sheet 3: Charts ───────────────────────────────────────────────────────────

def build_charts_sheet(wb, ratios, company, year):
    ws = wb.create_sheet("Charts")
    ws.sheet_view.showGridLines = False

    # Title
    ws.merge_cells("A1:P1")
    ws["A1"] = f"Financial Dashboard — {company} ({year})"
    style_cell(ws["A1"], font=Font(bold=True,size=18,color="FFFFFF",name="Calibri"),
               fill_=fill("0D47A1"), align=center())
    ws.row_dimensions[1].height = 45

    # Write ratio data for charts
    ratio_names = list(ratios.keys())
    ratio_vals  = list(ratios.values())

    for i, (n, v) in enumerate(zip(ratio_names, ratio_vals), start=3):
        ws.cell(row=i, column=1, value=n)
        ws.cell(row=i, column=2, value=v)

    # Chart 1: Bar chart - all ratios
    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = "Financial Ratios Overview"
    bar.y_axis.title = "Value"
    bar.x_axis.title = "Ratio"
    bar.height = 14
    bar.width  = 24
    bar.grouping = "clustered"

    data_ref = Reference(ws, min_col=2, min_row=2, max_row=2+len(ratio_names))
    cats_ref = Reference(ws, min_col=1, min_row=3, max_row=2+len(ratio_names))
    bar.add_data(data_ref, titles_from_data=True)
    bar.set_categories(cats_ref)
    ws.add_chart(bar, "D3")

    # Chart 2: Pie chart for liquidity ratios
    liq_names = [n for n in ["Current Ratio","Quick Ratio"] if n in ratios]
    if liq_names:
        start_row = 25
        for i, n in enumerate(liq_names):
            ws.cell(row=start_row+i, column=1, value=n)
            ws.cell(row=start_row+i, column=2, value=ratios[n])

        pie = PieChart()
        pie.title = "Liquidity Ratios"
        pie.style = 10
        pie.height = 12
        pie.width  = 14
        p_data = Reference(ws, min_col=2, min_row=start_row-1, max_row=start_row+len(liq_names)-1)
        p_cats = Reference(ws, min_col=1, min_row=start_row, max_row=start_row+len(liq_names)-1)
        pie.add_data(p_data, titles_from_data=True)
        pie.set_categories(p_cats)
        ws.add_chart(pie, "D22")

    return ws


# ── Sheet 4: Financial Analysis ───────────────────────────────────────────────

def build_analysis_sheet(wb, company, year, ratios, input_data, unit, currency):
    ws = wb.create_sheet("Financial Analysis")
    ws.sheet_view.showGridLines = False

    for col, w in zip(range(1,5), [20,72,20,20]):
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.row_dimensions[1].height = 50

    # Title
    ws.merge_cells("A1:D1")
    ws["A1"] = f"Financial Analysis Report — {company} ({year})"
    style_cell(ws["A1"], font=Font(bold=True,size=18,color="FFFFFF",name="Calibri"),
               fill_=fill("1A237E"), align=center())

    ws.merge_cells("A2:D2")
    ws["A2"] = f"Generated: {datetime.now().strftime('%B %d, %Y')} | Unit: {unit} | Currency: {currency}"
    style_cell(ws["A2"], font=Font(size=9,color="9FA8DA",italic=True,name="Calibri"),
               fill_=fill("283593"), align=center())

    row = 4

    def section_hdr(title, color="1565C0"):
        nonlocal row
        ws.merge_cells(f"A{row}:D{row}")
        cell = ws.cell(row=row, column=1, value=title)
        style_cell(cell, font=Font(bold=True,size=13,color="FFFFFF",name="Calibri"),
                   fill_=fill(color), align=left())
        ws.row_dimensions[row].height = 26
        row += 1

    def write_text(text, color_hex="F8FBFF", font_color="1A1A2E", bold=False):
        nonlocal row
        ws.merge_cells(f"A{row}:D{row}")
        cell = ws.cell(row=row, column=1, value=text)
        style_cell(cell, font=Font(bold=bold,size=10,color=font_color,name="Calibri"),
                   fill_=fill(color_hex), align=left())
        ws.row_dimensions[row].height = 18
        row += 1

    def write_insight(icon, title, text, kind="good"):
        nonlocal row
        colors = {"good":("E8F5E9","2E7D32"),"ok":("FFFDE7","F57F17"),"bad":("FFEBEE","C62828")}
        bg, fc = colors.get(kind, ("F5F5F5","333333"))
        ws.merge_cells(f"A{row}:D{row}")
        cell = ws.cell(row=row, column=1, value=f"{icon}  {title}: {text}")
        style_cell(cell, font=Font(size=10,color=fc,name="Calibri"),
                   fill_=fill(bg), align=left())
        ws.row_dimensions[row].height = 20
        row += 1

    # Executive Summary
    section_hdr("📋 Executive Summary", "0D47A1")
    rev = input_data.get("revenue")
    ni  = input_data.get("net_income")
    ta  = input_data.get("total_assets")
    eq  = input_data.get("total_equity")

    summary_lines = [
        f"This report presents a comprehensive financial analysis of {company} for the fiscal year {year}.",
        f"All figures are expressed in {unit} ({currency}) unless otherwise noted.",
    ]
    if rev:  summary_lines.append(f"Total Revenue: {rev:,.1f} {unit}")
    if ni:   summary_lines.append(f"Net Income: {ni:,.1f} {unit}  |  Net Margin: {round(ni/rev*100,1) if rev else 'N/A'}%")
    if ta:   summary_lines.append(f"Total Assets: {ta:,.1f} {unit}")
    if eq:   summary_lines.append(f"Shareholders' Equity: {eq:,.1f} {unit}")

    for line in summary_lines:
        write_text(line)
    row += 1

    # Key Findings
    section_hdr("🔍 Key Findings", "1565C0")

    findings = []
    if "Current Ratio" in ratios:
        cr = ratios["Current Ratio"]
        if cr >= 1.5: findings.append(("good","✅","Liquidity",f"Current Ratio of {cr} — Strong short-term solvency."))
        elif cr >= 1: findings.append(("ok","⚠️","Liquidity",f"Current Ratio of {cr} — Adequate but monitor closely."))
        else:         findings.append(("bad","🔴","Liquidity",f"Current Ratio of {cr} — Liquidity risk detected."))

    if "ROE (%)" in ratios:
        roe = ratios["ROE (%)"]
        if roe >= 15: findings.append(("good","✅","ROE",f"{roe}% — Excellent return on equity."))
        elif roe >= 8: findings.append(("ok","⚠️","ROE",f"{roe}% — Moderate return on equity."))
        else:         findings.append(("bad","🔴","ROE",f"{roe}% — Below-average return on equity."))

    if "Debt/Equity" in ratios:
        de = ratios["Debt/Equity"]
        if de <= 1:   findings.append(("good","✅","Leverage",f"D/E of {de} — Conservative, low financial risk."))
        elif de <= 2.5: findings.append(("ok","⚠️","Leverage",f"D/E of {de} — Moderate leverage."))
        else:         findings.append(("bad","🔴","Leverage",f"D/E of {de} — High leverage, elevated risk."))

    if "Net Profit Margin (%)" in ratios:
        npm = ratios["Net Profit Margin (%)"]
        if npm >= 10: findings.append(("good","✅","Profitability",f"Net margin {npm}% — Strong profitability."))
        elif npm >= 5: findings.append(("ok","⚠️","Profitability",f"Net margin {npm}% — Moderate profitability."))
        else:         findings.append(("bad","🔴","Profitability",f"Net margin {npm}% — Thin margins."))

    for kind, icon, title, text in findings:
        write_insight(icon, title, text, kind)
    row += 1

    # Strengths & Risks
    section_hdr("💪 Strengths", "2E7D32")
    strengths = [f for f in findings if f[0]=="good"]
    if strengths:
        for _, icon, title, text in strengths:
            write_text(f"  {icon}  {title}: {text}", "E8F5E9", "1B5E20")
    else:
        write_text("  No clear strengths identified based on available data.", "E8F5E9", "555555")
    row += 1

    section_hdr("⚠️ Risk Areas", "B71C1C")
    risks = [f for f in findings if f[0]=="bad"]
    if risks:
        for _, icon, title, text in risks:
            write_text(f"  {icon}  {title}: {text}", "FFEBEE", "B71C1C")
    else:
        write_text("  No critical risk areas identified based on available data.", "FFEBEE", "555555")
    row += 1

    # Recommendations
    section_hdr("💡 Recommendations", "E65100")
    recs = []
    if "Current Ratio" in ratios and ratios["Current Ratio"] < 1:
        recs.append("Consider improving working capital management to address liquidity risk.")
    if "Debt/Equity" in ratios and ratios["Debt/Equity"] > 2.5:
        recs.append("Evaluate debt reduction strategies to lower financial leverage.")
    if "Net Profit Margin (%)" in ratios and ratios["Net Profit Margin (%)"] < 5:
        recs.append("Review cost structure and pricing strategy to improve net margins.")
    if "ROE (%)" in ratios and ratios["ROE (%)"] < 8:
        recs.append("Identify opportunities to improve return on equity through operational efficiency.")
    if not recs:
        recs.append("Financial performance appears solid. Continue monitoring key ratios quarterly.")

    for i, rec in enumerate(recs, 1):
        write_text(f"  {i}. {rec}", "FFF3E0", "BF360C")
    row += 1

    # Disclaimer
    section_hdr("⚠️ Disclaimer", "607D8B")
    write_text("This analysis is generated automatically based on the financial data provided.", "ECEFF1", "546E7A")
    write_text("It should be used for informational purposes only and not as financial advice.", "ECEFF1", "546E7A")
    write_text("Always consult a qualified financial advisor before making investment decisions.", "ECEFF1", "546E7A")

    ws.freeze_panes = "A4"
    return ws


# ── Main export function ──────────────────────────────────────────────────────

def export_to_excel(company, year, input_data, ratios, ratio_info, unit="Millions ($M)", currency="USD $"):
    wb = openpyxl.Workbook()

    build_data_sheet(wb, company, year, unit, currency, input_data)
    build_ratio_sheet(wb, ratios, ratio_info, input_data, unit)
    build_charts_sheet(wb, ratios, company, year)
    build_analysis_sheet(wb, company, year, ratios, input_data, unit, currency)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
