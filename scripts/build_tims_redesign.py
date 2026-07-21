#!/usr/bin/env python3
"""Build Industrial-TIMS-Redesign.xlsx from extracted Master data."""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference

ROOT = Path("/workspace")
EXTRACT = Path("/tmp/tims_extract.json")
OUT = ROOT / "Industrial-TIMS-Redesign.xlsx"

# Visual system — industrial / slate (not purple / cream AI defaults)
NAVY = "1B2A4A"
STEEL = "3D5A80"
SLATE = "5C6B7A"
INK = "1A1A1A"
MUTED = "6B7280"
LINE = "D1D5DB"
ZEBRA = "F3F5F7"
WHITE = "FFFFFF"
ACCENT = "C45C26"  # rust/terracotta used sparingly for archive/warn only
OK = "1F6F5B"
SOFT = "E8EEF5"

thin = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)

MASTER_HEADERS = [
    "Initial Contact",
    "Date Updated",
    "Market",
    "Tenant",
    "SF Min",
    "SF Max",
    "Acres Min",
    "Acres Max",
    "Broker",
    "Broker Firm",
    "Timing",
    "Deal Type",
    "Deal Stage",
    "Comments",
    "Industry",
    "Target Market",
    "Current Geography",
    "Building",
    "Source File",
]

# Map extract keys → redesign headers
KEY_MAP = {
    "Initial Contact": "Initial Contact",
    "Date Updated": "Date Updated",
    "Market": "Market",
    "Tenant": "Tenant",
    "Smallest Size (SF)": "SF Min",
    "Largest Size (SF)": "SF Max",
    "IOS Smallest Acres": "Acres Min",
    "IOS Largest Acres": "Acres Max",
    "Broker": "Broker",
    "Broker Firm": "Broker Firm",
    "Timing": "Timing",
    "Deal Type": "Deal Type",
    "Deal Stage": "Deal Stage",
    "Comments": "Comments",
    "Industry": "Industry",
    "Target Market": "Target Market",
    "Current Geography": "Current Geography",
    "Building": "Building",
    "Source File": "Source File",
}

# Tenant<>"" keeps empty table growth rows out of views
VIEW_SPECS = [
    # (sheet_name, title, filter_formula_body relative to TIMS table)
    (
        "Otay Mesa",
        "TIMS · Otay Mesa",
        '(TIMS[Tenant]<>"")*(TIMS[Market]="Otay Mesa")*(TIMS[Deal Stage]<>"Archive")*(TIMS[Deal Type]<>"IOS")',
    ),
    (
        "North County",
        "TIMS · North County",
        '(TIMS[Tenant]<>"")*(TIMS[Market]="North County")*(TIMS[Deal Stage]<>"Archive")*(TIMS[Deal Type]<>"IOS")',
    ),
    (
        "Central County",
        "TIMS · Central County",
        '(TIMS[Tenant]<>"")*(TIMS[Market]="Central County")*(TIMS[Deal Stage]<>"Archive")*(TIMS[Deal Type]<>"IOS")',
    ),
    (
        "South County",
        "TIMS · South County (+ Otay Mesa)",
        '(TIMS[Tenant]<>"")*((TIMS[Market]="South County")+(TIMS[Market]="Otay Mesa"))'
        '*(TIMS[Deal Stage]<>"Archive")*(TIMS[Deal Type]<>"IOS")',
    ),
    (
        "Under 20k SF",
        "TIMS · Under 20,000 SF",
        '(TIMS[Tenant]<>"")*(TIMS[SF Min]<\'01 Parameters\'!$B$6)*(TIMS[Deal Stage]<>"Archive")'
        '*(TIMS[Deal Type]<>"IOS")*ISNUMBER(TIMS[SF Min])',
    ),
    (
        "Buyer",
        "TIMS · Buyers",
        '(TIMS[Tenant]<>"")*(TIMS[Deal Type]="Buyer")*(TIMS[Deal Stage]<>"Archive")',
    ),
    (
        "IOS",
        "TIMS · IOS (Industrial Outdoor Storage)",
        '(TIMS[Tenant]<>"")*(TIMS[Deal Type]="IOS")*(TIMS[Deal Stage]<>"Archive")',
    ),
    (
        "Archive",
        "TIMS · Archive",
        '(TIMS[Tenant]<>"")*(TIMS[Deal Stage]="Archive")',
    ),
]


def style_header_row(ws, row, start_col, end_col, fill_hex=NAVY):
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", bold=True, color=WHITE, size=11)
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row, c)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
        cell.border = thin


def title_bar(ws, text, merge_to="G1"):
    ws.merge_cells(f"A1:{merge_to}")
    cell = ws["A1"]
    cell.value = text
    cell.font = Font(name="Calibri", bold=True, size=16, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[1].height = 32


def parse_date(v):
    if not v:
        return None
    if isinstance(v, datetime):
        return v.date()
    try:
        return datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
    except Exception:
        return v


def build():
    data = json.loads(EXTRACT.read_text())
    tenants = data["tenants"]
    clients = data["clients"]

    wb = Workbook()

    # ── 00 Guide ──────────────────────────────────────────────
    guide = wb.active
    guide.title = "00 Guide"
    title_bar(guide, "Industrial TIMS · Guide", "F1")
    guide["A3"] = "Enter every deal on 03 Master only. Views and the Dashboard update from that table."
    guide["A3"].font = Font(name="Calibri", size=12, color=INK)
    guide.merge_cells("A3:F3")

    bullets = [
        ("A5", "1. Parameters (01)"),
        ("A6", "    Markets, Deal Types, Deal Stages, and the Under-20k threshold live here. Change lists once — Master dropdowns follow."),
        ("A8", "2. Dashboard (02)"),
        ("A9", "    Pipeline snapshot: active deals, counts by market / stage / type. Use for weekly standup."),
        ("A11", "3. Master (03)"),
        ("A12", "    Excel Table named TIMS. Add rows at the bottom of the table (Tab in last cell). Do not type on view sheets."),
        ("A14", "4. Views"),
        ("A15", "    Otay Mesa · North County · Central County · South County (+Otay) · Under 20k SF · Buyer · IOS · Archive"),
        ("A16", "    Each view is one FILTER() formula — no helper rank columns. Requires Microsoft 365 / Excel 2021+."),
        ("A18", "5. Archiving"),
        ("A19", "    Set Deal Stage = Archive. Row stays on Master for history; it leaves every live view and appears on Archive."),
        ("A21", "6. Client Reporting (09)"),
        ("A22", "    Which property gets which TIMS cut (Otay / North / IOS / <20k) and who sends Journey vs Excel."),
        ("A24", "Routing rules"),
    ]
    for coord, text in bullets:
        guide[coord] = text
        guide[coord].font = Font(name="Calibri", size=11, color=INK, bold=text.endswith(")"))

    guide["A25"] = "Deal Type = IOS → IOS tab only (not market tabs)"
    guide["A26"] = "Deal Type = Buyer → Buyer tab + still on matching market tab"
    guide["A27"] = "Market drives Otay / North / Central; South County also includes Otay Mesa"
    guide["A28"] = "SF Min < threshold (Parameters!B6, default 20000) → Under 20k SF"
    guide["A29"] = "Deal Stage = Archive → Archive only"
    for r in range(25, 30):
        guide.cell(r, 1).font = Font(name="Calibri", size=11, color=SLATE)

    guide["A31"] = "Migrated from: copy of Tenants in the Market - MASTER.xlsx"
    guide["A32"] = "Orphan Initial-Contact dates without tenants were not migrated."
    guide["A31"].font = Font(name="Calibri", size=10, italic=True, color=MUTED)
    guide["A32"].font = Font(name="Calibri", size=10, italic=True, color=MUTED)

    guide.column_dimensions["A"].width = 100
    for col in "BCDEF":
        guide.column_dimensions[col].width = 14

    # ── 01 Parameters ─────────────────────────────────────────
    params = wb.create_sheet("01 Parameters")
    title_bar(params, "Industrial TIMS · Parameters", "D1")
    params["A3"] = "Setting"
    params["B3"] = "Value"
    style_header_row(params, 3, 1, 2)

    params["A4"] = "Workbook name"
    params["B4"] = "Industrial TIMS — San Diego County"
    params["A5"] = "As-of date"
    params["B5"] = datetime(2026, 7, 21).date()
    params["B5"].number_format = "YYYY-MM-DD"
    params["A6"] = "Under 20k threshold (SF)"
    params["B6"] = 20000
    params["A7"] = "Stale if Date Updated older than (days)"
    params["B7"] = 30

    params["A9"] = "Markets"
    params["B9"] = "Deal Types"
    params["C9"] = "Deal Stages"
    params["D9"] = "Building"
    style_header_row(params, 9, 1, 4, STEEL)

    markets = ["Otay Mesa", "South County", "North County", "Central County"]
    types = ["Industrial", "IOS", "Buyer"]
    stages = ["Inquiry", "Touring", "Proposal", "Leases", "On Hold", "Archive"]
    building = ["Yes", "No", "TBD"]
    for i, v in enumerate(markets, 10):
        params.cell(i, 1, v)
    for i, v in enumerate(types, 10):
        params.cell(i, 2, v)
    for i, v in enumerate(stages, 10):
        params.cell(i, 3, v)
    for i, v in enumerate(building, 10):
        params.cell(i, 4, v)

    params["A16"] = "View definitions (documentation — formulas live on each view sheet)"
    params["A16"].font = Font(name="Calibri", bold=True, size=11, color=NAVY)
    params.merge_cells("A16:D16")
    params["A17"] = "View"
    params["B17"] = "Rule"
    style_header_row(params, 17, 1, 2, STEEL)
    view_docs = [
        ("Otay Mesa", 'Market="Otay Mesa" AND Stage≠Archive AND Type≠IOS'),
        ("North County", 'Market="North County" AND Stage≠Archive AND Type≠IOS'),
        ("Central County", 'Market="Central County" AND Stage≠Archive AND Type≠IOS'),
        ("South County", 'Market in {South County, Otay Mesa} AND Stage≠Archive AND Type≠IOS'),
        ("Under 20k SF", "SF Min < B6 AND Stage≠Archive AND Type≠IOS"),
        ("Buyer", 'Type="Buyer" AND Stage≠Archive'),
        ("IOS", 'Type="IOS" AND Stage≠Archive'),
        ("Archive", 'Stage="Archive"'),
    ]
    for i, (name, rule) in enumerate(view_docs, 18):
        params.cell(i, 1, name)
        params.cell(i, 2, rule)

    for col, w in zip("ABCD", [28, 55, 14, 12]):
        params.column_dimensions[col].width = w

    # Named ranges for data validation lists via formulas referencing params
    # (openpyxl DataValidation can use formula1 as range)

    # ── 03 Master (build before Dashboard so table exists conceptually) ──
    master = wb.create_sheet("03 Master")
    title_bar(master, "Industrial TIMS · Master (edit here only)", "S1")
    master.freeze_panes = "A3"

    for c, h in enumerate(MASTER_HEADERS, 1):
        master.cell(2, c, h)
    style_header_row(master, 2, 1, len(MASTER_HEADERS))

    for r_idx, t in enumerate(tenants, 3):
        for c, h in enumerate(MASTER_HEADERS, 1):
            # reverse KEY_MAP
            src_key = next(k for k, v in KEY_MAP.items() if v == h)
            val = t.get(src_key)
            if h in ("Initial Contact", "Date Updated"):
                val = parse_date(val)
            cell = master.cell(r_idx, c, val)
            cell.border = thin
            cell.font = Font(name="Calibri", size=10, color=INK)
            if h in ("Initial Contact", "Date Updated") and val:
                cell.number_format = "YYYY-MM-DD"
            if h in ("SF Min", "SF Max") and isinstance(val, (int, float)):
                cell.number_format = "#,##0"
            if h == "Comments":
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    last_data_row = 2 + max(len(tenants), 1)
    # One blank row so Tab-to-add-row is obvious; FILTER excludes blank Tenant
    grow_row = last_data_row + 1
    for c in range(1, len(MASTER_HEADERS) + 1):
        master.cell(grow_row, c).border = thin

    table_ref = f"A2:{get_column_letter(len(MASTER_HEADERS))}{grow_row}"
    table = Table(displayName="TIMS", ref=table_ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    master.add_table(table)

    # Data validations — oversized range so new table rows keep dropdowns
    dv_market = DataValidation(
        type="list",
        formula1="='01 Parameters'!$A$10:$A$13",
        allow_blank=True,
    )
    dv_type = DataValidation(
        type="list",
        formula1="='01 Parameters'!$B$10:$B$12",
        allow_blank=True,
    )
    dv_stage = DataValidation(
        type="list",
        formula1="='01 Parameters'!$C$10:$C$15",
        allow_blank=True,
    )
    dv_building = DataValidation(
        type="list",
        formula1="='01 Parameters'!$D$10:$D$12",
        allow_blank=True,
    )
    for dv in (dv_market, dv_type, dv_stage, dv_building):
        master.add_data_validation(dv)
    dv_market.add("C3:C2000")
    dv_type.add("L3:L2000")
    dv_stage.add("M3:M2000")
    dv_building.add("R3:R2000")

    widths = {
        "A": 14, "B": 13, "C": 15, "D": 28, "E": 10, "F": 10,
        "G": 10, "H": 10, "I": 18, "J": 16, "K": 12, "L": 11,
        "M": 11, "N": 55, "O": 18, "P": 14, "Q": 16, "R": 10, "S": 36,
    }
    for col, w in widths.items():
        master.column_dimensions[col].width = w
    master.row_dimensions[2].height = 30

    # Conditional: Archive stage highlight
    red_fill = PatternFill("solid", fgColor="F8E8E0")
    master.conditional_formatting.add(
        "A3:S2000",
        FormulaRule(formula=['$M3="Archive"'], fill=red_fill),
    )

    # ── 02 Dashboard ──────────────────────────────────────────
    dash = wb.create_sheet("02 Dashboard", 2)
    title_bar(dash, "Industrial TIMS · Dashboard", "H1")
    dash["A2"] = 'Counts exclude blank Tenant rows. "Active" = Deal Stage ≠ Archive.'
    dash["A2"].font = Font(name="Calibri", size=10, italic=True, color=MUTED)
    dash.merge_cells("A2:H2")

    # KPI cards
    kpis = [
        ("A4", "B4", "Active deals", '=COUNTIFS(TIMS[Tenant],"<>",TIMS[Deal Stage],"<>Archive")'),
        ("C4", "D4", "Archived", '=COUNTIFS(TIMS[Tenant],"<>",TIMS[Deal Stage],"Archive")'),
        ("E4", "F4", "IOS active", '=COUNTIFS(TIMS[Deal Type],"IOS",TIMS[Deal Stage],"<>Archive")'),
        ("G4", "H4", "Buyers active", '=COUNTIFS(TIMS[Deal Type],"Buyer",TIMS[Deal Stage],"<>Archive")'),
    ]
    for label_cell, value_cell, label, formula in kpis:
        dash[label_cell] = label
        dash[label_cell].font = Font(name="Calibri", size=10, color=MUTED)
        dash[label_cell].fill = PatternFill("solid", fgColor=SOFT)
        dash[value_cell] = formula
        dash[value_cell].font = Font(name="Calibri", bold=True, size=22, color=NAVY)
        dash[value_cell].fill = PatternFill("solid", fgColor=SOFT)
        dash[value_cell].alignment = Alignment(vertical="center")

    dash.row_dimensions[4].height = 36

    # By market
    dash["A7"] = "Active by market"
    dash["A7"].font = Font(name="Calibri", bold=True, size=12, color=NAVY)
    dash["A8"] = "Market"
    dash["B8"] = "Count"
    style_header_row(dash, 8, 1, 2, STEEL)
    for i, m in enumerate(markets, 9):
        dash.cell(i, 1, m)
        dash.cell(
            i,
            2,
            f'=COUNTIFS(TIMS[Market],A{i},TIMS[Deal Stage],"<>Archive",TIMS[Tenant],"<>")',
        )

    # By stage
    dash["D7"] = "By deal stage (all non-blank)"
    dash["D7"].font = Font(name="Calibri", bold=True, size=12, color=NAVY)
    dash["D8"] = "Stage"
    dash["E8"] = "Count"
    style_header_row(dash, 8, 4, 5, STEEL)
    for i, s in enumerate(stages, 9):
        dash.cell(i, 4, s)
        dash.cell(i, 5, f'=COUNTIFS(TIMS[Deal Stage],D{i},TIMS[Tenant],"<>")')

    # By type
    dash["G7"] = "By deal type (active)"
    dash["G7"].font = Font(name="Calibri", bold=True, size=12, color=NAVY)
    dash["G8"] = "Type"
    dash["H8"] = "Count"
    style_header_row(dash, 8, 7, 8, STEEL)
    for i, t in enumerate(types, 9):
        dash.cell(i, 7, t)
        dash.cell(
            i,
            8,
            f'=COUNTIFS(TIMS[Deal Type],G{i},TIMS[Deal Stage],"<>Archive",TIMS[Tenant],"<>")',
        )

    # Size bands
    dash["A15"] = "Active size bands (SF Min)"
    dash["A15"].font = Font(name="Calibri", bold=True, size=12, color=NAVY)
    dash["A16"] = "Band"
    dash["B16"] = "Count"
    style_header_row(dash, 16, 1, 2, STEEL)
    bands = [
        ("Under 20k", '=COUNTIFS(TIMS[SF Min],"<"&\'01 Parameters\'!$B$6,TIMS[Deal Stage],"<>Archive",TIMS[Tenant],"<>")'),
        ("20k – 49,999", '=COUNTIFS(TIMS[SF Min],">="&\'01 Parameters\'!$B$6,TIMS[SF Min],"<50000",TIMS[Deal Stage],"<>Archive",TIMS[Tenant],"<>")'),
        ("50k – 99,999", '=COUNTIFS(TIMS[SF Min],">=50000",TIMS[SF Min],"<100000",TIMS[Deal Stage],"<>Archive",TIMS[Tenant],"<>")'),
        ("100k+", '=COUNTIFS(TIMS[SF Min],">=100000",TIMS[Deal Stage],"<>Archive",TIMS[Tenant],"<>")'),
    ]
    for i, (label, formula) in enumerate(bands, 17):
        dash.cell(i, 1, label)
        dash.cell(i, 2, formula)

    # Stale deals
    dash["D15"] = "Possibly stale (Date Updated)"
    dash["D15"].font = Font(name="Calibri", bold=True, size=12, color=NAVY)
    dash["D16"] = (
        '=CONCATENATE("Deals with Date Updated older than ",\'01 Parameters\'!B7," days — review on Master.")'
    )
    dash["D16"].font = Font(name="Calibri", size=10, color=MUTED)
    dash.merge_cells("D16:H16")
    dash["D17"] = "Stale active count"
    dash["E17"] = (
        '=COUNTIFS(TIMS[Deal Stage],"<>Archive",TIMS[Tenant],"<>",TIMS[Date Updated],"<"&TODAY()-\'01 Parameters\'!B7)'
    )
    dash["E17"].font = Font(name="Calibri", bold=True, size=14, color=ACCENT)

    # Chart — by stage
    chart = BarChart()
    chart.type = "col"
    chart.title = "Pipeline by stage"
    chart.y_axis.title = None
    chart.x_axis.title = None
    data_ref = Reference(dash, min_col=5, min_row=8, max_row=14)
    cats = Reference(dash, min_col=4, min_row=9, max_row=14)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    chart.style = 10
    chart.width = 12
    chart.height = 8
    dash.add_chart(chart, "A22")

    for col, w in zip("ABCDEFGH", [18, 10, 14, 18, 10, 14, 14, 10]):
        dash.column_dimensions[col].width = w

    # ── Views with FILTER ─────────────────────────────────────
    # Columns to spill: A:S matching Master headers — FILTER entire table columns
    # Using structured refs for clarity
    display_cols = "TIMS[[Initial Contact]:[Source File]]"

    for sheet_name, title, criteria in VIEW_SPECS:
        ws = wb.create_sheet(sheet_name)
        title_bar(ws, title, "S1")
        ws["A2"] = (
            "Auto-populated from 03 Master via FILTER. Do not edit cells here — change Master."
        )
        ws["A2"].font = Font(name="Calibri", size=9, italic=True, color=MUTED)
        ws.merge_cells("A2:S2")

        # Header row matching Master (for print clarity when FILTER spills values only)
        for c, h in enumerate(MASTER_HEADERS, 1):
            ws.cell(3, c, h)
        style_header_row(ws, 3, 1, len(MASTER_HEADERS), STEEL)

        # FILTER spills starting at A4 — note: FILTER returns data without headers
        formula = f'=IFERROR(FILTER({display_cols},{criteria}),"No matching tenants")'
        ws["A4"] = formula
        ws["A4"].font = Font(name="Calibri", size=10, color=INK)

        ws.freeze_panes = "A4"
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
        ws.row_dimensions[3].height = 28

        # Protect views (no password — team can unprotect)
        ws.protection.sheet = True
        ws.protection.enable()

    # ── 09 Client Reporting ───────────────────────────────────
    rep = wb.create_sheet("09 Client Reporting")
    title_bar(rep, "Industrial TIMS · Client Reporting Matrix", "H1")
    rep["A2"] = "Which property owners receive which TIMS cut, and how it is sent."
    rep["A2"].font = Font(name="Calibri", size=10, italic=True, color=MUTED)

    rep_headers = [
        "Property Name/Address",
        "Owner",
        "Which Report",
        "What to Include",
        "Brokers",
        "Report Type",
        "Sender",
        "Comments",
    ]
    for c, h in enumerate(rep_headers, 1):
        rep.cell(3, c, h)
    style_header_row(rep, 3, 1, len(rep_headers), STEEL)

    for r_idx, row in enumerate(clients, 4):
        vals = [
            row.get("Property"),
            row.get("Owner"),
            row.get("Which Report"),
            row.get("What to Include"),
            row.get("Brokers"),
            row.get("Report Type"),
            row.get("Sender"),
            row.get("Comments"),
        ]
        for c, v in enumerate(vals, 1):
            cell = rep.cell(r_idx, c, v)
            cell.border = thin
            cell.font = Font(name="Calibri", size=10)

    crep = Table(
        displayName="ClientReporting",
        ref=f"A3:H{3 + len(clients)}",
    )
    crep.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True
    )
    rep.add_table(crep)

    for col, w in zip("ABCDEFGH", [28, 18, 22, 18, 20, 12, 10, 40]):
        rep.column_dimensions[col].width = w
    rep.freeze_panes = "A4"

    # Reorder sheets
    order = [
        "00 Guide",
        "01 Parameters",
        "02 Dashboard",
        "03 Master",
        "Otay Mesa",
        "North County",
        "Central County",
        "South County",
        "Under 20k SF",
        "Buyer",
        "IOS",
        "Archive",
        "09 Client Reporting",
    ]
    for i, name in enumerate(order):
        wb.move_sheet(name, offset=i - wb.sheetnames.index(name))

    wb.save(OUT)
    print(f"Wrote {OUT} with {len(tenants)} tenants, {len(clients)} client rows")
    print("Sheets:", wb.sheetnames)


if __name__ == "__main__":
    build()
