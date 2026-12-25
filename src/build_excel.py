"""Build Excel HR Attrition Tracker with live formulas, conditional formatting, and blank metadata."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_PATH = PROJECT_ROOT / "data" / "processed" / "hr_workforce_clean.csv"
EXCEL_DIR = PROJECT_ROOT / "excel"
OUT_XLSX = EXCEL_DIR / "hr_attrition_tracker.xlsx"

NAVY = "1B365D"
TEAL = "009E73"
CORAL = "D55E00"
CARD_BG = "EFF6FF"
BORDER_COLOR = "CBD5E1"
GREEN_BG = "DCFCE7"
GREEN_TXT = "166534"
AMBER_BG = "FEF3C7"
AMBER_TXT = "92400E"
RED_BG = "FEE2E2"
RED_TXT = "991B1B"

THIN_BORDER = Border(
    left=Side(style="thin", color=BORDER_COLOR),
    right=Side(style="thin", color=BORDER_COLOR),
    top=Side(style="thin", color=BORDER_COLOR),
    bottom=Side(style="thin", color=BORDER_COLOR),
)
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color=NAVY)
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="475569")


def clear_metadata(wb: Workbook) -> None:
    wb.properties.creator = ""
    wb.properties.lastModifiedBy = ""
    wb.properties.title = ""
    wb.properties.subject = ""
    wb.properties.description = ""
    wb.properties.keywords = ""
    wb.properties.category = ""


def style_header(ws, row: int, start_col: int, end_col: int) -> None:
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[row].height = 24


def main() -> None:
    EXCEL_DIR.mkdir(parents=True, exist_ok=True)
    df = pd.read_csv(DATA_PATH)
    cols = list(df.columns)
    last_row = len(df) + 1

    # Column references in WorkforceData (match exact column positions)
    col_map = {name: get_column_letter(i + 1) for i, name in enumerate(cols)}
    EMP = f"WorkforceData!${col_map['employee_id']}$2:${col_map['employee_id']}${last_row}"
    DEPT = f"WorkforceData!${col_map['department']}$2:${col_map['department']}${last_row}"
    TEN = f"WorkforceData!${col_map['tenure_years']}$2:${col_map['tenure_years']}${last_row}"
    BAND = f"WorkforceData!${col_map['salary_band']}$2:${col_map['salary_band']}${last_row}"
    COMP = f"WorkforceData!${col_map['monthly_comp']}$2:${col_map['monthly_comp']}${last_row}"
    OT = f"WorkforceData!${col_map['overtime_flag']}$2:${col_map['overtime_flag']}${last_row}"
    ATTR = f"WorkforceData!${col_map['attrition_flag']}$2:${col_map['attrition_flag']}${last_row}"
    ASTAT = f"WorkforceData!${col_map['attrition_status']}$2:${col_map['attrition_status']}${last_row}"
    SAT = f"WorkforceData!${col_map['satisfaction_score']}$2:${col_map['satisfaction_score']}${last_row}"

    wb = Workbook()
    clear_metadata(wb)
    ws_kpi = wb.active
    ws_kpi.title = "Executive Tracker"
    ws_band = wb.create_sheet("Salary Band Summary")
    ws_data = wb.create_sheet("WorkforceData")

    # Backing clean sheet
    ws_data.append(cols)
    style_header(ws_data, 1, 1, len(cols))
    for rvals in df.itertuples(index=False, name=None):
        ws_data.append(list(rvals))
    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last_row}"
    comp_col = col_map["monthly_comp"]
    for r in range(2, last_row + 1):
        ws_data[f"{comp_col}{r}"].number_format = "$#,##0"

    # Sheet 1: Executive Tracker
    ws_kpi.views.sheetView[0].showGridLines = False
    ws_kpi["B2"] = "HR Workforce Attrition Tracker — Operational Overview"
    ws_kpi["B2"].font = TITLE_FONT
    ws_kpi["B3"] = "100% synthetic, non-personal records (EMP-0001..EMP-1500). Zero names, emails, DOBs, or demographic attributes."
    ws_kpi["B3"].font = SUBTITLE_FONT

    kpi_cards = [
        ("B", "Total Headcount", f"=COUNTA({EMP})", "#,##0"),
        ("D", "Active Headcount", f'=COUNTIFS({ASTAT},"Active")', "#,##0"),
        ("F", "Separations (Left)", f'=SUM({ATTR})', "#,##0"),
        ("H", "Attrition Rate %", "=IFERROR(F6/B6,0)", "0.0%"),
        ("B", "Avg Tenure (Years)", f"=AVERAGE({TEN})", "0.0"),
        ("D", "Avg Monthly Comp", f"=AVERAGE({COMP})", "$#,##0"),
        ("F", "Overtime Attrition %", f'=IFERROR(SUMIFS({ATTR},{OT},"Yes")/COUNTIFS({OT},"Yes"),0)', "0.0%"),
        ("H", "No-OT Attrition %", f'=IFERROR(SUMIFS({ATTR},{OT},"No")/COUNTIFS({OT},"No"),0)', "0.0%"),
    ]
    for idx, (col_l, label, formula, nfmt) in enumerate(kpi_cards):
        base_r = 5 if idx < 4 else 8
        c_idx = ord(col_l) - ord("A") + 1
        end_l = get_column_letter(c_idx + 1)
        ws_kpi.merge_cells(f"{col_l}{base_r}:{end_l}{base_r}")
        ws_kpi.merge_cells(f"{col_l}{base_r+1}:{end_l}{base_r+1}")
        lc, vc = ws_kpi[f"{col_l}{base_r}"], ws_kpi[f"{col_l}{base_r+1}"]
        lc.value = label
        lc.font = Font(name="Calibri", size=10, bold=True, color="334155")
        lc.fill = PatternFill("solid", fgColor=CARD_BG)
        lc.alignment = Alignment(horizontal="center", vertical="center")
        vc.value = formula
        vc.font = Font(name="Calibri", size=15, bold=True, color=NAVY)
        vc.number_format = nfmt
        vc.alignment = Alignment(horizontal="center", vertical="center")
        for r in (base_r, base_r + 1):
            for cc in (c_idx, c_idx + 1):
                ws_kpi.cell(row=r, column=cc).border = THIN_BORDER
    ws_kpi.row_dimensions[5].height = 20
    ws_kpi.row_dimensions[6].height = 28
    ws_kpi.row_dimensions[8].height = 20
    ws_kpi.row_dimensions[9].height = 28

    # Department x Attrition Matrix
    ws_kpi["B12"] = "Department × Attrition Matrix"
    ws_kpi["B12"].font = Font(name="Calibri", size=12, bold=True, color=NAVY)
    dh = ["Department", "Total", "Active", "Left", "Attrition %", "Avg Tenure", "Avg Sat (1-4)", "Risk Level"]
    for i, h in enumerate(dh, start=2):
        ws_kpi.cell(row=13, column=i, value=h)
    style_header(ws_kpi, 13, 2, 9)

    depts = sorted(df["department"].unique())
    for idx, dname in enumerate(depts):
        r = 14 + idx
        ws_kpi.cell(row=r, column=2, value=dname)
        ws_kpi.cell(row=r, column=3, value=f'=COUNTIFS({DEPT},B{r})').number_format = "#,##0"
        ws_kpi.cell(row=r, column=4, value=f'=COUNTIFS({DEPT},B{r},{ASTAT},"Active")').number_format = "#,##0"
        ws_kpi.cell(row=r, column=5, value=f'=COUNTIFS({DEPT},B{r},{ASTAT},"Left")').number_format = "#,##0"
        ws_kpi.cell(row=r, column=6, value=f'=IFERROR(E{r}/C{r},0)').number_format = "0.0%"
        ws_kpi.cell(row=r, column=7, value=f'=IFERROR(AVERAGEIFS({TEN},{DEPT},B{r}),0)').number_format = "0.0"
        ws_kpi.cell(row=r, column=8, value=f'=IFERROR(AVERAGEIFS({SAT},{DEPT},B{r}),0)').number_format = "0.00"
        ws_kpi.cell(row=r, column=9, value=f'=IF(F{r}>=0.28,"High",IF(F{r}>=0.18,"Moderate","Low"))')
        for cc in range(2, 10):
            ws_kpi.cell(row=r, column=cc).border = THIN_BORDER

    ws_kpi.conditional_formatting.add(
        f"F14:F{13+len(depts)}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.28"], fill=PatternFill("solid", fgColor=RED_BG), font=Font(color=RED_TXT, bold=True)),
    )
    ws_kpi.conditional_formatting.add(
        f"F14:F{13+len(depts)}",
        CellIsRule(operator="between", formula=["0.18", "0.2799"], fill=PatternFill("solid", fgColor=AMBER_BG), font=Font(color=AMBER_TXT, bold=True)),
    )
    ws_kpi.conditional_formatting.add(
        f"F14:F{13+len(depts)}",
        CellIsRule(operator="lessThan", formula=["0.18"], fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(color=GREEN_TXT, bold=True)),
    )

    bc_dept = BarChart()
    bc_dept.type = "col"
    bc_dept.title = "Attrition Rate % by Department"
    bc_dept.y_axis.numFmt = "0%"
    bc_dept.add_data(Reference(ws_kpi, min_col=6, max_col=6, min_row=13, max_row=13 + len(depts)), titles_from_data=True)
    bc_dept.set_categories(Reference(ws_kpi, min_col=2, min_row=14, max_row=13 + len(depts)))
    bc_dept.series[0].graphicalProperties.solidFill = CORAL
    bc_dept.legend = None
    bc_dept.width = 19
    bc_dept.height = 10
    ws_kpi.add_chart(bc_dept, "B22")

    ws_kpi.freeze_panes = "B5"
    for col_l, w in [("A", 3), ("B", 20), ("C", 11), ("D", 11), ("E", 11), ("F", 13), ("G", 13), ("H", 14), ("I", 13)]:
        ws_kpi.column_dimensions[col_l].width = w

    # Sheet 2: Salary Band Summary
    ws_band["A1"] = "Salary Band & Overtime Attrition Summary"
    ws_band["A1"].font = TITLE_FONT
    bh = ["Salary Band", "Headcount", "Active", "Left", "Attrition %", "Avg Monthly Comp", "Overtime %", "OT Attrition %"]
    for i, h in enumerate(bh, start=1):
        ws_band.cell(row=3, column=i, value=h)
    style_header(ws_band, 3, 1, len(bh))

    for idx, bname in enumerate(["Band 1", "Band 2", "Band 3", "Band 4"]):
        r = 4 + idx
        ws_band.cell(row=r, column=1, value=bname)
        ws_band.cell(row=r, column=2, value=f'=COUNTIFS({BAND},A{r})').number_format = "#,##0"
        ws_band.cell(row=r, column=3, value=f'=COUNTIFS({BAND},A{r},{ASTAT},"Active")').number_format = "#,##0"
        ws_band.cell(row=r, column=4, value=f'=COUNTIFS({BAND},A{r},{ASTAT},"Left")').number_format = "#,##0"
        ws_band.cell(row=r, column=5, value=f'=IFERROR(D{r}/B{r},0)').number_format = "0.0%"
        ws_band.cell(row=r, column=6, value=f'=IFERROR(AVERAGEIFS({COMP},{BAND},A{r}),0)').number_format = "$#,##0"
        ws_band.cell(row=r, column=7, value=f'=IFERROR(COUNTIFS({BAND},A{r},{OT},"Yes")/B{r},0)').number_format = "0.0%"
        ws_band.cell(row=r, column=8, value=f'=IFERROR(SUMIFS({ATTR},{BAND},A{r},{OT},"Yes")/COUNTIFS({BAND},A{r},{OT},"Yes"),0)').number_format = "0.0%"
        for cc in range(1, 9):
            ws_band.cell(row=r, column=cc).border = THIN_BORDER

    ws_band.conditional_formatting.add(
        "E4:E7",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.25"], fill=PatternFill("solid", fgColor=RED_BG), font=Font(color=RED_TXT, bold=True)),
    )
    bc_band = BarChart()
    bc_band.type = "col"
    bc_band.title = "Overall vs Overtime Attrition % by Salary Band"
    bc_band.y_axis.numFmt = "0%"
    bc_band.add_data(Reference(ws_band, min_col=5, max_col=5, min_row=3, max_row=7), titles_from_data=True)
    bc_band.add_data(Reference(ws_band, min_col=8, max_col=8, min_row=3, max_row=7), titles_from_data=True)
    bc_band.set_categories(Reference(ws_band, min_col=1, min_row=4, max_row=7))
    bc_band.series[0].graphicalProperties.solidFill = TEAL
    bc_band.series[1].graphicalProperties.solidFill = CORAL
    bc_band.width = 19
    bc_band.height = 10
    ws_band.add_chart(bc_band, "A10")
    ws_band.freeze_panes = "A4"
    for col_l, w in [("A", 14), ("B", 12), ("C", 11), ("D", 10), ("E", 13), ("F", 18), ("G", 13), ("H", 15)]:
        ws_band.column_dimensions[col_l].width = w

    clear_metadata(wb)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX.name} ({OUT_XLSX.stat().st_size:,} bytes) with {len(df):,} backing rows.")


if __name__ == "__main__":
    main()
