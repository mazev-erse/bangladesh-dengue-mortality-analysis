"""
Generate a dedicated, formula-driven Excel workbook containing all 8 native Excel charts
matching Dengue_November_2026_Assignment_Outline_Report.docx.

Charts included:
  Figure 1 (GroupA_Division_Pie)  : Division-only Pie Chart (all 8 divisions)
  Figure 2 (GroupA_District_Bar)  : District-wise Bar Chart (19 affected districts, %rf)
  Figure 3 (GroupB_Sector_Charts) : Group B Category-wise Bar Chart (Govt vs Private vs Outside DMA)
  Figure 4 (GroupB_Sector_Charts) : Group B Category-wise Pie Chart (Hospital Sector & Area)
  Figure 5 (GroupB_Dhaka_NS_Pie)  : Dhaka South (DSCC) vs. Dhaka North (DNCC) Pie Chart
  Figure 6 (Quant_Charts)         : Histogram (5 equal class intervals, touching bars)
  Figure 7 (Quant_Charts)         : Frequency Polygon (midpoints with zero-anchored tails)
  Figure 8 (Quant_Charts)         : Ogive (Less-Than Cumulative Frequency Curve)

Input : Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx
Output: Dengue_November_2026_Charts.xlsx
"""

import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import PieChart, BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint

from generate_assignment_outline_report import load_dataset

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_XLSX = os.path.join(BASE_DIR, "Dengue_November_2026_Charts.xlsx")

# Styling palette (matches Word report)
NAVY = "1B365D"
BLUE = "2E75B6"
TEAL = "2E86AB"
ORANGE = "D95F02"
GREEN = "1B9E77"
LIME = "66A61E"
PURPLE = "7570B3"
PINK = "E7298A"
GOLD = "B8860B"
SLATE = "64748B"
MUTED = "94A3B8"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_SUBHDR = PatternFill("solid", fgColor="E8EFF7")
FILL_ZEBRA = PatternFill("solid", fgColor="F7FAFC")
FILL_TOTAL = PatternFill("solid", fgColor="DCE6F2")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color=NAVY)
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="475569")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_CELL = Font(name="Calibri", size=10, color="1E293B")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="1E293B")
FONT_TOTAL = Font(name="Calibri", size=10, bold=True, color=NAVY)

THIN_SIDE = Side(style="thin", color="CBD5E1")
MED_NAVY = Side(style="medium", color=NAVY)
BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=MED_NAVY, bottom=MED_NAVY)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")


def setup_sheet_header(ws, title, subtitle, max_col=6):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 8


def style_table_header(ws, row_idx, headers, aligns):
    ws.row_dimensions[row_idx].height = 24
    for ci, (h, al) in enumerate(zip(headers, aligns), start=1):
        cell = ws.cell(row_idx, ci, h)
        cell.font = FONT_HDR
        cell.fill = FILL_NAVY
        cell.alignment = al
        cell.border = BORDER_DATA


def set_col_widths(ws, widths):
    for ci, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w


def make_data_labels(show_val=False, show_pct=False, show_leader=False, num_fmt=None):
    dl = DataLabelList()
    dl.showLegendKey = False
    dl.showSerName = False
    dl.showCatName = False
    dl.showVal = show_val
    dl.showPercent = show_pct
    dl.showLeaderLines = show_leader
    if num_fmt:
        dl.numFmt = num_fmt
    return dl


def finalize_chart_layout(chart, has_axes=False):
    if chart.title is not None:
        chart.title.overlay = False
    if chart.legend is not None:
        chart.legend.overlay = False
    if has_axes:
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.tickLblPos = "low"
        chart.y_axis.tickLblPos = "low"
        if chart.x_axis.title is not None:
            chart.x_axis.title.overlay = False
        if chart.y_axis.title is not None:
            chart.y_axis.title.overlay = False


def apply_slice_colors(series, hex_colors, explode_first=False):
    for idx, col_hex in enumerate(hex_colors):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = col_hex
        pt.graphicalProperties.line.solidFill = "FFFFFF"
        pt.graphicalProperties.line.width = 19050  # ~1.5 pt
        if explode_first and idx == 0:
            pt.explosion = 6
        series.data_points.append(pt)


def build_overview_sheet(wb, data):
    ws = wb.active
    ws.title = "Overview"
    setup_sheet_header(
        ws,
        "STA102 Dengue Data Analysis — Native Excel Charts Workbook",
        "Bangladesh Dengue Mortality Surveillance (November 1–25, 2026)  |  Total National Deaths: n = 107  |  Dhaka District: n = 60",
        max_col=5,
    )

    headers = ["Figure", "Sheet Name", "Chart Type", "Section / Group", "Description"]
    aligns = [ALIGN_CENTER, ALIGN_LEFT, ALIGN_CENTER, ALIGN_LEFT, ALIGN_LEFT]
    style_table_header(ws, 4, headers, aligns)

    rows = [
        ("Figure 1", "GroupA_Division_Pie", "Pie Chart", "Section 2 — Group A", "Division-only share of national dengue deaths across all 8 divisions (n = 107)"),
        ("Figure 2", "GroupA_District_Bar", "Bar / Column Chart", "Section 2 — Group A", "District-wise % Relative Frequency across the 19 mortality-reporting districts"),
        ("Figure 3", "GroupB_Sector_Charts", "Bar / Column Chart", "Section 2 — Group B", "Category-wise dengue deaths: Government vs. Private Hospitals vs. Outside DMA (n = 60)"),
        ("Figure 4", "GroupB_Sector_Charts", "Pie Chart", "Section 2 — Group B", "Proportional share of Dhaka mortality by hospital sector & area (n = 60)"),
        ("Figure 5", "GroupB_Dhaka_NS_Pie", "Pie Chart", "Section 2 — Group B", "Dhaka South (DSCC: 44, 73.33%) vs. Dhaka North (DNCC: 16, 26.67%) pie chart"),
        ("Figure 6", "Quant_Charts", "Histogram", "Section 3 — Quantitative", "Grouped dengue deaths across 5 equal class intervals (0–12 to 52–64, touching bars)"),
        ("Figure 7", "Quant_Charts", "Frequency Polygon", "Section 3 — Quantitative", "Frequency polygon plotted at class midpoints (6, 19, 32, 45, 58) with zero-anchored tails"),
        ("Figure 8", "Quant_Charts", "Ogive", "Section 3 — Quantitative", "Less-than cumulative frequency curve across upper class boundaries (-0.5 to 64.5)"),
    ]

    for idx, rvals in enumerate(rows, start=5):
        ws.row_dimensions[idx].height = 30
        fill = FILL_ZEBRA if idx % 2 == 0 else None
        for ci, (val, al) in enumerate(zip(rvals, aligns), start=1):
            c = ws.cell(idx, ci, val)
            c.font = FONT_BOLD if ci == 1 else FONT_CELL
            c.alignment = al
            c.border = BORDER_DATA
            if fill:
                c.fill = fill

    # Summary counts block
    ws.cell(15, 1, "Chart Type Summary").font = Font(name="Calibri", size=11, bold=True, color=NAVY)
    style_table_header(ws, 16, ["Chart Type", "Count"], [ALIGN_LEFT, ALIGN_CENTER])
    summary_rows = [
        ("Pie Charts", 3),
        ("Bar / Column Charts", 2),
        ("Histogram", 1),
        ("Frequency Polygon", 1),
        ("Ogive (Cumulative Curve)", 1),
    ]
    for offset, (ctype, cnt) in enumerate(summary_rows):
        r = 17 + offset
        ws.row_dimensions[r].height = 24
        c1 = ws.cell(r, 1, ctype)
        c2 = ws.cell(r, 2, cnt)
        c1.font, c2.font = FONT_CELL, FONT_CELL
        c1.alignment, c2.alignment = ALIGN_LEFT, ALIGN_CENTER
        c1.border, c2.border = BORDER_DATA, BORDER_DATA
        if r % 2 == 0:
            c1.fill = FILL_ZEBRA
            c2.fill = FILL_ZEBRA

    r_tot = 17 + len(summary_rows)
    ws.row_dimensions[r_tot].height = 24
    ct1 = ws.cell(r_tot, 1, "Total Charts")
    ct2 = ws.cell(r_tot, 2, f"=SUM(B17:B{r_tot - 1})")
    ct1.font, ct2.font = FONT_TOTAL, FONT_TOTAL
    ct1.alignment, ct2.alignment = ALIGN_LEFT, ALIGN_CENTER
    ct1.fill, ct2.fill = FILL_TOTAL, FILL_TOTAL
    ct1.border, ct2.border = BORDER_TOTAL, BORDER_TOTAL

    set_col_widths(ws, [26, 24, 22, 24, 72])


def build_group_a_division_pie_sheet(wb, data):
    ws = wb.create_sheet("GroupA_Division_Pie")
    setup_sheet_header(
        ws,
        "Figure 1: Division-Wise Share of Dengue Deaths (All 8 Divisions)",
        "Group A — Qualitative Data Analysis  |  DGHS Surveillance Data (Nov 1–25, 2026)  |  n = 107 Deaths",
        max_col=6,
    )

    headers = ["Division", "Districts", "Active Districts", "Dengue Deaths (f)", "Relative Frequency", "% Relative Frequency"]
    aligns = [ALIGN_LEFT, ALIGN_CENTER, ALIGN_CENTER, ALIGN_RIGHT, ALIGN_RIGHT, ALIGN_RIGHT]
    style_table_header(ws, 4, headers, aligns)

    div_summary = data["division_summary"]
    start_row = 5
    end_row = start_row + len(div_summary) - 1
    tot_row = end_row + 1

    for i, d in enumerate(div_summary):
        r = start_row + i
        ws.row_dimensions[r].height = 20
        vals = [
            f"{d['division']} Division",
            d["num_districts"],
            d["active_districts"],
            d["deaths"],
            f"=D{r}/$D${tot_row}",
            f"=E{r}",
        ]
        fmts = [None, "#,##0", "#,##0", "#,##0", "0.0000", "0.00%"]
        for ci, (v, al, nf) in enumerate(zip(vals, aligns, fmts), start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_BOLD if ci == 1 else FONT_CELL
            c.alignment = al
            c.border = BORDER_DATA
            if nf:
                c.number_format = nf
            if i % 2 == 1:
                c.fill = FILL_ZEBRA

    ws.row_dimensions[tot_row].height = 22
    tot_vals = [
        "Total (All 8 Divisions)",
        f"=SUM(B{start_row}:B{end_row})",
        f"=SUM(C{start_row}:C{end_row})",
        f"=SUM(D{start_row}:D{end_row})",
        f"=SUM(E{start_row}:E{end_row})",
        f"=SUM(F{start_row}:F{end_row})",
    ]
    tot_fmts = [None, "#,##0", "#,##0", "#,##0", "0.0000", "0.00%"]
    for ci, (v, al, nf) in enumerate(zip(tot_vals, aligns, tot_fmts), start=1):
        c = ws.cell(tot_row, ci, v)
        c.font = FONT_TOTAL
        c.alignment = al
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if nf:
            c.number_format = nf

    # Native Excel Pie Chart
    pie = PieChart()
    pie.title = "Figure 1: Division-Wise Share of Dengue Deaths (All 8 Divisions, n = 107)"
    pie.style = 10
    pie.width = 20
    pie.height = 13

    data_ref = Reference(ws, min_col=4, min_row=4, max_row=end_row)
    cats_ref = Reference(ws, min_col=1, min_row=start_row, max_row=end_row)
    pie.add_data(data_ref, titles_from_data=True)
    pie.set_categories(cats_ref)

    div_hex_map = {
        "Dhaka": NAVY,
        "Chattogram": ORANGE,
        "Mymensingh": TEAL,
        "Khulna": GREEN,
        "Barishal": LIME,
        "Rajshahi": PURPLE,
        "Rangpur": PINK,
        "Sylhet": GOLD,
    }
    slice_colors = [div_hex_map[d["division"]] for d in div_summary]
    apply_slice_colors(pie.series[0], slice_colors, explode_first=True)

    pie.dataLabels = make_data_labels(show_val=False, show_pct=True, show_leader=True, num_fmt="0.0%")
    pie.legend.position = "r"
    finalize_chart_layout(pie, has_axes=False)

    ws.add_chart(pie, "H4")
    set_col_widths(ws, [24, 11, 16, 18, 18, 20])


def build_group_a_district_bar_sheet(wb, data):
    ws = wb.create_sheet("GroupA_District_Bar")
    setup_sheet_header(
        ws,
        "Figure 2: District-Wise Bar Chart (% Relative Frequency of Dengue Deaths)",
        "Group A — 19 Mortality-Reporting Districts Ranked by %rf (Remaining 45 Districts = 0 Deaths, 0.00%)  |  n = 107",
        max_col=5,
    )

    headers = ["Rank", "Division", "District (Zilla)", "Dengue Deaths (f)", "% Relative Frequency"]
    aligns = [ALIGN_CENTER, ALIGN_LEFT, ALIGN_LEFT, ALIGN_RIGHT, ALIGN_RIGHT]
    style_table_header(ws, 4, headers, aligns)

    active = sorted([d for d in data["districts"] if d["deaths"] > 0], key=lambda d: (-d["deaths"], d["sl"]))
    start_row = 5
    end_active_row = start_row + len(active) - 1
    zero_summary_row = end_active_row + 1
    tot_row = zero_summary_row + 1

    for i, d in enumerate(active):
        r = start_row + i
        ws.row_dimensions[r].height = 19
        vals = [i + 1, d["division"], d["district"], d["deaths"], f"=D{r}/$D${tot_row}"]
        fmts = ["0", None, None, "#,##0", "0.00%"]
        for ci, (v, al, nf) in enumerate(zip(vals, aligns, fmts), start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_BOLD if i == 0 else FONT_CELL
            c.alignment = al
            c.border = BORDER_DATA
            if nf:
                c.number_format = nf
            if i % 2 == 1:
                c.fill = FILL_ZEBRA

    # Summary row for 45 zero-death districts
    ws.row_dimensions[zero_summary_row].height = 20
    z_vals = ["—", "All Divisions", "Remaining 45 Districts (0 deaths each)", 0, f"=D{zero_summary_row}/$D${tot_row}"]
    for ci, (v, al, nf) in enumerate(zip(z_vals, aligns, [None, None, None, "#,##0", "0.00%"]), start=1):
        c = ws.cell(zero_summary_row, ci, v)
        c.font = Font(name="Calibri", size=10, italic=True, color=SLATE)
        c.alignment = al
        c.border = BORDER_DATA
        if nf:
            c.number_format = nf

    ws.row_dimensions[tot_row].height = 22
    t_vals = ["", "All 8 Divisions", "Grand Total (64 Districts)", f"=SUM(D{start_row}:D{zero_summary_row})", f"=SUM(E{start_row}:E{zero_summary_row})"]
    for ci, (v, al, nf) in enumerate(zip(t_vals, aligns, [None, None, None, "#,##0", "0.00%"]), start=1):
        c = ws.cell(tot_row, ci, v)
        c.font = FONT_TOTAL
        c.alignment = al
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if nf:
            c.number_format = nf

    # Native Excel Horizontal Bar Chart (19 affected districts — prevents X-axis/label crowding)
    bar = BarChart()
    bar.type = "bar"
    bar.style = 10
    bar.title = "Figure 2: District-Wise Bar Chart (% Relative Frequency, 19 Affected Districts)"
    bar.y_axis.title = "District (Zilla)"
    bar.x_axis.title = "% Relative Frequency (%rf)"
    bar.y_axis.scaling.orientation = "maxMin"
    bar.legend = None
    bar.width = 22
    bar.height = 15

    data_ref = Reference(ws, min_col=5, min_row=4, max_row=end_active_row)
    cats_ref = Reference(ws, min_col=3, min_row=start_row, max_row=end_active_row)
    bar.add_data(data_ref, titles_from_data=True)
    bar.set_categories(cats_ref)
    bar.series[0].graphicalProperties.solidFill = BLUE
    bar.series[0].graphicalProperties.line.solidFill = NAVY

    bar.dataLabels = make_data_labels(show_val=True, show_pct=False, num_fmt="0.0%")
    finalize_chart_layout(bar, has_axes=True)

    ws.add_chart(bar, "G4")
    set_col_widths(ws, [8, 16, 36, 18, 22])


def build_group_b_sector_sheet(wb, data):
    ws = wb.create_sheet("GroupB_Sector_Charts")
    setup_sheet_header(
        ws,
        "Figures 3 & 4: Hospital & Dhaka Area Dengue Deaths (Bar Chart & Pie Chart)",
        "Group B — Government Hospitals vs. Private Hospitals vs. Dhaka District excl. DMA (n = 60 Deaths, 77 Entries)",
        max_col=5,
    )

    headers = ["Category", "Count (Observations)", "Dengue Deaths (f)", "Relative Frequency", "% Relative Frequency"]
    aligns = [ALIGN_LEFT, ALIGN_CENTER, ALIGN_RIGHT, ALIGN_RIGHT, ALIGN_RIGHT]
    style_table_header(ws, 4, headers, aligns)

    gb = data["group_b"]
    start_row = 5
    end_row = start_row + len(gb) - 1
    tot_row = end_row + 1

    for i, g in enumerate(gb):
        r = start_row + i
        ws.row_dimensions[r].height = 22
        vals = [g["category"], g["count_obs"], g["deaths"], f"=C{r}/$C${tot_row}", f"=D{r}"]
        fmts = [None, "#,##0", "#,##0", "0.0000", "0.00%"]
        for ci, (v, al, nf) in enumerate(zip(vals, aligns, fmts), start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_BOLD if ci == 1 else FONT_CELL
            c.alignment = al
            c.border = BORDER_DATA
            if nf:
                c.number_format = nf
            if i % 2 == 1:
                c.fill = FILL_ZEBRA

    ws.row_dimensions[tot_row].height = 22
    t_vals = [
        "Total (Dhaka District Entries)",
        f"=SUM(B{start_row}:B{end_row})",
        f"=SUM(C{start_row}:C{end_row})",
        f"=SUM(D{start_row}:D{end_row})",
        f"=SUM(E{start_row}:E{end_row})",
    ]
    for ci, (v, al, nf) in enumerate(zip(t_vals, aligns, [None, "#,##0", "#,##0", "0.0000", "0.00%"]), start=1):
        c = ws.cell(tot_row, ci, v)
        c.font = FONT_TOTAL
        c.alignment = al
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if nf:
            c.number_format = nf

    # Figure 3: Category-wise Bar Chart
    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = "Figure 3: Category-Wise Bar Chart — Hospital & Dhaka Area Deaths (n = 60)"
    bar.y_axis.title = "Dengue Deaths (f)"
    bar.x_axis.title = "Category"
    bar.legend = None
    bar.width = 17
    bar.height = 12

    bar_data = Reference(ws, min_col=3, min_row=4, max_row=end_row)
    bar_cats = Reference(ws, min_col=1, min_row=start_row, max_row=end_row)
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(bar_cats)
    apply_slice_colors(bar.series[0], [NAVY, ORANGE, SLATE], explode_first=False)
    bar.dataLabels = make_data_labels(show_val=True, show_pct=False, num_fmt="#,##0")
    finalize_chart_layout(bar, has_axes=True)

    ws.add_chart(bar, "A11")

    # Figure 4: Category-wise Pie Chart (plot non-zero slices to avoid colliding 0% label)
    pie = PieChart()
    pie.title = "Figure 4: Category-Wise Pie Chart — Hospital & Dhaka Area Deaths (n = 60)"
    pie.style = 10
    pie.width = 17
    pie.height = 12

    pie_data = Reference(ws, min_col=3, min_row=4, max_row=end_row - 1)
    pie_cats = Reference(ws, min_col=1, min_row=start_row, max_row=end_row - 1)
    pie.add_data(pie_data, titles_from_data=True)
    pie.set_categories(pie_cats)
    apply_slice_colors(pie.series[0], [NAVY, ORANGE], explode_first=True)
    pie.dataLabels = make_data_labels(show_val=True, show_pct=True, show_leader=True, num_fmt="0.0%")
    pie.legend.position = "b"
    finalize_chart_layout(pie, has_axes=False)

    ws.add_chart(pie, "F11")
    set_col_widths(ws, [46, 20, 18, 18, 20])


def build_group_b_dhaka_ns_pie_sheet(wb, data):
    ws = wb.create_sheet("GroupB_Dhaka_NS_Pie")
    setup_sheet_header(
        ws,
        "Figure 5: Dhaka South (DSCC) vs. Dhaka North (DNCC) Pie Chart",
        "Group B — Share of Dhaka District Dengue Deaths by City Corporation Zone (n = 60 Deaths, Nov 1–25, 2026)",
        max_col=5,
    )

    headers = ["Dhaka City Corporation Zone", "Listed Facilities", "Dengue Deaths (f)", "Relative Frequency", "% Relative Frequency"]
    aligns = [ALIGN_LEFT, ALIGN_CENTER, ALIGN_RIGHT, ALIGN_RIGHT, ALIGN_RIGHT]
    style_table_header(ws, 4, headers, aligns)

    zones = data["dhaka_zones"]
    start_row = 5
    end_row = start_row + len(zones) - 1
    tot_row = end_row + 1

    for i, z in enumerate(zones):
        r = start_row + i
        ws.row_dimensions[r].height = 22
        vals = [z["zone"], z["count_obs"], z["deaths"], f"=C{r}/$C${tot_row}", f"=D{r}"]
        fmts = [None, "#,##0", "#,##0", "0.0000", "0.00%"]
        for ci, (v, al, nf) in enumerate(zip(vals, aligns, fmts), start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_BOLD if ci == 1 else FONT_CELL
            c.alignment = al
            c.border = BORDER_DATA
            if nf:
                c.number_format = nf
            if i % 2 == 1:
                c.fill = FILL_ZEBRA

    ws.row_dimensions[tot_row].height = 22
    t_vals = [
        "Total (Dhaka District)",
        f"=SUM(B{start_row}:B{end_row})",
        f"=SUM(C{start_row}:C{end_row})",
        f"=SUM(D{start_row}:D{end_row})",
        f"=SUM(E{start_row}:E{end_row})",
    ]
    for ci, (v, al, nf) in enumerate(zip(t_vals, aligns, [None, "#,##0", "#,##0", "0.0000", "0.00%"]), start=1):
        c = ws.cell(tot_row, ci, v)
        c.font = FONT_TOTAL
        c.alignment = al
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if nf:
            c.number_format = nf

    # Supporting breakdown table of mortality-reporting hospitals by zone
    ws.cell(11, 1, "Mortality-Reporting Hospitals by City Corporation Zone").font = Font(name="Calibri", size=11, bold=True, color=NAVY)
    h_headers = ["Hospital Name", "Sector", "Zone", "Dengue Deaths (f)", "% of Dhaka Deaths"]
    h_aligns = [ALIGN_LEFT, ALIGN_LEFT, ALIGN_LEFT, ALIGN_RIGHT, ALIGN_RIGHT]
    style_table_header(ws, 12, h_headers, h_aligns)

    active_hosps = sorted([h for h in data["dhaka_rows"] if h["deaths"] > 0], key=lambda x: (-x["deaths"], x["hospital"]))
    for i, h in enumerate(active_hosps):
        r = 13 + i
        ws.row_dimensions[r].height = 20
        vals = [h["hospital"], h["category"], h["zone"], h["deaths"], f"=D{r}/$C${tot_row}"]
        fmts = [None, None, None, "#,##0", "0.00%"]
        for ci, (v, al, nf) in enumerate(zip(vals, h_aligns, fmts), start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_CELL
            c.alignment = al
            c.border = BORDER_DATA
            if nf:
                c.number_format = nf
            if i % 2 == 1:
                c.fill = FILL_ZEBRA

    # Figure 5: Native Excel Pie Chart (Dhaka South vs. Dhaka North; non-zero slices only)
    pie = PieChart()
    pie.title = "Figure 5: Dhaka South (DSCC) vs. Dhaka North (DNCC) Dengue Deaths (n = 60)"
    pie.style = 10
    pie.width = 19
    pie.height = 13

    data_ref = Reference(ws, min_col=3, min_row=4, max_row=end_row - 1)
    cats_ref = Reference(ws, min_col=1, min_row=start_row, max_row=end_row - 1)
    pie.add_data(data_ref, titles_from_data=True)
    pie.set_categories(cats_ref)
    apply_slice_colors(pie.series[0], [NAVY, TEAL], explode_first=True)

    pie.dataLabels = make_data_labels(show_val=True, show_pct=True, show_leader=True, num_fmt="0.0%")
    pie.legend.position = "r"
    finalize_chart_layout(pie, has_axes=False)

    ws.add_chart(pie, "G4")
    set_col_widths(ws, [42, 22, 24, 18, 20])


def build_quant_charts_sheet(wb, data):
    ws = wb.create_sheet("Quant_Charts")
    setup_sheet_header(
        ws,
        "Figures 6, 7 & 8: Quantitative Data Analysis (Histogram, Frequency Polygon & Ogive)",
        "5 Equal Class Intervals (Width = 13; 0–12 to 52–64) Across All 64 Zillas  |  Total Deaths: n = 107",
        max_col=8,
    )

    headers = [
        "Deaths Interval",
        "Midpoint",
        "Upper Boundary",
        "Count Zilla",
        "Frequency (Deaths)",
        "Relative Frequency",
        "% Relative Frequency",
        "Cumulative Frequency",
    ]
    aligns = [
        ALIGN_CENTER, ALIGN_CENTER, ALIGN_CENTER, ALIGN_CENTER,
        ALIGN_RIGHT, ALIGN_RIGHT, ALIGN_RIGHT, ALIGN_RIGHT,
    ]
    style_table_header(ws, 4, headers, aligns)

    qrows = data["quant_rows"]
    start_row = 5
    end_row = start_row + len(qrows) - 1
    tot_row = end_row + 1

    for i, q in enumerate(qrows):
        r = start_row + i
        ws.row_dimensions[r].height = 20
        cum_formula = f"=E{r}" if i == 0 else f"=H{r - 1}+E{r}"
        vals = [
            q["label"],
            q["mid"],
            q["b_hi"],
            q["count_zilla"],
            q["freq"],
            f"=E{r}/$E${tot_row}",
            f"=F{r}",
            cum_formula,
        ]
        fmts = [None, "0", "0.0", "#,##0", "#,##0", "0.0000", "0.00%", "#,##0"]
        for ci, (v, al, nf) in enumerate(zip(vals, aligns, fmts), start=1):
            c = ws.cell(r, ci, v)
            c.font = FONT_BOLD if q["freq"] > 0 else FONT_CELL
            c.alignment = al
            c.border = BORDER_DATA
            if nf:
                c.number_format = nf
            if i % 2 == 1:
                c.fill = FILL_ZEBRA

    ws.row_dimensions[tot_row].height = 22
    t_vals = [
        "Total (5 Classes)",
        "—",
        "—",
        f"=SUM(D{start_row}:D{end_row})",
        f"=SUM(E{start_row}:E{end_row})",
        f"=SUM(F{start_row}:F{end_row})",
        f"=SUM(G{start_row}:G{end_row})",
        f"=H{end_row}",
    ]
    t_fmts = [None, None, None, "#,##0", "#,##0", "0.0000", "0.00%", "#,##0"]
    for ci, (v, al, nf) in enumerate(zip(t_vals, aligns, t_fmts), start=1):
        c = ws.cell(tot_row, ci, v)
        c.font = FONT_TOTAL
        c.alignment = al
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        if nf:
            c.number_format = nf

    # Helper tables for zero-anchored Frequency Polygon and Ogive (cleanly placed below)
    ws.cell(12, 1, "Frequency Polygon Points (Zero-Anchored)").font = Font(name="Calibri", size=10, bold=True, color=NAVY)
    style_table_header(ws, 13, ["Midpoint", "Frequency (Deaths)"], [ALIGN_CENTER, ALIGN_RIGHT])
    poly_pts = [(-7, 0)] + [(q["mid"], f"=E{start_row + i}") for i, q in enumerate(qrows)] + [(71, 0)]
    for i, (mp, fv) in enumerate(poly_pts):
        r = 14 + i
        c1, c2 = ws.cell(r, 1, mp), ws.cell(r, 2, fv)
        c1.font, c2.font = FONT_CELL, FONT_CELL
        c1.alignment, c2.alignment = ALIGN_CENTER, ALIGN_RIGHT
        c1.border, c2.border = BORDER_DATA, BORDER_DATA
        c1.number_format, c2.number_format = "0", "#,##0"

    ws.cell(12, 4, "Ogive Points (Less-Than Cumulative)").font = Font(name="Calibri", size=10, bold=True, color=NAVY)
    style_table_header(ws, 13, ["Upper Boundary", "Cumulative Deaths"], [ALIGN_CENTER, ALIGN_RIGHT])
    # Shift headers to columns 4 and 5
    ws.cell(13, 1, "Midpoint")  # restore col 1..2
    ws.cell(13, 2, "Frequency (Deaths)")
    for ci, (h, al) in enumerate(zip(["Upper Boundary", "Cumulative Deaths"], [ALIGN_CENTER, ALIGN_RIGHT]), start=4):
        c = ws.cell(13, ci, h)
        c.font = FONT_HDR
        c.fill = FILL_NAVY
        c.alignment = al
        c.border = BORDER_DATA

    ogive_pts = [(-0.5, 0)] + [(q["b_hi"], f"=H{start_row + i}") for i, q in enumerate(qrows)]
    for i, (ub, cv) in enumerate(ogive_pts):
        r = 14 + i
        c1, c2 = ws.cell(r, 4, ub), ws.cell(r, 5, cv)
        c1.font, c2.font = FONT_CELL, FONT_CELL
        c1.alignment, c2.alignment = ALIGN_CENTER, ALIGN_RIGHT
        c1.border, c2.border = BORDER_DATA, BORDER_DATA
        c1.number_format, c2.number_format = "0.0", "#,##0"

    # Figure 6: Histogram (touching bars via gapWidth = 0)
    hist = BarChart()
    hist.type = "col"
    hist.style = 10
    hist.gapWidth = 0
    hist.title = "Figure 6: Histogram of Grouped Dengue Deaths (5 Equal Class Intervals)"
    hist.x_axis.title = "Deaths Class Interval"
    hist.y_axis.title = "Frequency (Dengue Deaths)"
    hist.legend = None
    hist.width = 18
    hist.height = 11

    h_data = Reference(ws, min_col=5, min_row=4, max_row=end_row)
    h_cats = Reference(ws, min_col=1, min_row=start_row, max_row=end_row)
    hist.add_data(h_data, titles_from_data=True)
    hist.set_categories(h_cats)
    hist.series[0].graphicalProperties.solidFill = BLUE
    hist.series[0].graphicalProperties.line.solidFill = NAVY
    hist.series[0].graphicalProperties.line.width = 12700
    hist.dataLabels = make_data_labels(show_val=True, show_pct=False, num_fmt="#,##0")
    finalize_chart_layout(hist, has_axes=True)

    ws.add_chart(hist, "A23")

    # Figure 7: Frequency Polygon
    poly = LineChart()
    poly.style = 10
    poly.title = "Figure 7: Frequency Polygon (Class Midpoints with Zero-Anchored Tails)"
    poly.x_axis.title = "Class Midpoints"
    poly.y_axis.title = "Frequency (Dengue Deaths)"
    poly.legend = None
    poly.width = 18
    poly.height = 11

    p_data = Reference(ws, min_col=2, min_row=13, max_row=13 + len(poly_pts))
    p_cats = Reference(ws, min_col=1, min_row=14, max_row=13 + len(poly_pts))
    poly.add_data(p_data, titles_from_data=True)
    poly.set_categories(p_cats)
    s_poly = poly.series[0]
    s_poly.graphicalProperties.line.solidFill = ORANGE
    s_poly.graphicalProperties.line.width = 25400
    s_poly.marker.symbol = "circle"
    s_poly.marker.size = 7
    s_poly.marker.graphicalProperties.solidFill = NAVY
    poly.dataLabels = make_data_labels(show_val=True, show_pct=False, num_fmt="#,##0")
    finalize_chart_layout(poly, has_axes=True)

    ws.add_chart(poly, "F23")

    # Figure 8: Ogive
    ogive = LineChart()
    ogive.style = 10
    ogive.title = "Figure 8: Ogive (Less-Than Cumulative Frequency Curve)"
    ogive.x_axis.title = "Upper Class Boundaries"
    ogive.y_axis.title = "Cumulative Frequency (Deaths)"
    ogive.legend = None
    ogive.width = 20
    ogive.height = 11

    o_data = Reference(ws, min_col=5, min_row=13, max_row=13 + len(ogive_pts))
    o_cats = Reference(ws, min_col=4, min_row=14, max_row=13 + len(ogive_pts))
    ogive.add_data(o_data, titles_from_data=True)
    ogive.set_categories(o_cats)
    s_ogive = ogive.series[0]
    s_ogive.graphicalProperties.line.solidFill = NAVY
    s_ogive.graphicalProperties.line.width = 25400
    s_ogive.marker.symbol = "square"
    s_ogive.marker.size = 7
    s_ogive.marker.graphicalProperties.solidFill = BLUE
    ogive.dataLabels = make_data_labels(show_val=True, show_pct=False, num_fmt="#,##0")
    finalize_chart_layout(ogive, has_axes=True)

    ws.add_chart(ogive, "A45")

    set_col_widths(ws, [20, 14, 16, 16, 20, 18, 20, 22])


def build_dashboard_sheet(wb):
    """Create Sheet 1 ('All_Charts_Dashboard') displaying all 8 native Excel charts in a 2-column grid."""
    from copy import deepcopy

    dash = wb.create_sheet("All_Charts_Dashboard", 0)
    dash.views.sheetView[0].showGridLines = False
    setup_sheet_header(
        dash,
        "STA102 Dengue Data Analysis — All 8 Charts Dashboard (Nov 1–25, 2026)",
        "All 8 native, formula-driven Excel charts in one view  |  See individual tabs at the bottom for full backing data tables",
        max_col=18,
    )

    chart_sources = [
        ("GroupA_Division_Pie", 0, "A4"),
        ("GroupA_District_Bar", 0, "K4"),
        ("GroupB_Sector_Charts", 0, "A32"),
        ("GroupB_Sector_Charts", 1, "K32"),
        ("GroupB_Dhaka_NS_Pie", 0, "A60"),
        ("Quant_Charts", 0, "K60"),
        ("Quant_Charts", 1, "A88"),
        ("Quant_Charts", 2, "K88"),
    ]

    for sheet_name, chart_idx, anchor in chart_sources:
        src_chart = wb[sheet_name]._charts[chart_idx]
        cloned = deepcopy(src_chart)
        cloned.width = 19.5
        cloned.height = 13.0
        dash.add_chart(cloned, anchor)

    for col in range(1, 22):
        dash.column_dimensions[get_column_letter(col)].width = 10


def main():
    data = load_dataset()
    wb = openpyxl.Workbook()

    build_overview_sheet(wb, data)
    build_group_a_division_pie_sheet(wb, data)
    build_group_a_district_bar_sheet(wb, data)
    build_group_b_sector_sheet(wb, data)
    build_group_b_dhaka_ns_pie_sheet(wb, data)
    build_quant_charts_sheet(wb, data)
    build_dashboard_sheet(wb)

    wb.save(OUT_XLSX)
    print("Generated Excel charts workbook:", OUT_XLSX)


if __name__ == "__main__":
    main()
