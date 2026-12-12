import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime
import csv

# Styles & Palette
font_title = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
font_subtitle = Font(name="Calibri", size=11, italic=True, color="D9E1F2")
font_sec_hdr = Font(name="Calibri", size=12, bold=True, color="1B365D")
font_tbl_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
font_bold = Font(name="Calibri", size=11, bold=True, color="000000")
font_data = Font(name="Calibri", size=11, bold=False, color="000000")
font_total = Font(name="Calibri", size=11, bold=True, color="000000")
font_kpi_num = Font(name="Calibri", size=20, bold=True, color="1B365D")
font_kpi_label = Font(name="Calibri", size=10, bold=True, color="595959")

fill_navy = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
fill_blue_hdr = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
fill_sub_hdr = PatternFill(start_color="41719C", end_color="41719C", fill_type="solid")
fill_sec_accent = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
fill_zebra = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
fill_total = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
fill_card = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

thin_gray = Side(style="thin", color="D9D9D9")
thick_bottom = Side(style="medium", color="1B365D")
double_bottom = Side(style="double", color="1B365D")

border_cell = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)
border_header = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thick_bottom)
border_total = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=double_bottom)

align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
align_left = Alignment(horizontal="left", vertical="center")
align_right = Alignment(horizontal="right", vertical="center")

NUM_DAYS = 25  # November 1 to November 25, 2026

# Load updated November data workbook
raw_wb = openpyxl.load_workbook("Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx")
raw_ws = raw_wb.active

# Create new workbook
wb = openpyxl.Workbook()
wb.remove(wb.active)

# -------------------------------------------------------------
# 1. SHEET: Executive_Dashboard
# -------------------------------------------------------------
ws_dash = wb.create_sheet(title="Executive_Dashboard")
ws_dash.views.sheetView[0].showGridLines = True

ws_dash.merge_cells("A1:K1")
ws_dash["A1"] = "STA102: BIOSTATISTICS & SURVEILLANCE DATA ANALYSIS"
ws_dash["A1"].font = font_title
ws_dash["A1"].fill = fill_navy
ws_dash["A1"].alignment = align_center

ws_dash.merge_cells("A2:K2")
ws_dash["A2"] = "Directorate General of Health Services (DGHS) - Dengue Mortality & Case Analysis (November 1-25, 2026)"
ws_dash["A2"].font = font_subtitle
ws_dash["A2"].fill = fill_navy
ws_dash["A2"].alignment = align_center
ws_dash.row_dimensions[1].height = 28
ws_dash.row_dimensions[2].height = 20

# KPI Cards (dynamically linked)
ws_dash.merge_cells("B4:C4")
ws_dash["B4"] = "TOTAL MORTALITY (25-DAY)"
ws_dash["B4"].font = font_kpi_label
ws_dash["B4"].alignment = align_center
ws_dash["B4"].fill = fill_sec_accent

ws_dash.merge_cells("B5:C6")
ws_dash["B5"] = "=Time_Series_&_Trends!C31"
ws_dash["B5"].font = font_kpi_num
ws_dash["B5"].number_format = "#,##0"
ws_dash["B5"].alignment = align_center
ws_dash["B5"].fill = fill_card

ws_dash.merge_cells("D4:E4")
ws_dash["D4"] = "DAILY MEAN DEATHS (x̄)"
ws_dash["D4"].font = font_kpi_label
ws_dash["D4"].alignment = align_center
ws_dash["D4"].fill = fill_sec_accent

ws_dash.merge_cells("D5:E6")
ws_dash["D5"] = "=AVERAGE(Time_Series_&_Trends!C6:C30)"
ws_dash["D5"].font = font_kpi_num
ws_dash["D5"].number_format = "0.00"
ws_dash["D5"].alignment = align_center
ws_dash["D5"].fill = fill_card

ws_dash.merge_cells("F4:G4")
ws_dash["F4"] = "DHAKA DIVISION SHARE (%)"
ws_dash["F4"].font = font_kpi_label
ws_dash["F4"].alignment = align_center
ws_dash["F4"].fill = fill_sec_accent

ws_dash.merge_cells("F5:G6")
ws_dash["F5"] = "=Division_Mortality_Matrix!AD5"
ws_dash["F5"].font = font_kpi_num
ws_dash["F5"].number_format = "0.0%"
ws_dash["F5"].alignment = align_center
ws_dash["F5"].fill = fill_card

ws_dash.merge_cells("H4:I4")
ws_dash["H4"] = "MAX IN SINGLE DAY"
ws_dash["H4"].font = font_kpi_label
ws_dash["H4"].alignment = align_center
ws_dash["H4"].fill = fill_sec_accent

ws_dash.merge_cells("H5:I6")
ws_dash["H5"] = "=MAX(Time_Series_&_Trends!C6:C30)"
ws_dash["H5"].font = font_kpi_num
ws_dash["H5"].number_format = "#,##0"
ws_dash["H5"].alignment = align_center
ws_dash["H5"].fill = fill_card

for r in range(4, 7):
    for c in range(2, 10):
        ws_dash.cell(row=r, column=c).border = border_cell

# Section 1: Executive Findings Table
ws_dash.merge_cells("B8:J8")
ws_dash["B8"] = "1. Epidemiological & Statistical Executive Summary (Nov 1-25, 2026)"
ws_dash["B8"].font = font_sec_hdr
ws_dash["B8"].fill = fill_sec_accent
ws_dash.row_dimensions[8].height = 22

summary_bullets = [
    ("Study Period", "November 1, 2026 to November 25, 2026 (25 consecutive observation days from official DGHS bulletins)."),
    ("Cumulative National Burden", "107 dengue-attributed deaths (80 in Nov 1-15 + 27 in Nov 16-25); cumulative YTD cases reached 177,137 (526 YTD deaths)."),
    ("Geographic Concentration", "Dhaka Division accounts for 64.5% (69/107) of national deaths, demonstrating sustained regional centralization."),
    ("Dhaka Metropolitan Epicenter", "Within Dhaka Division, 60 deaths (87.0%) occurred in Dhaka Metropolitan City hospitals and 9 in outside districts."),
    ("Facility Level Pareto Pattern", "DMCH (21), Kurmitola General (13), Mugda MCH (10), and SSMC Mitford (9) account for 88.3% (53/60) of Dhaka hospital deaths."),
    ("Public vs. Private Disparity", "Government/Autonomous hospitals treated 95.0% (57/60) of Dhaka fatal cases; Private hospitals accounted for 5.0% (3/60)."),
    ("Temporal Trajectory", "Mortality moderated during Nov 16-25 (27 deaths, avg 2.70/day) compared to Nov 1-15 (80 deaths, avg 5.33/day)."),
    ("Outside Dhaka Distribution", "Chattogram led outside Dhaka with 11 deaths (10.3%), followed by Mymensingh (9) and Khulna (9) at 8.4% each.")
]

r_cur = 9
for metric, text in summary_bullets:
    ws_dash.cell(row=r_cur, column=2, value=metric).font = font_bold
    ws_dash.cell(row=r_cur, column=2).alignment = align_left
    ws_dash.cell(row=r_cur, column=2).fill = fill_zebra if r_cur % 2 == 1 else PatternFill(fill_type=None)
    ws_dash.cell(row=r_cur, column=2).border = border_cell

    ws_dash.merge_cells(f"C{r_cur}:J{r_cur}")
    ws_dash.cell(row=r_cur, column=3, value=text).font = font_data
    ws_dash.cell(row=r_cur, column=3).alignment = align_left
    ws_dash.cell(row=r_cur, column=3).border = border_cell
    for col_idx in range(4, 11):
        ws_dash.cell(row=r_cur, column=col_idx).border = border_cell
        if r_cur % 2 == 1:
            ws_dash.cell(row=r_cur, column=col_idx).fill = fill_zebra
    ws_dash.row_dimensions[r_cur].height = 20
    r_cur += 1

# Section 2: Regional Share Quick Matrix (dynamically linked to Division_Mortality_Matrix)
r_cur += 1
ws_dash.merge_cells(f"B{r_cur}:J{r_cur}")
ws_dash["B" + str(r_cur)] = "2. Regional Mortality Burden Summary (8 Administrative Divisions, Nov 1-25)"
ws_dash["B" + str(r_cur)].font = font_sec_hdr
ws_dash["B" + str(r_cur)].fill = fill_sec_accent
ws_dash.row_dimensions[r_cur].height = 22

r_cur += 1
hdr_dash_div = ["Rank", "Division", "Total Deaths", "National Share (%)", "Daily Average", "Max Single Day", "Mortality Level"]
ws_dash.row_dimensions[r_cur].height = 22
for c_i, h in enumerate(hdr_dash_div, start=2):
    cell = ws_dash.cell(row=r_cur, column=c_i, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_blue_hdr
    cell.alignment = align_center
    cell.border = border_header
ws_dash.merge_cells(f"H{r_cur}:J{r_cur}")
for c_i in range(9, 11):
    ws_dash.cell(row=r_cur, column=c_i).fill = fill_blue_hdr
    ws_dash.cell(row=r_cur, column=c_i).border = border_header

# Row mapping in Division_Mortality_Matrix:
# 5: Dhaka, 6: Mymensingh, 7: Chattogram, 8: Khulna, 9: Rajshahi, 10: Rangpur, 11: Barishal, 12: Sylhet
dash_div_rows = [
    (1, "Dhaka Division", 5, "Critical (Epicenter)"),
    (2, "Chattogram Division", 7, "Moderate-High"),
    (3, "Mymensingh Division", 6, "Moderate"),
    (4, "Khulna Division", 8, "Moderate"),
    (5, "Barishal Division", 11, "Low"),
    (6, "Rajshahi Division", 9, "Low"),
    (7, "Rangpur Division", 10, "Very Low"),
    (8, "Sylhet Division", 12, "Very Low"),
]

r_cur += 1
for rk, d_name, div_mat_r, lvl in dash_div_rows:
    ws_dash.cell(row=r_cur, column=2, value=rk).alignment = align_center
    ws_dash.cell(row=r_cur, column=3, value=d_name).alignment = align_left
    ws_dash.cell(row=r_cur, column=4, value=f"=Division_Mortality_Matrix!AC{div_mat_r}").alignment = align_right
    ws_dash.cell(row=r_cur, column=4).number_format = "#,##0"
    ws_dash.cell(row=r_cur, column=5, value=f"=Division_Mortality_Matrix!AD{div_mat_r}").alignment = align_right
    ws_dash.cell(row=r_cur, column=5).number_format = "0.0%"
    ws_dash.cell(row=r_cur, column=6, value=f"=Division_Mortality_Matrix!AE{div_mat_r}").alignment = align_right
    ws_dash.cell(row=r_cur, column=6).number_format = "0.00"
    ws_dash.cell(row=r_cur, column=7, value=f"=Division_Mortality_Matrix!AH{div_mat_r}").alignment = align_right
    ws_dash.cell(row=r_cur, column=7).number_format = "#,##0"
    ws_dash.cell(row=r_cur, column=8, value=lvl).alignment = align_center

    ws_dash.merge_cells(f"H{r_cur}:J{r_cur}")
    for col_idx in range(2, 11):
        cell = ws_dash.cell(row=r_cur, column=col_idx)
        cell.font = font_data
        cell.border = border_cell
        if rk % 2 == 1:
            cell.fill = fill_zebra
    ws_dash.row_dimensions[r_cur].height = 19
    r_cur += 1

# Total row (row 27)
ws_dash.cell(row=r_cur, column=2, value="").alignment = align_center
ws_dash.cell(row=r_cur, column=3, value="Total / National").alignment = align_left
ws_dash.cell(row=r_cur, column=4, value="=SUM(D19:D26)").alignment = align_right
ws_dash.cell(row=r_cur, column=4).number_format = "#,##0"
ws_dash.cell(row=r_cur, column=5, value="=SUM(E19:E26)").alignment = align_right
ws_dash.cell(row=r_cur, column=5).number_format = "0.0%"
ws_dash.cell(row=r_cur, column=6, value="=SUM(F19:F26)").alignment = align_right
ws_dash.cell(row=r_cur, column=6).number_format = "0.00"
ws_dash.cell(row=r_cur, column=7, value="=Division_Mortality_Matrix!AH13").alignment = align_right
ws_dash.cell(row=r_cur, column=7).number_format = "#,##0"
ws_dash.cell(row=r_cur, column=8, value="National Pooled").alignment = align_center
ws_dash.merge_cells(f"H{r_cur}:J{r_cur}")

for col_idx in range(2, 11):
    cell = ws_dash.cell(row=r_cur, column=col_idx)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total
ws_dash.row_dimensions[r_cur].height = 22

ws_dash.column_dimensions['A'].width = 4
ws_dash.column_dimensions['B'].width = 16
ws_dash.column_dimensions['C'].width = 24
ws_dash.column_dimensions['D'].width = 16
ws_dash.column_dimensions['E'].width = 18
ws_dash.column_dimensions['F'].width = 18
ws_dash.column_dimensions['G'].width = 16
ws_dash.column_dimensions['H'].width = 16
ws_dash.column_dimensions['I'].width = 16
ws_dash.column_dimensions['J'].width = 16

# -------------------------------------------------------------
# 2. SHEET: Descriptive_Statistics
# -------------------------------------------------------------
ws_stats = wb.create_sheet(title="Descriptive_Statistics")
ws_stats.views.sheetView[0].showGridLines = True

ws_stats.merge_cells("A1:G1")
ws_stats["A1"] = "STA102: UNIVARIATE DESCRIPTIVE STATISTICAL MEASURES"
ws_stats["A1"].font = font_title
ws_stats["A1"].fill = fill_navy
ws_stats["A1"].alignment = align_center

ws_stats.merge_cells("A2:G2")
ws_stats["A2"] = "Parametric, Non-Parametric & Dispersion Metrics for Daily Dengue Deaths (Nov 1-25, 2026)"
ws_stats["A2"].font = font_subtitle
ws_stats["A2"].fill = fill_navy
ws_stats["A2"].alignment = align_center
ws_stats.row_dimensions[1].height = 28
ws_stats.row_dimensions[2].height = 20

stat_tbl_headers = [
    "Statistical Parameter / Estimator",
    "Mathematical Symbol",
    "National Total Deaths (N=25)",
    "Dhaka Division Total (N=25)",
    "Dhaka City Hospitals (N=25)",
    "Dhaka Districts Outside City (N=25)",
    "All Other 7 Divisions Pooled (N=25)"
]

ws_stats.row_dimensions[4].height = 26
for c_i, h in enumerate(stat_tbl_headers, start=1):
    cell = ws_stats.cell(row=4, column=c_i, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_blue_hdr
    cell.alignment = align_center
    cell.border = border_header

stat_defs = [
    ("Sample Size (Days)", "N", "=COUNT(Time_Series_&_Trends!C6:C30)", "=COUNT(Time_Series_&_Trends!D6:D30)", "=COUNT(Time_Series_&_Trends!E6:E30)", "=COUNT(Time_Series_&_Trends!F6:F30)", "=COUNT(Time_Series_&_Trends!G6:G30)", "#,##0"),
    ("Total Mortality Sum", "∑ X", "=SUM(Time_Series_&_Trends!C6:C30)", "=SUM(Time_Series_&_Trends!D6:D30)", "=SUM(Time_Series_&_Trends!E6:E30)", "=SUM(Time_Series_&_Trends!F6:F30)", "=SUM(Time_Series_&_Trends!G6:G30)", "#,##0"),
    ("Arithmetic Mean", "x̄ = ∑X / N", "=AVERAGE(Time_Series_&_Trends!C6:C30)", "=AVERAGE(Time_Series_&_Trends!D6:D30)", "=AVERAGE(Time_Series_&_Trends!E6:E30)", "=AVERAGE(Time_Series_&_Trends!F6:F30)", "=AVERAGE(Time_Series_&_Trends!G6:G30)", "0.00"),
    ("Median (50th Percentile)", "Q2 / Med", "=MEDIAN(Time_Series_&_Trends!C6:C30)", "=MEDIAN(Time_Series_&_Trends!D6:D30)", "=MEDIAN(Time_Series_&_Trends!E6:E30)", "=MEDIAN(Time_Series_&_Trends!F6:F30)", "=MEDIAN(Time_Series_&_Trends!G6:G30)", "0.00"),
    ("Mode (Most Frequent)", "Mo", "=MODE.SNGL(Time_Series_&_Trends!C6:C30)", "=MODE.SNGL(Time_Series_&_Trends!D6:D30)", "=MODE.SNGL(Time_Series_&_Trends!E6:E30)", "=MODE.SNGL(Time_Series_&_Trends!F6:F30)", "=MODE.SNGL(Time_Series_&_Trends!G6:G30)", "#,##0"),
    ("Sample Standard Deviation", "s", "=STDEV.S(Time_Series_&_Trends!C6:C30)", "=STDEV.S(Time_Series_&_Trends!D6:D30)", "=STDEV.S(Time_Series_&_Trends!E6:E30)", "=STDEV.S(Time_Series_&_Trends!F6:F30)", "=STDEV.S(Time_Series_&_Trends!G6:G30)", "0.00"),
    ("Sample Variance", "s²", "=VAR.S(Time_Series_&_Trends!C6:C30)", "=VAR.S(Time_Series_&_Trends!D6:D30)", "=VAR.S(Time_Series_&_Trends!E6:E30)", "=VAR.S(Time_Series_&_Trends!F6:F30)", "=VAR.S(Time_Series_&_Trends!G6:G30)", "0.00"),
    ("Standard Error of Mean", "SE = s / √N", "=C10/SQRT(C5)", "=D10/SQRT(D5)", "=E10/SQRT(E5)", "=F10/SQRT(F5)", "=G10/SQRT(G5)", "0.00"),
    ("Minimum Deaths", "Min", "=MIN(Time_Series_&_Trends!C6:C30)", "=MIN(Time_Series_&_Trends!D6:D30)", "=MIN(Time_Series_&_Trends!E6:E30)", "=MIN(Time_Series_&_Trends!F6:F30)", "=MIN(Time_Series_&_Trends!G6:G30)", "#,##0"),
    ("Maximum Deaths", "Max", "=MAX(Time_Series_&_Trends!C6:C30)", "=MAX(Time_Series_&_Trends!D6:D30)", "=MAX(Time_Series_&_Trends!E6:E30)", "=MAX(Time_Series_&_Trends!F6:F30)", "=MAX(Time_Series_&_Trends!G6:G30)", "#,##0"),
    ("Range", "Max - Min", "=C14-C13", "=D14-D13", "=E14-E13", "=F14-F13", "=G14-G13", "#,##0"),
    ("First Quartile (25th)", "Q1", "=QUARTILE.INC(Time_Series_&_Trends!C6:C30, 1)", "=QUARTILE.INC(Time_Series_&_Trends!D6:D30, 1)", "=QUARTILE.INC(Time_Series_&_Trends!E6:E30, 1)", "=QUARTILE.INC(Time_Series_&_Trends!F6:F30, 1)", "=QUARTILE.INC(Time_Series_&_Trends!G6:G30, 1)", "0.00"),
    ("Third Quartile (75th)", "Q3", "=QUARTILE.INC(Time_Series_&_Trends!C6:C30, 3)", "=QUARTILE.INC(Time_Series_&_Trends!D6:D30, 3)", "=QUARTILE.INC(Time_Series_&_Trends!E6:E30, 3)", "=QUARTILE.INC(Time_Series_&_Trends!F6:F30, 3)", "=QUARTILE.INC(Time_Series_&_Trends!G6:G30, 3)", "0.00"),
    ("Interquartile Range", "IQR = Q3 - Q1", "=C17-C16", "=D17-D16", "=E17-E16", "=F17-F16", "=G17-G16", "0.00"),
    ("Coefficient of Variation", "CV = (s / x̄) * 100", "=C10/C7", "=D10/D7", "=E10/E7", "=F10/F7", "=G10/G7", "0.0%"),
    ("Sample Skewness", "Skew", "=SKEW(Time_Series_&_Trends!C6:C30)", "=SKEW(Time_Series_&_Trends!D6:D30)", "=SKEW(Time_Series_&_Trends!E6:E30)", "=SKEW(Time_Series_&_Trends!F6:F30)", "=SKEW(Time_Series_&_Trends!G6:G30)", "0.00"),
    ("Kurtosis", "Kurt", "=KURT(Time_Series_&_Trends!C6:C30)", "=KURT(Time_Series_&_Trends!D6:D30)", "=KURT(Time_Series_&_Trends!E6:E30)", "=KURT(Time_Series_&_Trends!F6:F30)", "=KURT(Time_Series_&_Trends!G6:G30)", "0.00"),
    ("Lower Outlier Fence", "Q1 - 1.5 * IQR", "=C16-1.5*C18", "=D16-1.5*D18", "=E16-1.5*E18", "=F16-1.5*F18", "=G16-1.5*G18", "0.00"),
    ("Upper Outlier Fence", "Q3 + 1.5 * IQR", "=C17+1.5*C18", "=D17+1.5*D18", "=E17+1.5*E18", "=F17+1.5*F18", "=G17+1.5*G18", "0.00")
]

for idx, (label, sym, f1, f2, f3, f4, f5, fmt) in enumerate(stat_defs, start=5):
    ws_stats.cell(row=idx, column=1, value=label).alignment = align_left
    ws_stats.cell(row=idx, column=2, value=sym).alignment = align_center
    ws_stats.cell(row=idx, column=3, value=f1).alignment = align_right
    ws_stats.cell(row=idx, column=4, value=f2).alignment = align_right
    ws_stats.cell(row=idx, column=5, value=f3).alignment = align_right
    ws_stats.cell(row=idx, column=6, value=f4).alignment = align_right
    ws_stats.cell(row=idx, column=7, value=f5).alignment = align_right

    ws_stats.row_dimensions[idx].height = 20
    row_fill = fill_zebra if idx % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_stats.cell(row=idx, column=c)
        cell.font = font_data
        cell.border = border_cell
        if row_fill.fill_type:
            cell.fill = row_fill
        if c >= 3:
            cell.number_format = fmt

ws_stats.column_dimensions['A'].width = 30
ws_stats.column_dimensions['B'].width = 18
ws_stats.column_dimensions['C'].width = 24
ws_stats.column_dimensions['D'].width = 24
ws_stats.column_dimensions['E'].width = 24
ws_stats.column_dimensions['F'].width = 28
ws_stats.column_dimensions['G'].width = 28

# -------------------------------------------------------------
# 3. SHEET: Division_Mortality_Matrix (25 Days: Cols D..AB, Summary Cols AC..AH)
# -------------------------------------------------------------
ws_div = wb.create_sheet(title="Division_Mortality_Matrix")
ws_div.views.sheetView[0].showGridLines = True

ws_div.merge_cells("A1:AH1")
ws_div["A1"] = "REGIONAL DENGUE MORTALITY BURDEN & DIVISION CROSS-TABULATION MATRIX"
ws_div["A1"].font = font_title
ws_div["A1"].fill = fill_navy
ws_div["A1"].alignment = align_center

ws_div.merge_cells("A2:AH2")
ws_div["A2"] = "Daily Division Mortality Distribution Across 25 Consecutive Days (November 1-25, 2026)"
ws_div["A2"].font = font_subtitle
ws_div["A2"].fill = fill_navy
ws_div["A2"].alignment = align_center
ws_div.row_dimensions[1].height = 28
ws_div.row_dimensions[2].height = 20

div_headers = (
    ["Sl", "Division Name (English)", "বিভাগের নাম (বাংলা)"]
    + [f"{d:02d}-Nov" for d in range(1, NUM_DAYS + 1)]
    + ["Total Deaths", "National Share", "Daily Mean (x̄)", "Daily Variance (s²)", "Daily SD (s)", "Max Day"]
)

ws_div.row_dimensions[4].height = 26
for c_i, h in enumerate(div_headers, start=1):
    cell = ws_div.cell(row=4, column=c_i, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_blue_hdr
    cell.alignment = align_center
    cell.border = border_header

div_rows_def = [
    (1, "Dhaka Division", "ঢাকা বিভাগ", "November_2026_Raw_Data", 3, 91),
    (2, "Mymensingh Division", "ময়মনসিংহ বিভাগ", "November_2026_Raw_Data", 93, 96),
    (3, "Chattogram Division", "চট্টগ্রাম বিভাগ", "November_2026_Raw_Data", 98, 108),
    (4, "Khulna Division", "খুলনা বিভাগ", "November_2026_Raw_Data", 110, 119),
    (5, "Rajshahi Division", "রাজশাহী বিভাগ", "November_2026_Raw_Data", 121, 128),
    (6, "Rangpur Division", "রংপুর বিভাগ", "November_2026_Raw_Data", 130, 137),
    (7, "Barishal Division", "বরিশাল বিভাগ", "November_2026_Raw_Data", 139, 144),
    (8, "Sylhet Division", "সিলেট বিভাগ", "November_2026_Raw_Data", 146, 149),
]

last_day_col = get_column_letter(3 + NUM_DAYS)  # AB (col 28)
tot_col_idx = 4 + NUM_DAYS                      # 29 -> AC

for r_offset, (s_no, d_en, d_bn, sht, r_st, r_end) in enumerate(div_rows_def, start=5):
    ws_div.cell(row=r_offset, column=1, value=s_no).alignment = align_center
    ws_div.cell(row=r_offset, column=2, value=d_en).alignment = align_left
    ws_div.cell(row=r_offset, column=3, value=d_bn).alignment = align_left

    for d in range(1, NUM_DAYS + 1):
        col_letter_raw = get_column_letter(4 + d)
        cell = ws_div.cell(row=r_offset, column=3 + d, value=f"=SUM({sht}!{col_letter_raw}{r_st}:{col_letter_raw}{r_end})")
        cell.alignment = align_right
        cell.number_format = "#,##0"

    cell_tot = ws_div.cell(row=r_offset, column=tot_col_idx, value=f"=SUM(D{r_offset}:{last_day_col}{r_offset})")
    cell_tot.alignment = align_right
    cell_tot.number_format = "#,##0"

    cell_sh = ws_div.cell(row=r_offset, column=tot_col_idx + 1, value=f"=AC{r_offset}/$AC$13")
    cell_sh.alignment = align_right
    cell_sh.number_format = "0.0%"

    cell_avg = ws_div.cell(row=r_offset, column=tot_col_idx + 2, value=f"=AVERAGE(D{r_offset}:{last_day_col}{r_offset})")
    cell_avg.alignment = align_right
    cell_avg.number_format = "0.00"

    cell_var = ws_div.cell(row=r_offset, column=tot_col_idx + 3, value=f"=VAR.S(D{r_offset}:{last_day_col}{r_offset})")
    cell_var.alignment = align_right
    cell_var.number_format = "0.00"

    cell_sd = ws_div.cell(row=r_offset, column=tot_col_idx + 4, value=f"=STDEV.S(D{r_offset}:{last_day_col}{r_offset})")
    cell_sd.alignment = align_right
    cell_sd.number_format = "0.00"

    cell_mx = ws_div.cell(row=r_offset, column=tot_col_idx + 5, value=f"=MAX(D{r_offset}:{last_day_col}{r_offset})")
    cell_mx.alignment = align_right
    cell_mx.number_format = "#,##0"

    ws_div.row_dimensions[r_offset].height = 20
    row_fill = fill_zebra if r_offset % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, tot_col_idx + 6):
        cell = ws_div.cell(row=r_offset, column=c)
        cell.font = font_data
        cell.border = border_cell
        if row_fill.fill_type:
            cell.fill = row_fill

# Grand Total Row (Row 13)
ws_div.cell(row=13, column=1, value="").alignment = align_center
ws_div.cell(row=13, column=2, value="National Total (সর্বমোট)").alignment = align_left
ws_div.cell(row=13, column=3, value="বাংলাদেশ").alignment = align_left
for d in range(1, NUM_DAYS + 1):
    col_let = get_column_letter(3 + d)
    cell = ws_div.cell(row=13, column=3 + d, value=f"=SUM({col_let}5:{col_let}12)")
    cell.alignment = align_right
    cell.number_format = "#,##0"

ws_div.cell(row=13, column=tot_col_idx, value="=SUM(AC5:AC12)").alignment = align_right
ws_div.cell(row=13, column=tot_col_idx).number_format = "#,##0"
ws_div.cell(row=13, column=tot_col_idx + 1, value="=SUM(AD5:AD12)").alignment = align_right
ws_div.cell(row=13, column=tot_col_idx + 1).number_format = "0.0%"
ws_div.cell(row=13, column=tot_col_idx + 2, value=f"=AVERAGE(D13:{last_day_col}13)").alignment = align_right
ws_div.cell(row=13, column=tot_col_idx + 2).number_format = "0.00"
ws_div.cell(row=13, column=tot_col_idx + 3, value=f"=VAR.S(D13:{last_day_col}13)").alignment = align_right
ws_div.cell(row=13, column=tot_col_idx + 3).number_format = "0.00"
ws_div.cell(row=13, column=tot_col_idx + 4, value=f"=STDEV.S(D13:{last_day_col}13)").alignment = align_right
ws_div.cell(row=13, column=tot_col_idx + 4).number_format = "0.00"
ws_div.cell(row=13, column=tot_col_idx + 5, value=f"=MAX(D13:{last_day_col}13)").alignment = align_right
ws_div.cell(row=13, column=tot_col_idx + 5).number_format = "#,##0"

ws_div.row_dimensions[13].height = 24
for c in range(1, tot_col_idx + 6):
    cell = ws_div.cell(row=13, column=c)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total

ws_div.column_dimensions['A'].width = 6
ws_div.column_dimensions['B'].width = 24
ws_div.column_dimensions['C'].width = 20
for d in range(1, NUM_DAYS + 1):
    ws_div.column_dimensions[get_column_letter(3 + d)].width = 10
ws_div.column_dimensions['AC'].width = 15
ws_div.column_dimensions['AD'].width = 15
ws_div.column_dimensions['AE'].width = 15
ws_div.column_dimensions['AF'].width = 18
ws_div.column_dimensions['AG'].width = 15
ws_div.column_dimensions['AH'].width = 12

# -------------------------------------------------------------
# 4. SHEET: Dhaka_Hospital_Analysis (25 Days, 9 Active Hospitals)
# -------------------------------------------------------------
ws_hosp = wb.create_sheet(title="Dhaka_Hospital_Analysis")
ws_hosp.views.sheetView[0].showGridLines = True

ws_hosp.merge_cells("A1:AE1")
ws_hosp["A1"] = "DHAKA METROPOLITAN HOSPITAL-LEVEL MORTALITY SURVEILLANCE & PARETO CONCENTRATION"
ws_hosp["A1"].font = font_title
ws_hosp["A1"].fill = fill_navy
ws_hosp["A1"].alignment = align_center

ws_hosp.merge_cells("A2:AE2")
ws_hosp["A2"] = "Detailed Breakdown, Hospital Burden Rankings, and Public vs. Private Healthcare Analysis (Nov 1-25, 2026)"
ws_hosp["A2"].font = font_subtitle
ws_hosp["A2"].fill = fill_navy
ws_hosp["A2"].alignment = align_center
ws_hosp.row_dimensions[1].height = 28
ws_hosp.row_dimensions[2].height = 20

ws_hosp.merge_cells("B4:F4")
ws_hosp["B4"] = "GOVERNMENT & AUTONOMOUS HOSPITALS"
ws_hosp["B4"].font = font_kpi_label
ws_hosp["B4"].fill = fill_sec_accent
ws_hosp["B4"].alignment = align_center

ws_hosp.merge_cells("B5:F5")
ws_hosp["B5"] = "57 Deaths (95.0% of Dhaka Hospital Deaths)"
ws_hosp["B5"].font = font_bold
ws_hosp["B5"].alignment = align_center
ws_hosp["B5"].fill = fill_card

ws_hosp.merge_cells("B6:F6")
ws_hosp["B6"] = "Active facilities: DMCH (21), Kurmitola (13), Mugda (10), SSMC (9), Suhrawardy (2), Shishu (1), BSMMU (1)"
ws_hosp["B6"].font = Font(name="Calibri", size=9, italic=True)
ws_hosp["B6"].alignment = align_center
ws_hosp["B6"].fill = fill_card

ws_hosp.merge_cells("H4:L4")
ws_hosp["H4"] = "PRIVATE HOSPITALS & CLINICS"
ws_hosp["H4"].font = font_kpi_label
ws_hosp["H4"].fill = fill_sec_accent
ws_hosp["H4"].alignment = align_center

ws_hosp.merge_cells("H5:L5")
ws_hosp["H5"] = "3 Deaths (5.0% of Dhaka Hospital Deaths)"
ws_hosp["H5"].font = font_bold
ws_hosp["H5"].alignment = align_center
ws_hosp["H5"].fill = fill_card

ws_hosp.merge_cells("H6:L6")
ws_hosp["H6"] = "Active facilities with deaths: Asgar Ali Hospital (2), Popular Medical College Hospital (1)"
ws_hosp["H6"].font = Font(name="Calibri", size=9, italic=True)
ws_hosp["H6"].alignment = align_center
ws_hosp["H6"].fill = fill_card

for r in range(4, 7):
    for c in list(range(2, 7)) + list(range(8, 13)):
        ws_hosp.cell(row=r, column=c).border = border_cell

ws_hosp.merge_cells("B8:AE8")
ws_hosp["B8"] = "1. Tertiary Healthcare Facilities Recording Dengue Mortality (Ranked by 25-Day Burden)"
ws_hosp["B8"].font = font_sec_hdr
ws_hosp["B8"].fill = fill_sec_accent
ws_hosp.row_dimensions[8].height = 22

hosp_tbl_headers = (
    ["Rank", "Hospital / Medical Institution Name", "Sector"]
    + [f"{d:02d}-Nov" for d in range(1, NUM_DAYS + 1)]
    + ["Total Deaths", "Dhaka Hosp Share (%)", "Cum Share (%)"]
)

ws_hosp.row_dimensions[9].height = 24
for c_i, h in enumerate(hosp_tbl_headers, start=1):
    cell = ws_hosp.cell(row=9, column=c_i, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_blue_hdr
    cell.alignment = align_center
    cell.border = border_header

active_hosps = [
    (1, "Dhaka Medical College Hospital", "Government", 3),
    (2, "Kurmitola General Hospital", "Government", 12),
    (3, "Mugda Medical College Hospital", "Government", 9),
    (4, "SSMC and Mitford Hospital", "Government", 4),
    (5, "Shaheed Suhrawardy Medical College Hospital", "Government", 6),
    (6, "Asgar Ali Hospital", "Private", 44),
    (7, "Bangladesh Shishu (Children's) Hospital and Institute", "Government", 5),
    (8, "BSMMU", "Autonomous", 7),
    (9, "Popular Medical College Hospital", "Private", 48),
]

hosp_tot_row = 10 + len(active_hosps)  # Row 19

for r_idx, (rk, h_name, sec, raw_r) in enumerate(active_hosps, start=10):
    ws_hosp.cell(row=r_idx, column=1, value=rk).alignment = align_center
    ws_hosp.cell(row=r_idx, column=2, value=h_name).alignment = align_left
    ws_hosp.cell(row=r_idx, column=3, value=sec).alignment = align_center

    for d in range(1, NUM_DAYS + 1):
        col_let = get_column_letter(4 + d)
        cell = ws_hosp.cell(row=r_idx, column=3 + d, value=f"=November_2026_Raw_Data!{col_let}{raw_r}")
        cell.alignment = align_right
        cell.number_format = "#,##0"

    cell_tot = ws_hosp.cell(row=r_idx, column=tot_col_idx, value=f"=SUM(D{r_idx}:{last_day_col}{r_idx})")
    cell_tot.alignment = align_right
    cell_tot.number_format = "#,##0"

    cell_sh = ws_hosp.cell(row=r_idx, column=tot_col_idx + 1, value=f"=AC{r_idx}/$AC${hosp_tot_row}")
    cell_sh.alignment = align_right
    cell_sh.number_format = "0.0%"

    cum_formula = f"=AD{r_idx}" if r_idx == 10 else f"=AE{r_idx-1}+AD{r_idx}"
    cell_cum = ws_hosp.cell(row=r_idx, column=tot_col_idx + 2, value=cum_formula)
    cell_cum.alignment = align_right
    cell_cum.number_format = "0.0%"

    ws_hosp.row_dimensions[r_idx].height = 20
    row_fill = fill_zebra if r_idx % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, tot_col_idx + 3):
        cell = ws_hosp.cell(row=r_idx, column=c)
        cell.font = font_data
        cell.border = border_cell
        if row_fill.fill_type:
            cell.fill = row_fill

# Hospital Total Row (Row 19)
ws_hosp.cell(row=hosp_tot_row, column=1, value="").alignment = align_center
ws_hosp.cell(row=hosp_tot_row, column=2, value="Total Dhaka Hospital Mortality").alignment = align_left
ws_hosp.cell(row=hosp_tot_row, column=3, value="All Sectors").alignment = align_center
for d in range(1, NUM_DAYS + 1):
    col_let = get_column_letter(3 + d)
    cell = ws_hosp.cell(row=hosp_tot_row, column=3 + d, value=f"=SUM({col_let}10:{col_let}{hosp_tot_row-1})")
    cell.alignment = align_right
    cell.number_format = "#,##0"

ws_hosp.cell(row=hosp_tot_row, column=tot_col_idx, value=f"=SUM(AC10:AC{hosp_tot_row-1})").alignment = align_right
ws_hosp.cell(row=hosp_tot_row, column=tot_col_idx).number_format = "#,##0"
ws_hosp.cell(row=hosp_tot_row, column=tot_col_idx + 1, value=f"=SUM(AD10:AD{hosp_tot_row-1})").alignment = align_right
ws_hosp.cell(row=hosp_tot_row, column=tot_col_idx + 1).number_format = "0.0%"
ws_hosp.cell(row=hosp_tot_row, column=tot_col_idx + 2, value="=AE18").alignment = align_right
ws_hosp.cell(row=hosp_tot_row, column=tot_col_idx + 2).number_format = "0.0%"

ws_hosp.row_dimensions[hosp_tot_row].height = 22
for c in range(1, tot_col_idx + 3):
    cell = ws_hosp.cell(row=hosp_tot_row, column=c)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total

ws_hosp.column_dimensions['A'].width = 6
ws_hosp.column_dimensions['B'].width = 50
ws_hosp.column_dimensions['C'].width = 16
for d in range(1, NUM_DAYS + 1):
    ws_hosp.column_dimensions[get_column_letter(3 + d)].width = 10
ws_hosp.column_dimensions['AC'].width = 15
ws_hosp.column_dimensions['AD'].width = 20
ws_hosp.column_dimensions['AE'].width = 18

# -------------------------------------------------------------
# 5. SHEET: Time_Series_&_Trends (Rows 6..30 = 25 Days, Row 31 = Total)
# -------------------------------------------------------------
ws_time = wb.create_sheet(title="Time_Series_&_Trends")
ws_time.views.sheetView[0].showGridLines = True

ws_time.merge_cells("A1:K1")
ws_time["A1"] = "CHRONOLOGICAL SURVEILLANCE TIMELINE & MOVING AVERAGE TRENDS"
ws_time["A1"].font = font_title
ws_time["A1"].fill = fill_navy
ws_time["A1"].alignment = align_center

ws_time.merge_cells("A2:K2")
ws_time["A2"] = "Daily Deaths, Cumulative Trajectory, 3-Day & 5-Day Smoothing, and Day-of-the-Week Analysis (Nov 1-25, 2026)"
ws_time["A2"].font = font_subtitle
ws_time["A2"].fill = fill_navy
ws_time["A2"].alignment = align_center
ws_time.row_dimensions[1].height = 28
ws_time.row_dimensions[2].height = 20

time_headers = [
    "Date", "Observation Day", "National Deaths (Y)",
    "Dhaka Division", "Dhaka Hospitals", "Dhaka Outside",
    "Other 7 Divisions", "Cumulative Deaths", "3-Day Moving Avg", "5-Day Moving Avg", "Day-over-Day Growth (%)"
]

ws_time.row_dimensions[5].height = 24
for c_i, h in enumerate(time_headers, start=1):
    cell = ws_time.cell(row=5, column=c_i, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_blue_hdr
    cell.alignment = align_center
    cell.border = border_header

dow_cells = {k: [] for k in ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]}

for d in range(1, NUM_DAYS + 1):
    r_idx = 5 + d
    dt_obj = datetime.date(2026, 11, d)
    dt_str = dt_obj.strftime("%Y-%m-%d")
    dow_short = dt_obj.strftime("%a")
    dow_cells[dow_short].append(f"C{r_idx}")
    col_let_raw = get_column_letter(4 + d)

    ws_time.cell(row=r_idx, column=1, value=dt_str).alignment = align_center
    ws_time.cell(row=r_idx, column=2, value=f"Day {d} ({dow_short})").alignment = align_center

    ws_time.cell(row=r_idx, column=3, value=f"=SUM(November_2026_Raw_Data!{col_let_raw}3:{col_let_raw}149)").alignment = align_right
    ws_time.cell(row=r_idx, column=3).number_format = "#,##0"

    ws_time.cell(row=r_idx, column=4, value=f"=SUM(November_2026_Raw_Data!{col_let_raw}3:{col_let_raw}91)").alignment = align_right
    ws_time.cell(row=r_idx, column=4).number_format = "#,##0"

    ws_time.cell(row=r_idx, column=5, value=f"=SUM(November_2026_Raw_Data!{col_let_raw}3:{col_let_raw}78)").alignment = align_right
    ws_time.cell(row=r_idx, column=5).number_format = "#,##0"

    ws_time.cell(row=r_idx, column=6, value=f"=SUM(November_2026_Raw_Data!{col_let_raw}79:{col_let_raw}91)").alignment = align_right
    ws_time.cell(row=r_idx, column=6).number_format = "#,##0"

    ws_time.cell(row=r_idx, column=7, value=f"=SUM(November_2026_Raw_Data!{col_let_raw}93:{col_let_raw}149)").alignment = align_right
    ws_time.cell(row=r_idx, column=7).number_format = "#,##0"

    if d == 1:
        ws_time.cell(row=r_idx, column=8, value=f"=C{r_idx}").alignment = align_right
    else:
        ws_time.cell(row=r_idx, column=8, value=f"=H{r_idx-1}+C{r_idx}").alignment = align_right
    ws_time.cell(row=r_idx, column=8).number_format = "#,##0"

    if d < 3:
        ws_time.cell(row=r_idx, column=9, value="-").alignment = align_center
    else:
        ws_time.cell(row=r_idx, column=9, value=f"=AVERAGE(C{r_idx-2}:C{r_idx})").alignment = align_right
        ws_time.cell(row=r_idx, column=9).number_format = "0.00"

    if d < 5:
        ws_time.cell(row=r_idx, column=10, value="-").alignment = align_center
    else:
        ws_time.cell(row=r_idx, column=10, value=f"=AVERAGE(C{r_idx-4}:C{r_idx})").alignment = align_right
        ws_time.cell(row=r_idx, column=10).number_format = "0.00"

    if d == 1:
        ws_time.cell(row=r_idx, column=11, value="-").alignment = align_center
    else:
        ws_time.cell(row=r_idx, column=11, value=f"=(C{r_idx}-C{r_idx-1})/C{r_idx-1}").alignment = align_right
        ws_time.cell(row=r_idx, column=11).number_format = "+0.0%;-0.0%;0.0%"

    ws_time.row_dimensions[r_idx].height = 20
    row_fill = fill_zebra if r_idx % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 12):
        cell = ws_time.cell(row=r_idx, column=c)
        cell.font = font_data
        cell.border = border_cell
        if row_fill.fill_type:
            cell.fill = row_fill

# Total row for Time Series (Row 31)
tot_ts_row = 5 + NUM_DAYS + 1  # 31
ws_time.cell(row=tot_ts_row, column=1, value="Total / Overall").alignment = align_center
ws_time.cell(row=tot_ts_row, column=2, value="25-Day Summary").alignment = align_center
ws_time.cell(row=tot_ts_row, column=3, value="=SUM(C6:C30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=3).number_format = "#,##0"
ws_time.cell(row=tot_ts_row, column=4, value="=SUM(D6:D30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=4).number_format = "#,##0"
ws_time.cell(row=tot_ts_row, column=5, value="=SUM(E6:E30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=5).number_format = "#,##0"
ws_time.cell(row=tot_ts_row, column=6, value="=SUM(F6:F30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=6).number_format = "#,##0"
ws_time.cell(row=tot_ts_row, column=7, value="=SUM(G6:G30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=7).number_format = "#,##0"
ws_time.cell(row=tot_ts_row, column=8, value="=MAX(H6:H30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=8).number_format = "#,##0"
ws_time.cell(row=tot_ts_row, column=9, value="=AVERAGE(I8:I30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=9).number_format = "0.00"
ws_time.cell(row=tot_ts_row, column=10, value="=AVERAGE(J10:J30)").alignment = align_right
ws_time.cell(row=tot_ts_row, column=10).number_format = "0.00"
ws_time.cell(row=tot_ts_row, column=11, value="-").alignment = align_center

ws_time.row_dimensions[tot_ts_row].height = 22
for c in range(1, 12):
    cell = ws_time.cell(row=tot_ts_row, column=c)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total

# Section 2: Day-of-the-Week Statistical Analysis (Rows 33..41)
sec2_hdr_r = tot_ts_row + 2  # 33
ws_time.merge_cells(f"A{sec2_hdr_r}:K{sec2_hdr_r}")
ws_time[f"A{sec2_hdr_r}"] = "2. Day-of-the-Week Epidemiological Mortality Profile (25-Day Surveillance Behavior)"
ws_time[f"A{sec2_hdr_r}"].font = font_sec_hdr
ws_time[f"A{sec2_hdr_r}"].fill = fill_sec_accent
ws_time.row_dimensions[sec2_hdr_r].height = 22

dow_tbl_r = sec2_hdr_r + 1  # 34
dow_headers = ["Day of Week", "Number of Observations (n)", "Total Deaths", "Mean Deaths (x̄)", "Standard Deviation (s)", "Minimum", "Maximum", "% of Total Mortality"]
ws_time.row_dimensions[dow_tbl_r].height = 22
for c_i, h in enumerate(dow_headers, start=1):
    cell = ws_time.cell(row=dow_tbl_r, column=c_i, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_sub_hdr
    cell.alignment = align_center
    cell.border = border_header

dow_names = [
    ("Sunday", "Sun"), ("Monday", "Mon"), ("Tuesday", "Tue"),
    ("Wednesday", "Wed"), ("Thursday", "Thu"), ("Friday", "Fri"), ("Saturday", "Sat")
]

for offset_i, (full_dow, short_dow) in enumerate(dow_names):
    idx = dow_tbl_r + 1 + offset_i  # 35..41
    clist = ", ".join(dow_cells[short_dow])
    ws_time.cell(row=idx, column=1, value=full_dow).alignment = align_left
    ws_time.cell(row=idx, column=2, value=f'=COUNTIF(B6:B30, "*{short_dow}*")').alignment = align_center
    ws_time.cell(row=idx, column=3, value=f"=SUM({clist})").alignment = align_right
    ws_time.cell(row=idx, column=3).number_format = "#,##0"
    ws_time.cell(row=idx, column=4, value=f"=AVERAGE({clist})").alignment = align_right
    ws_time.cell(row=idx, column=4).number_format = "0.00"
    ws_time.cell(row=idx, column=5, value=f"=STDEV.S({clist})").alignment = align_right
    ws_time.cell(row=idx, column=5).number_format = "0.00"
    ws_time.cell(row=idx, column=6, value=f"=MIN({clist})").alignment = align_right
    ws_time.cell(row=idx, column=6).number_format = "#,##0"
    ws_time.cell(row=idx, column=7, value=f"=MAX({clist})").alignment = align_right
    ws_time.cell(row=idx, column=7).number_format = "#,##0"
    ws_time.cell(row=idx, column=8, value=f"=C{idx}/$C${tot_ts_row}").alignment = align_right
    ws_time.cell(row=idx, column=8).number_format = "0.0%"

    ws_time.row_dimensions[idx].height = 20
    row_fill = fill_zebra if idx % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 9):
        cell = ws_time.cell(row=idx, column=c)
        cell.font = font_data
        cell.border = border_cell
        if row_fill.fill_type:
            cell.fill = row_fill

ws_time.column_dimensions['A'].width = 14
ws_time.column_dimensions['B'].width = 18
ws_time.column_dimensions['C'].width = 20
ws_time.column_dimensions['D'].width = 16
ws_time.column_dimensions['E'].width = 16
ws_time.column_dimensions['F'].width = 16
ws_time.column_dimensions['G'].width = 18
ws_time.column_dimensions['H'].width = 20
ws_time.column_dimensions['I'].width = 18
ws_time.column_dimensions['J'].width = 18
ws_time.column_dimensions['K'].width = 24

# -------------------------------------------------------------
# 6. SHEET: November_2026_Raw_Data (Exact copy of updated raw sheet)
# -------------------------------------------------------------
ws_raw_copy = wb.create_sheet(title="November_2026_Raw_Data")
ws_raw_copy.views.sheetView[0].showGridLines = True

for r in range(1, min(149, raw_ws.max_row) + 1):
    ws_raw_copy.row_dimensions[r].height = raw_ws.row_dimensions[r].height
    for c in range(1, raw_ws.max_column + 1):
        cell_src = raw_ws.cell(row=r, column=c)
        cell_dst = ws_raw_copy.cell(row=r, column=c)
        cell_dst.value = cell_src.value
        if cell_src.font:
            cell_dst.font = Font(name=cell_src.font.name, size=cell_src.font.size, bold=cell_src.font.bold, italic=cell_src.font.italic, color=cell_src.font.color)
        if cell_src.fill and cell_src.fill.fill_type:
            cell_dst.fill = PatternFill(fill_type=cell_src.fill.fill_type, start_color=cell_src.fill.start_color, end_color=cell_src.fill.end_color)
        if cell_src.border:
            cell_dst.border = Border(
                left=cell_src.border.left,
                right=cell_src.border.right,
                top=cell_src.border.top,
                bottom=cell_src.border.bottom
            )
        if cell_src.alignment:
            cell_dst.alignment = Alignment(horizontal=cell_src.alignment.horizontal, vertical=cell_src.alignment.vertical, wrap_text=cell_src.alignment.wrap_text)
        if cell_src.number_format:
            cell_dst.number_format = cell_src.number_format

for col_letter, cd in raw_ws.column_dimensions.items():
    ws_raw_copy.column_dimensions[col_letter].width = cd.width

for mr in raw_ws.merged_cells.ranges:
    ws_raw_copy.merge_cells(str(mr))

ws_raw_copy.freeze_panes = "A3"

# -------------------------------------------------------------
# 7. SHEET: DGHS_Admissions_&_Cases (Full Bulletin Metrics Nov 1-25)
# -------------------------------------------------------------
ws_adm = wb.create_sheet(title="DGHS_Admissions_&_Cases")
ws_adm.views.sheetView[0].showGridLines = True

ws_adm.merge_cells("A1:I1")
ws_adm["A1"] = "DGHS DAILY BULLETIN ADMISSIONS, DISCHARGES & ACTIVE INPATIENTS (NOVEMBER 2026)"
ws_adm["A1"].font = font_title
ws_adm["A1"].fill = fill_navy
ws_adm["A1"].alignment = align_center

ws_adm.merge_cells("A2:I2")
ws_adm["A2"] = "National 24-Hour Admissions, Deaths, Cumulative Cases, Recoveries & Active Hospital Occupancy"
ws_adm["A2"].font = font_subtitle
ws_adm["A2"].fill = fill_navy
ws_adm["A2"].alignment = align_center
ws_adm.row_dimensions[1].height = 28
ws_adm.row_dimensions[2].height = 20

adm_headers = [
    "Date", "Day of Week", "24h Admissions", "24h Deaths",
    "Cumulative Admissions (YTD)", "Cumulative Deaths (YTD)",
    "Cumulative Discharged (YTD)", "Currently Hospitalized", "YTD Case Fatality Rate (%)"
]
ws_adm.row_dimensions[4].height = 26
for c_i, h in enumerate(adm_headers, start=1):
    cell = ws_adm.cell(row=4, column=c_i, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_blue_hdr
    cell.alignment = align_center
    cell.border = border_header

# Load November rows from info.csv (plus exact derived Nov 5 from cumulative difference if absent)
info_nov = {}
with open("info.csv", "r", encoding="utf-8-sig", newline="") as f:
    for row in csv.DictReader(f):
        if row["Date"].startswith("2026-11-"):
            info_nov[row["Date"]] = row

if "2026-11-05" not in info_nov and "2026-11-04" in info_nov and "2026-11-06" in info_nov:
    c_adm_5 = int(info_nov["2026-11-06"]["Cum_Admitted"]) - int(info_nov["2026-11-06"]["Admitted_24h"])
    adm_5 = c_adm_5 - int(info_nov["2026-11-04"]["Cum_Admitted"])
    c_dth_5 = int(info_nov["2026-11-06"]["Cum_Deaths"]) - int(info_nov["2026-11-06"]["Deaths_24h"])
    dth_5 = c_dth_5 - int(info_nov["2026-11-04"]["Cum_Deaths"])
    info_nov["2026-11-05"] = {
        "Date": "2026-11-05",
        "Day_Of_Week": "Thursday",
        "Admitted_24h": str(adm_5),
        "Deaths_24h": str(dth_5),
        "Cum_Admitted": str(c_adm_5),
        "Cum_Deaths": str(c_dth_5),
        "Cum_Discharged": "",
        "Currently_Hospitalized": "",
    }

r_adm = 5
for d in range(1, NUM_DAYS + 1):
    dt = f"2026-11-{d:02d}"
    rec = info_nov[dt]
    ws_adm.cell(row=r_adm, column=1, value=dt).alignment = align_center
    ws_adm.cell(row=r_adm, column=2, value=rec["Day_Of_Week"]).alignment = align_center
    ws_adm.cell(row=r_adm, column=3, value=int(rec["Admitted_24h"])).alignment = align_right
    ws_adm.cell(row=r_adm, column=3).number_format = "#,##0"
    ws_adm.cell(row=r_adm, column=4, value=int(rec["Deaths_24h"])).alignment = align_right
    ws_adm.cell(row=r_adm, column=4).number_format = "#,##0"
    ws_adm.cell(row=r_adm, column=5, value=int(rec["Cum_Admitted"])).alignment = align_right
    ws_adm.cell(row=r_adm, column=5).number_format = "#,##0"
    ws_adm.cell(row=r_adm, column=6, value=int(rec["Cum_Deaths"])).alignment = align_right
    ws_adm.cell(row=r_adm, column=6).number_format = "#,##0"
    if rec["Cum_Discharged"]:
        ws_adm.cell(row=r_adm, column=7, value=int(rec["Cum_Discharged"])).alignment = align_right
        ws_adm.cell(row=r_adm, column=7).number_format = "#,##0"
    else:
        ws_adm.cell(row=r_adm, column=7, value="-").alignment = align_center
    if rec["Currently_Hospitalized"]:
        ws_adm.cell(row=r_adm, column=8, value=int(rec["Currently_Hospitalized"])).alignment = align_right
        ws_adm.cell(row=r_adm, column=8).number_format = "#,##0"
    else:
        ws_adm.cell(row=r_adm, column=8, value="-").alignment = align_center
    ws_adm.cell(row=r_adm, column=9, value=f"=F{r_adm}/E{r_adm}").alignment = align_right
    ws_adm.cell(row=r_adm, column=9).number_format = "0.00%"

    ws_adm.row_dimensions[r_adm].height = 20
    row_fill = fill_zebra if r_adm % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 10):
        cell = ws_adm.cell(row=r_adm, column=c)
        cell.font = font_data
        cell.border = border_cell
        if row_fill.fill_type:
            cell.fill = row_fill
    r_adm += 1

# Summary row (Row 30)
ws_adm.cell(row=r_adm, column=1, value="25-Day Total / Latest").alignment = align_center
ws_adm.cell(row=r_adm, column=2, value="Nov 1-25, 2026").alignment = align_center
ws_adm.cell(row=r_adm, column=3, value=f"=SUM(C5:C{r_adm-1})").alignment = align_right
ws_adm.cell(row=r_adm, column=3).number_format = "#,##0"
ws_adm.cell(row=r_adm, column=4, value=f"=SUM(D5:D{r_adm-1})").alignment = align_right
ws_adm.cell(row=r_adm, column=4).number_format = "#,##0"
ws_adm.cell(row=r_adm, column=5, value=f"=E{r_adm-1}").alignment = align_right
ws_adm.cell(row=r_adm, column=5).number_format = "#,##0"
ws_adm.cell(row=r_adm, column=6, value=f"=F{r_adm-1}").alignment = align_right
ws_adm.cell(row=r_adm, column=6).number_format = "#,##0"
ws_adm.cell(row=r_adm, column=7, value=f"=G{r_adm-1}").alignment = align_right
ws_adm.cell(row=r_adm, column=7).number_format = "#,##0"
ws_adm.cell(row=r_adm, column=8, value=f"=H{r_adm-1}").alignment = align_right
ws_adm.cell(row=r_adm, column=8).number_format = "#,##0"
ws_adm.cell(row=r_adm, column=9, value=f"=F{r_adm}/E{r_adm}").alignment = align_right
ws_adm.cell(row=r_adm, column=9).number_format = "0.00%"

ws_adm.row_dimensions[r_adm].height = 22
for c in range(1, 10):
    cell = ws_adm.cell(row=r_adm, column=c)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total

for col_let, w in zip(["A", "B", "C", "D", "E", "F", "G", "H", "I"], [16, 16, 18, 14, 24, 22, 24, 22, 22]):
    ws_adm.column_dimensions[col_let].width = w

output_filename = "Dengue_November_2026_Statistical_Analysis.xlsx"
wb.save(output_filename)
print(f"Successfully generated {output_filename} with {len(wb.sheetnames)} comprehensive sheets!")
