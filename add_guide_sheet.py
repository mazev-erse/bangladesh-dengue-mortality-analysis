import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = openpyxl.load_workbook("Dengue_Surveillance_Merged_Detailed_Aug_6_9_2026.xlsx")

# Check if Executive_Summary exists
if "Executive_Summary_&_Guide" in wb.sheetnames:
    del wb["Executive_Summary_&_Guide"]

ws_exec = wb.create_sheet(title="Executive_Summary_&_Guide", index=0)

font_title = Font(name="Calibri", size=14, bold=True, color="1F497D")
font_subtitle = Font(name="Calibri", size=10, bold=True, color="595959")
font_sec_hdr = Font(name="Calibri", size=11, bold=True, color="1F497D")
font_tbl_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
font_data = Font(name="Calibri", size=10)
font_bold = Font(name="Calibri", size=10, bold=True)
font_kpi_label = Font(name="Calibri", size=9, bold=True, color="595959")
font_kpi_val = Font(name="Calibri", size=14, bold=True, color="002060")

fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
fill_sub_header = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
fill_accent_sec = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
fill_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
fill_kpi = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")

thin_border_side = Side(style='thin', color='D9D9D9')
thick_top_side = Side(style='medium', color='1F497D')
double_bottom_side = Side(style='double', color='1F497D')

border_cell = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
border_total = Border(left=thin_border_side, right=thin_border_side, top=thick_top_side, bottom=double_bottom_side)

align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
align_left = Alignment(horizontal='left', vertical='center')
align_right = Alignment(horizontal='right', vertical='center')

# Title Block
ws_exec.merge_cells("A1:G1")
ws_exec["A1"] = "STA102 Project: National Dengue Surveillance Comprehensive Master Workbook"
ws_exec["A1"].font = font_title; ws_exec["A1"].alignment = align_center

ws_exec.merge_cells("A2:G2")
ws_exec["A2"] = "Directorate General of Health Services (DGHS) - 6th, 7th, 8th & 9th August 2026 Surveillance Bulletin"
ws_exec["A2"].font = font_subtitle; ws_exec["A2"].alignment = align_center

# 4-Day Summary KPI Banners
ws_exec["A4"] = "4-DAY ADMISSIONS"; ws_exec["A5"] = 1936
ws_exec["B4"] = "4-DAY DEATHS"; ws_exec["B5"] = 2
ws_exec.merge_cells("C4:D4"); ws_exec.merge_cells("C5:D5")
ws_exec["C4"] = "DHAKA HOSPITALS (GOVT + PVT)"; ws_exec["C5"] = 630
ws_exec.merge_cells("E4:F4"); ws_exec.merge_cells("E5:F5")
ws_exec["E4"] = "REGIONAL HOSPITALS ADMISSIONS"; ws_exec["E5"] = 1306
ws_exec["G4"] = "ACTIVE INPATIENTS (09-AUG)"; ws_exec["G5"] = 1552

for c in range(1, 8):
    c4 = ws_exec.cell(row=4, column=c); c5 = ws_exec.cell(row=5, column=c)
    c4.font = font_kpi_label; c4.fill = fill_kpi; c4.alignment = align_center; c4.border = border_cell
    c5.font = font_kpi_val; c5.fill = fill_kpi; c5.alignment = align_center; c5.border = border_cell
    c5.number_format = "#,##0"

# Table Guide
ws_exec.merge_cells("A7:G7")
ws_exec["A7"] = "Workbook Organization & Sheet Navigation Guide (States & Hospitals Details)"
ws_exec["A7"].font = font_sec_hdr; ws_exec["A7"].fill = fill_accent_sec

guide_headers = ["Sheet Tab Name", "Surveillance Scope", "Target Entities", "Metrics / Information Included", "", "", ""]
ws_exec.merge_cells("D8:G8")
for c_idx, h in enumerate(guide_headers[:4], start=1):
    cell = ws_exec.cell(row=8, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell
for c in range(5, 8):
    ws_exec.cell(row=8, column=c).border = border_cell; ws_exec.cell(row=8, column=c).fill = fill_header

guide_data = [
    ("Merged_States_Divisions", "National & Regional Surveillance", "10 Geographic Divisions / Zones", "40 Normalized observations (Admitted, Deaths, Cumulative Cases, Discharged, Bed Occupancy)"),
    ("Merged_Dhaka_Hospitals", "Dhaka Metropolitan Facilities", "23 Major Hospitals (11 Govt + 12 Private)", "Cross-tabulation across 4 days (DMCH, Suhrawardy, Mugda, Square, Evercare, etc.), 4-Day totals, Means, Std Dev"),
    ("Merged_Regional_Hospitals", "Outside Dhaka Healthcare", "27 Regional Medical Colleges & District Hospitals", "Cross-tabulation across 4 days (CMCH, SBMCH Barishal, KMCH Khulna, RMCH, MMCH, etc.), Regional market shares"),
    ("Normalized_Hospital_Database", "Granular Facility Records", "50 Hospitals x 4 Days (200 Records)", "Standardized tidy dataset suitable for SPSS, R, Python, and Excel PivotTables"),
    ("Comprehensive_Statistics", "Statistical & Analytical Engine", "Univariate, Bivariate & Epidemiological", "Descriptive statistics (N, Mean, Median, Std Dev, Variance, IQR, CV%), Public vs Private comparison, Top 15 Hospital rankings"),
    ("Cross_Tabulation_Matrix", "Contingency Matrix", "Divisions x 4 Days", "Division caseload progression, marginal distributions, national severity rankings")
]

curr_r = 9
for s_name, scope, ents, content in guide_data:
    ws_exec.cell(row=curr_r, column=1, value=s_name).alignment = align_left
    ws_exec.cell(row=curr_r, column=2, value=scope).alignment = align_left
    ws_exec.cell(row=curr_r, column=3, value=ents).alignment = align_left
    ws_exec.merge_cells(f"D{curr_r}:G{curr_r}")
    ws_exec.cell(row=curr_r, column=4, value=content).alignment = align_left
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_exec.cell(row=curr_r, column=c)
        cell.font = font_bold if c == 1 else font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
    curr_r += 1

# Key Insights Section
curr_r += 1
ws_exec.merge_cells(f"A{curr_r}:G{curr_r}")
ws_exec.cell(row=curr_r, column=1, value="Key Surveillance Insights (6th - 9th August 2026)").font = font_sec_hdr
ws_exec.cell(row=curr_r, column=1).fill = fill_accent_sec
curr_r += 1

insights = [
    ("National Admissions Trend", "471 on 6th Aug, 544 on 7th Aug, dropped to 249 on 8th Aug (weekend reporting effect), rebounded to 672 on 9th Aug."),
    ("Public vs. Private Sector Load", "Government hospitals in Dhaka managed 78.10% of capital dengue patients, while private healthcare managed 21.90%."),
    ("Most Burdened Hospitals", "Nationwide admissions were led by Dhaka Medical College Hospital (157 cases), CMCH Chattogram (145 cases), and SBMCH Barishal (132 cases)."),
    ("Active Hospital Bed Occupancy", "Currently hospitalized inpatients rose steadily from 1,401 (6th Aug) to 1,552 (9th Aug), indicating increasing hospital pressure."),
    ("Case Fatality Rate (CFR)", "Cumulative national case fatality rate remained steady at 0.32% - 0.33% with 61 total deaths against 19,345 cumulative admissions.")
]

for title, desc in insights:
    ws_exec.cell(row=curr_r, column=1, value=title).alignment = align_left
    ws_exec.merge_cells(f"B{curr_r}:G{curr_r}")
    ws_exec.cell(row=curr_r, column=2, value=desc).alignment = align_left
    for c in range(1, 8):
        cell = ws_exec.cell(row=curr_r, column=c)
        cell.font = font_bold if c == 1 else font_data
        cell.border = border_cell
    curr_r += 1

ws_exec.column_dimensions['A'].width = 28
ws_exec.column_dimensions['B'].width = 30
ws_exec.column_dimensions['C'].width = 32
ws_exec.column_dimensions['D'].width = 18
ws_exec.column_dimensions['E'].width = 18
ws_exec.column_dimensions['F'].width = 18
ws_exec.column_dimensions['G'].width = 24

wb.save("Dengue_Surveillance_Merged_Detailed_Aug_6_9_2026.xlsx")
print("Saved Executive_Summary_&_Guide into Dengue_Surveillance_Merged_Detailed_Aug_6_9_2026.xlsx")
