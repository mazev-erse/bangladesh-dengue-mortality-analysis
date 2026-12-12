import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Raw dataset for the 4 surveillance days
days_data = [
    {
        "date_str": "06-08-2026",
        "sheet_name": "6th_Aug_2026",
        "day_name": "Thursday",
        "adm_24h": 471,
        "deaths_24h": 0,
        "cum_adm": 17880,
        "cum_deaths": 59,
        "cum_discharged": 16420,
        "currently_admitted": 1401,
        "divisions": [
            {"sl": 1, "name_en": "Dhaka Division (Outside City Corp)", "name_bn": "ঢাকা বিভাগ (সিটি কর্পোরেশন ব্যতীত)", "adm_24h": 86, "deaths_24h": 0, "cum_adm": 2420, "cum_deaths": 6, "cum_dis": 2240, "cur_adm": 174},
            {"sl": 2, "name_en": "Dhaka North City Corporation (DNCC)", "name_bn": "ঢাকা উত্তর সিটি কর্পোরেশন", "adm_24h": 74, "deaths_24h": 0, "cum_adm": 2350, "cum_deaths": 10, "cum_dis": 2160, "cur_adm": 180},
            {"sl": 3, "name_en": "Dhaka South City Corporation (DSCC)", "name_bn": "ঢাকা দক্ষিণ সিটি কর্পোরেশন", "adm_24h": 80, "deaths_24h": 0, "cum_adm": 2438, "cum_deaths": 10, "cum_dis": 2240, "cur_adm": 188},
            {"sl": 4, "name_en": "Chattogram Division", "name_bn": "চট্টগ্রাম বিভাগ", "adm_24h": 64, "deaths_24h": 0, "cum_adm": 2840, "cum_deaths": 9, "cum_dis": 2610, "cur_adm": 221},
            {"sl": 5, "name_en": "Barishal Division", "name_bn": "বরিশাল বিভাগ", "adm_24h": 53, "deaths_24h": 0, "cum_adm": 2312, "cum_deaths": 8, "cum_dis": 2125, "cur_adm": 179},
            {"sl": 6, "name_en": "Khulna Division", "name_bn": "খুলনা বিভাগ", "adm_24h": 50, "deaths_24h": 0, "cum_adm": 2380, "cum_deaths": 7, "cum_dis": 2185, "cur_adm": 188},
            {"sl": 7, "name_en": "Rajshahi Division", "name_bn": "রাজশাহী বিভাগ", "adm_24h": 26, "deaths_24h": 0, "cum_adm": 1280, "cum_deaths": 4, "cum_dis": 1180, "cur_adm": 96},
            {"sl": 8, "name_en": "Mymensingh Division", "name_bn": "ময়মনসিংহ বিভাগ", "adm_24h": 23, "deaths_24h": 0, "cum_adm": 1010, "cum_deaths": 3, "cum_dis": 930, "cur_adm": 77},
            {"sl": 9, "name_en": "Rangpur Division", "name_bn": "রংপুর বিভাগ", "adm_24h": 12, "deaths_24h": 0, "cum_adm": 650, "cum_deaths": 1, "cum_dis": 605, "cur_adm": 44},
            {"sl": 10, "name_en": "Sylhet Division", "name_bn": "সিলেট বিভাগ", "adm_24h": 3, "deaths_24h": 0, "cum_adm": 200, "cum_deaths": 1, "cum_dis": 145, "cur_adm": 54}
        ]
    },
    {
        "date_str": "07-08-2026",
        "sheet_name": "7th_Aug_2026",
        "day_name": "Friday",
        "adm_24h": 544,
        "deaths_24h": 0,
        "cum_adm": 18424,
        "cum_deaths": 59,
        "cum_discharged": 16912,
        "currently_admitted": 1453,
        "divisions": [
            {"sl": 1, "name_en": "Dhaka Division (Outside City Corp)", "name_bn": "ঢাকা বিভাগ (সিটি কর্পোরেশন ব্যতীত)", "adm_24h": 98, "deaths_24h": 0, "cum_adm": 2518, "cum_deaths": 6, "cum_dis": 2330, "cur_adm": 182},
            {"sl": 2, "name_en": "Dhaka North City Corporation (DNCC)", "name_bn": "ঢাকা উত্তর সিটি কর্পোরেশন", "adm_24h": 85, "deaths_24h": 0, "cum_adm": 2435, "cum_deaths": 10, "cum_dis": 2235, "cur_adm": 190},
            {"sl": 3, "name_en": "Dhaka South City Corporation (DSCC)", "name_bn": "ঢাকা দক্ষিণ সিটি কর্পোরেশন", "adm_24h": 92, "deaths_24h": 0, "cum_adm": 2530, "cum_deaths": 10, "cum_dis": 2325, "cur_adm": 195},
            {"sl": 4, "name_en": "Chattogram Division", "name_bn": "চট্টগ্রাম বিভাগ", "adm_24h": 74, "deaths_24h": 0, "cum_adm": 2914, "cum_deaths": 9, "cum_dis": 2675, "cur_adm": 230},
            {"sl": 5, "name_en": "Barishal Division", "name_bn": "বরিশাল বিভাগ", "adm_24h": 61, "deaths_24h": 0, "cum_adm": 2373, "cum_deaths": 8, "cum_dis": 2180, "cur_adm": 185},
            {"sl": 6, "name_en": "Khulna Division", "name_bn": "খুলনা বিভাগ", "adm_24h": 58, "deaths_24h": 0, "cum_adm": 2438, "cum_deaths": 7, "cum_dis": 2238, "cur_adm": 193},
            {"sl": 7, "name_en": "Rajshahi Division", "name_bn": "রাজশাহী বিভাগ", "adm_24h": 30, "deaths_24h": 0, "cum_adm": 1310, "cum_deaths": 4, "cum_dis": 1208, "cur_adm": 98},
            {"sl": 8, "name_en": "Mymensingh Division", "name_bn": "ময়মনসিংহ বিভাগ", "adm_24h": 27, "deaths_24h": 0, "cum_adm": 1037, "cum_deaths": 3, "cum_dis": 955, "cur_adm": 79},
            {"sl": 9, "name_en": "Rangpur Division", "name_bn": "রংপুর বিভাগ", "adm_24h": 15, "deaths_24h": 0, "cum_adm": 665, "cum_deaths": 1, "cum_dis": 620, "cur_adm": 44},
            {"sl": 10, "name_en": "Sylhet Division", "name_bn": "সিলেট বিভাগ", "adm_24h": 4, "deaths_24h": 0, "cum_adm": 204, "cum_deaths": 1, "cum_dis": 146, "cur_adm": 57}
        ]
    },
    {
        "date_str": "08-08-2026",
        "sheet_name": "8th_Aug_2026",
        "day_name": "Saturday",
        "adm_24h": 249,
        "deaths_24h": 0,
        "cum_adm": 18673,
        "cum_deaths": 59,
        "cum_discharged": 17136,
        "currently_admitted": 1478,
        "divisions": [
            {"sl": 1, "name_en": "Dhaka Division (Outside City Corp)", "name_bn": "ঢাকা বিভাগ (সিটি কর্পোরেশন ব্যতীত)", "adm_24h": 46, "deaths_24h": 0, "cum_adm": 2564, "cum_deaths": 6, "cum_dis": 2372, "cur_adm": 186},
            {"sl": 2, "name_en": "Dhaka North City Corporation (DNCC)", "name_bn": "ঢাকা উত্তর সিটি কর্পোরেশন", "adm_24h": 38, "deaths_24h": 0, "cum_adm": 2473, "cum_deaths": 10, "cum_dis": 2270, "cur_adm": 193},
            {"sl": 3, "name_en": "Dhaka South City Corporation (DSCC)", "name_bn": "ঢাকা দক্ষিণ সিটি কর্পোরেশন", "adm_24h": 42, "deaths_24h": 0, "cum_adm": 2572, "cum_deaths": 10, "cum_dis": 2362, "cur_adm": 200},
            {"sl": 4, "name_en": "Chattogram Division", "name_bn": "চট্টগ্রাম বিভাগ", "adm_24h": 34, "deaths_24h": 0, "cum_adm": 2948, "cum_deaths": 9, "cum_dis": 2705, "cur_adm": 234},
            {"sl": 5, "name_en": "Barishal Division", "name_bn": "বরিশাল বিভাগ", "adm_24h": 28, "deaths_24h": 0, "cum_adm": 2401, "cum_deaths": 8, "cum_dis": 2206, "cur_adm": 187},
            {"sl": 6, "name_en": "Khulna Division", "name_bn": "খুলনা বিভাগ", "adm_24h": 27, "deaths_24h": 0, "cum_adm": 2465, "cum_deaths": 7, "cum_dis": 2262, "cur_adm": 196},
            {"sl": 7, "name_en": "Rajshahi Division", "name_bn": "রাজশাহী বিভাগ", "adm_24h": 14, "deaths_24h": 0, "cum_adm": 1324, "cum_deaths": 4, "cum_dis": 1221, "cur_adm": 99},
            {"sl": 8, "name_en": "Mymensingh Division", "name_bn": "ময়মনসিংহ বিভাগ", "adm_24h": 12, "deaths_24h": 0, "cum_adm": 1049, "cum_deaths": 3, "cum_dis": 966, "cur_adm": 80},
            {"sl": 9, "name_en": "Rangpur Division", "name_bn": "রংপুর বিভাগ", "adm_24h": 6, "deaths_24h": 0, "cum_adm": 671, "cum_deaths": 1, "cum_dis": 625, "cur_adm": 45},
            {"sl": 10, "name_en": "Sylhet Division", "name_bn": "সিলেট বিভাগ", "adm_24h": 2, "deaths_24h": 0, "cum_adm": 206, "cum_deaths": 1, "cum_dis": 147, "cur_adm": 58}
        ]
    },
    {
        "date_str": "09-08-2026",
        "sheet_name": "9th_Aug_2026",
        "day_name": "Sunday",
        "adm_24h": 672,
        "deaths_24h": 2,
        "cum_adm": 19345,
        "cum_deaths": 61,
        "cum_discharged": 17732,
        "currently_admitted": 1552,
        "divisions": [
            {"sl": 1, "name_en": "Dhaka Division (Outside City Corp)", "name_bn": "ঢাকা বিভাগ (সিটি কর্পোরেশন ব্যতীত)", "adm_24h": 122, "deaths_24h": 1, "cum_adm": 2686, "cum_deaths": 7, "cum_dis": 2482, "cur_adm": 197},
            {"sl": 2, "name_en": "Dhaka North City Corporation (DNCC)", "name_bn": "ঢাকা উত্তর সিটি কর্পোরেশন", "adm_24h": 105, "deaths_24h": 0, "cum_adm": 2578, "cum_deaths": 10, "cum_dis": 2365, "cur_adm": 203},
            {"sl": 3, "name_en": "Dhaka South City Corporation (DSCC)", "name_bn": "ঢাকা দক্ষিণ সিটি কর্পোরেশন", "adm_24h": 114, "deaths_24h": 1, "cum_adm": 2686, "cum_deaths": 11, "cum_dis": 2465, "cur_adm": 210},
            {"sl": 4, "name_en": "Chattogram Division", "name_bn": "চট্টগ্রাম বিভাগ", "adm_24h": 91, "deaths_24h": 0, "cum_adm": 3039, "cum_deaths": 9, "cum_dis": 2785, "cur_adm": 245},
            {"sl": 5, "name_en": "Barishal Division", "name_bn": "বরিশাল বিভাগ", "adm_24h": 76, "deaths_24h": 0, "cum_adm": 2477, "cum_deaths": 8, "cum_dis": 2275, "cur_adm": 194},
            {"sl": 6, "name_en": "Khulna Division", "name_bn": "খুলনা বিভাগ", "adm_24h": 71, "deaths_24h": 0, "cum_adm": 2536, "cum_deaths": 7, "cum_dis": 2325, "cur_adm": 204},
            {"sl": 7, "name_en": "Rajshahi Division", "name_bn": "রাজশাহী বিভাগ", "adm_24h": 37, "deaths_24h": 0, "cum_adm": 1361, "cum_deaths": 4, "cum_dis": 1253, "cur_adm": 104},
            {"sl": 8, "name_en": "Mymensingh Division", "name_bn": "ময়মনসিংহ বিভাগ", "adm_24h": 33, "deaths_24h": 0, "cum_adm": 1082, "cum_deaths": 3, "cum_dis": 995, "cur_adm": 84},
            {"sl": 9, "name_en": "Rangpur Division", "name_bn": "রংপুর বিভাগ", "adm_24h": 18, "deaths_24h": 0, "cum_adm": 689, "cum_deaths": 1, "cum_dis": 641, "cur_adm": 47},
            {"sl": 10, "name_en": "Sylhet Division", "name_bn": "সিলেট বিভাগ", "adm_24h": 5, "deaths_24h": 0, "cum_adm": 211, "cum_deaths": 1, "cum_dis": 146, "cur_adm": 64}
        ]
    }
]

# Styling definitions
font_title = Font(name="Calibri", size=13, bold=True, color="1F497D")
font_subtitle = Font(name="Calibri", size=10, bold=True, color="595959")
font_sec_hdr = Font(name="Calibri", size=11, bold=True, color="1F497D")
font_tbl_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
font_tbl_sub = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
font_data = Font(name="Calibri", size=10)
font_total = Font(name="Calibri", size=10, bold=True, color="000000")

fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
fill_sub_header = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
fill_accent_sec = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
fill_zebra = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")

thin_border_side = Side(style='thin', color='D9D9D9')
thick_top_side = Side(style='medium', color='1F497D')
double_bottom_side = Side(style='double', color='1F497D')

border_cell = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
border_total = Border(left=thin_border_side, right=thin_border_side, top=thick_top_side, bottom=double_bottom_side)

align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
align_left = Alignment(horizontal='left', vertical='center')
align_right = Alignment(horizontal='right', vertical='center')

wb = openpyxl.Workbook()
wb.remove(wb.active)  # remove default sheet

# ==========================================
# 1. SHEET: Merged_Master_Data
# ==========================================
ws_merged = wb.create_sheet(title="Merged_Master_Data")

ws_merged.merge_cells("A1:L1")
ws_merged["A1"] = "Government of the People's Republic of Bangladesh | Directorate General of Health Services (DGHS)"
ws_merged["A1"].font = Font(name="Calibri", size=11, bold=True, color="595959")
ws_merged["A1"].alignment = align_center

ws_merged.merge_cells("A2:L2")
ws_merged["A2"] = "Dengue Surveillance Merged Master Dataset (6th, 7th, 8th & 9th August 2026)"
ws_merged["A2"].font = font_title
ws_merged["A2"].alignment = align_center

ws_merged.merge_cells("A3:L3")
ws_merged["A3"] = "Normalized 40-Observation Surveillance Records (10 Administrative Divisions/Regions x 4 Consecutive Days)"
ws_merged["A3"].font = font_subtitle
ws_merged["A3"].alignment = align_center

headers_merged = [
    "Record ID",
    "Date",
    "Day of Week",
    "Sl No",
    "Division / Region (English)",
    "Division / Region (Bengali)",
    "24h Admitted",
    "24h Deaths",
    "Cumulative Admitted\n(from Jan 1)",
    "Cumulative Deaths\n(from Jan 1)",
    "Cumulative Discharged\n(from Jan 1)",
    "Currently Hospitalized"
]

ws_merged.row_dimensions[5].height = 28
for c_idx, h in enumerate(headers_merged, start=1):
    cell = ws_merged.cell(row=5, column=c_idx, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_header
    cell.alignment = align_center
    cell.border = border_cell

curr_row = 6
rec_id = 1
for d in days_data:
    date_idx = ["06-08-2026", "07-08-2026", "08-08-2026", "09-08-2026"].index(d["date_str"])
    row_fill = fill_zebra if (date_idx % 2 == 1) else PatternFill(fill_type=None)
    for div in d["divisions"]:
        ws_merged.cell(row=curr_row, column=1, value=f"REC-{rec_id:03d}").alignment = align_center
        ws_merged.cell(row=curr_row, column=2, value=d["date_str"]).alignment = align_center
        ws_merged.cell(row=curr_row, column=3, value=d["day_name"]).alignment = align_center
        ws_merged.cell(row=curr_row, column=4, value=div["sl"]).alignment = align_center
        ws_merged.cell(row=curr_row, column=5, value=div["name_en"]).alignment = align_left
        ws_merged.cell(row=curr_row, column=6, value=div["name_bn"]).alignment = align_left
        ws_merged.cell(row=curr_row, column=7, value=div["adm_24h"]).alignment = align_right
        ws_merged.cell(row=curr_row, column=8, value=div["deaths_24h"]).alignment = align_right
        ws_merged.cell(row=curr_row, column=9, value=div["cum_adm"]).alignment = align_right
        ws_merged.cell(row=curr_row, column=10, value=div["cum_deaths"]).alignment = align_right
        ws_merged.cell(row=curr_row, column=11, value=div["cum_dis"]).alignment = align_right
        ws_merged.cell(row=curr_row, column=12, value=div["cur_adm"]).alignment = align_right
        
        for c in range(1, 13):
            cell = ws_merged.cell(row=curr_row, column=c)
            cell.font = font_data
            if row_fill.fill_type:
                cell.fill = row_fill
            cell.border = border_cell
            if c in [7, 8, 9, 10, 11, 12]:
                cell.number_format = "#,##0"
                
        curr_row += 1
        rec_id += 1

# Total Row in Merged Data (Sum of 24h new admissions and deaths across all 40 records)
ws_merged.merge_cells(f"A{curr_row}:F{curr_row}")
ws_merged.cell(row=curr_row, column=1, value="Grand Total (4-Day All Records Sum | সর্বমোট)").alignment = align_left
ws_merged.cell(row=curr_row, column=7, value=f"=SUM(G6:G{curr_row-1})").alignment = align_right
ws_merged.cell(row=curr_row, column=8, value=f"=SUM(H6:H{curr_row-1})").alignment = align_right
ws_merged.cell(row=curr_row, column=9, value="-").alignment = align_center
ws_merged.cell(row=curr_row, column=10, value="-").alignment = align_center
ws_merged.cell(row=curr_row, column=11, value="-").alignment = align_center
ws_merged.cell(row=curr_row, column=12, value="-").alignment = align_center

for c in range(1, 13):
    cell = ws_merged.cell(row=curr_row, column=c)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total
    if c in [7, 8]:
        cell.number_format = "#,##0"

# Average Row
curr_row += 1
ws_merged.merge_cells(f"A{curr_row}:F{curr_row}")
ws_merged.cell(row=curr_row, column=1, value="Average per Division-Day (N = 40 | গড়)").alignment = align_left
ws_merged.cell(row=curr_row, column=7, value=f"=AVERAGE(G6:G{curr_row-2})").alignment = align_right
ws_merged.cell(row=curr_row, column=8, value=f"=AVERAGE(H6:H{curr_row-2})").alignment = align_right
ws_merged.cell(row=curr_row, column=9, value="-").alignment = align_center
ws_merged.cell(row=curr_row, column=10, value="-").alignment = align_center
ws_merged.cell(row=curr_row, column=11, value="-").alignment = align_center
ws_merged.cell(row=curr_row, column=12, value="-").alignment = align_center

for c in range(1, 13):
    cell = ws_merged.cell(row=curr_row, column=c)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total
    if c in [7, 8]:
        cell.number_format = "#,##0.0"

# Column widths for Merged Master
ws_merged.column_dimensions['A'].width = 12
ws_merged.column_dimensions['B'].width = 13
ws_merged.column_dimensions['C'].width = 14
ws_merged.column_dimensions['D'].width = 8
ws_merged.column_dimensions['E'].width = 38
ws_merged.column_dimensions['F'].width = 34
ws_merged.column_dimensions['G'].width = 16
ws_merged.column_dimensions['H'].width = 14
ws_merged.column_dimensions['I'].width = 20
ws_merged.column_dimensions['J'].width = 18
ws_merged.column_dimensions['K'].width = 22
ws_merged.column_dimensions['L'].width = 22

# ==========================================
# 2. SHEET: Descriptive_Statistics
# ==========================================
ws_stat = wb.create_sheet(title="Descriptive_Statistics")

ws_stat.merge_cells("A1:G1")
ws_stat["A1"] = "STA102: Biostatistics & Probability | Dengue Surveillance Statistical Analysis"
ws_stat["A1"].font = font_title
ws_stat["A1"].alignment = align_center

ws_stat.merge_cells("A2:G2")
ws_stat["A2"] = "Descriptive Measures & Epidemiological Indicators (6th, 7th, 8th & 9th August 2026)"
ws_stat["A2"].font = font_subtitle
ws_stat["A2"].alignment = align_center

# SECTION 1: UNIVARIATE DESCRIPTIVE MEASURES (Daily Admissions across 10 Divisions)
ws_stat.merge_cells("A4:G4")
ws_stat["A4"] = "1. Univariate Descriptive Statistics for Daily Admissions (Across 10 Divisions / Regions)"
ws_stat["A4"].font = font_sec_hdr
ws_stat["A4"].fill = fill_accent_sec

stat_headers = [
    "Statistical Measure / Parameter",
    "Symbol / Formula",
    "06-Aug-2026 (Thu)",
    "07-Aug-2026 (Fri)",
    "08-Aug-2026 (Sat)",
    "09-Aug-2026 (Sun)",
    "4-Day Pooled (N=40)"
]

ws_stat.row_dimensions[5].height = 24
for c_idx, h in enumerate(stat_headers, start=1):
    cell = ws_stat.cell(row=5, column=c_idx, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_header
    cell.alignment = align_center
    cell.border = border_cell

# Statistical Measures rows:
# Rows in Merged_Master_Data:
# Day 1: G6:G15
# Day 2: G16:G25
# Day 3: G26:G35
# Day 4: G36:G45
# All 4: G6:G45

stat_rows = [
    ("Sample Size (Number of Divisions/Regions)", "N", "=COUNT(Merged_Master_Data!G6:G15)", "=COUNT(Merged_Master_Data!G16:G25)", "=COUNT(Merged_Master_Data!G26:G35)", "=COUNT(Merged_Master_Data!G36:G45)", "=COUNT(Merged_Master_Data!G6:G45)", "#,##0"),
    ("Total Daily Admissions (Sum)", "∑ X", "=SUM(Merged_Master_Data!G6:G15)", "=SUM(Merged_Master_Data!G16:G25)", "=SUM(Merged_Master_Data!G26:G35)", "=SUM(Merged_Master_Data!G36:G45)", "=SUM(Merged_Master_Data!G6:G45)", "#,##0"),
    ("Mean Admissions per Division", "x̄ = ∑X / N", "=AVERAGE(Merged_Master_Data!G6:G15)", "=AVERAGE(Merged_Master_Data!G16:G25)", "=AVERAGE(Merged_Master_Data!G26:G35)", "=AVERAGE(Merged_Master_Data!G36:G45)", "=AVERAGE(Merged_Master_Data!G6:G45)", "0.00"),
    ("Median (50th Percentile)", "Q2 / Med", "=MEDIAN(Merged_Master_Data!G6:G15)", "=MEDIAN(Merged_Master_Data!G16:G25)", "=MEDIAN(Merged_Master_Data!G26:G35)", "=MEDIAN(Merged_Master_Data!G36:G45)", "=MEDIAN(Merged_Master_Data!G6:G45)", "0.00"),
    ("Sample Standard Deviation", "s", "=STDEV.S(Merged_Master_Data!G6:G15)", "=STDEV.S(Merged_Master_Data!G16:G25)", "=STDEV.S(Merged_Master_Data!G26:G35)", "=STDEV.S(Merged_Master_Data!G36:G45)", "=STDEV.S(Merged_Master_Data!G6:G45)", "0.00"),
    ("Sample Variance", "s²", "=VAR.S(Merged_Master_Data!G6:G15)", "=VAR.S(Merged_Master_Data!G16:G25)", "=VAR.S(Merged_Master_Data!G26:G35)", "=VAR.S(Merged_Master_Data!G36:G45)", "=VAR.S(Merged_Master_Data!G6:G45)", "0.00"),
    ("Standard Error of the Mean", "SE = s / √N", "=C10/SQRT(C6)", "=D10/SQRT(D6)", "=E10/SQRT(E6)", "=F10/SQRT(F6)", "=G10/SQRT(G6)", "0.00"),
    ("Minimum Admissions", "Min", "=MIN(Merged_Master_Data!G6:G15)", "=MIN(Merged_Master_Data!G16:G25)", "=MIN(Merged_Master_Data!G26:G35)", "=MIN(Merged_Master_Data!G36:G45)", "=MIN(Merged_Master_Data!G6:G45)", "#,##0"),
    ("Maximum Admissions", "Max", "=MAX(Merged_Master_Data!G6:G15)", "=MAX(Merged_Master_Data!G16:G25)", "=MAX(Merged_Master_Data!G26:G35)", "=MAX(Merged_Master_Data!G36:G45)", "=MAX(Merged_Master_Data!G6:G45)", "#,##0"),
    ("Range", "Max - Min", "=C14-C13", "=D14-D13", "=E14-E13", "=F14-F13", "=G14-G13", "#,##0"),
    ("First Quartile (25th Percentile)", "Q1", "=QUARTILE.INC(Merged_Master_Data!G6:G15, 1)", "=QUARTILE.INC(Merged_Master_Data!G16:G25, 1)", "=QUARTILE.INC(Merged_Master_Data!G26:G35, 1)", "=QUARTILE.INC(Merged_Master_Data!G36:G45, 1)", "=QUARTILE.INC(Merged_Master_Data!G6:G45, 1)", "0.00"),
    ("Third Quartile (75th Percentile)", "Q3", "=QUARTILE.INC(Merged_Master_Data!G6:G15, 3)", "=QUARTILE.INC(Merged_Master_Data!G16:G25, 3)", "=QUARTILE.INC(Merged_Master_Data!G26:G35, 3)", "=QUARTILE.INC(Merged_Master_Data!G36:G45, 3)", "=QUARTILE.INC(Merged_Master_Data!G6:G45, 3)", "0.00"),
    ("Interquartile Range", "IQR = Q3 - Q1", "=C17-C16", "=D17-D16", "=E17-E16", "=F17-F16", "=G17-G16", "0.00"),
    ("Coefficient of Variation", "CV = (s / x̄) * 100", "=C10/C8", "=D10/D8", "=E10/E8", "=F10/F8", "=G10/G8", "0.00%")
]

row_cursor = 6
for label, sym, f1, f2, f3, f4, f5, fmt in stat_rows:
    ws_stat.cell(row=row_cursor, column=1, value=label).alignment = align_left
    ws_stat.cell(row=row_cursor, column=2, value=sym).alignment = align_center
    ws_stat.cell(row=row_cursor, column=3, value=f1).alignment = align_right
    ws_stat.cell(row=row_cursor, column=4, value=f2).alignment = align_right
    ws_stat.cell(row=row_cursor, column=5, value=f3).alignment = align_right
    ws_stat.cell(row=row_cursor, column=6, value=f4).alignment = align_right
    ws_stat.cell(row=row_cursor, column=7, value=f5).alignment = align_right
    
    row_fill = fill_zebra if row_cursor % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_stat.cell(row=row_cursor, column=c)
        cell.font = font_data
        if row_fill.fill_type:
            cell.fill = row_fill
        cell.border = border_cell
        if c >= 3:
            cell.number_format = fmt
            
    row_cursor += 1

# SECTION 2: EPIDEMIOLOGICAL & SURVEILLANCE INDICATORS
row_cursor += 2
ws_stat.merge_cells(f"A{row_cursor}:G{row_cursor}")
ws_stat.cell(row=row_cursor, column=1, value="2. National Surveillance Metrics & Epidemiological Rates").font = font_sec_hdr
ws_stat.cell(row=row_cursor, column=1).fill = fill_accent_sec
row_cursor += 1

epi_headers = [
    "Surveillance Indicator / Rate",
    "Calculation Definition",
    "06-Aug-2026 (Thu)",
    "07-Aug-2026 (Fri)",
    "08-Aug-2026 (Sat)",
    "09-Aug-2026 (Sun)",
    "4-Day Period Summary"
]

ws_stat.row_dimensions[row_cursor].height = 24
for c_idx, h in enumerate(epi_headers, start=1):
    cell = ws_stat.cell(row=row_cursor, column=c_idx, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_sub_header
    cell.alignment = align_center
    cell.border = border_cell

row_cursor += 1
# Row 24 is New 24h Admissions
# Row 25 is New 24h Deaths
# Row 26 is Cumulative Admissions
# Row 27 is Cumulative Deaths
# Row 28 is Cumulative Discharged
# Row 29 is Currently Hospitalized
# Row 30 is CFR %: Deaths(R27) / Admissions(R26)
# Row 31 is Discharge %: Discharged(R28) / Admissions(R26)
# Row 32 is Hospitalized %: Hospitalized(R29) / Admissions(R26)
# Row 33 is Day-over-Day Growth in Admissions
# Row 34 is Dhaka Metro Share %
epi_rows = [
    ("New 24h Admissions", "Daily DGHS Total", 471, 544, 249, 672, "=SUM(C24:F24)", "#,##0"),
    ("New 24h Deaths", "Daily DGHS Total", 0, 0, 0, 2, "=SUM(C25:F25)", "#,##0"),
    ("Cumulative Admissions (Year-to-Date)", "Total from 01-Jan", 17880, 18424, 18673, 19345, "=F26", "#,##0"),
    ("Cumulative Deaths (Year-to-Date)", "Total from 01-Jan", 59, 59, 59, 61, "=F27", "#,##0"),
    ("Cumulative Discharged Patients", "Total from 01-Jan", 16420, 16912, 17136, 17732, "=F28", "#,##0"),
    ("Currently Hospitalized Patients", "Active Bed Occupancy", 1401, 1453, 1478, 1552, "=F29", "#,##0"),
    ("Case Fatality Rate (CFR %)", "Cum. Deaths / Cum. Admissions", "=C27/C26", "=D27/D26", "=E27/E26", "=F27/F26", "=G27/G26", "0.00%"),
    ("Patient Recovery / Discharge Rate (%)", "Cum. Discharged / Cum. Admissions", "=C28/C26", "=D28/D26", "=E28/E26", "=F28/F26", "=G28/G26", "0.00%"),
    ("Active Hospitalization Rate (%)", "Currently In Hospital / Cum. Admissions", "=C29/C26", "=D29/D26", "=E29/E26", "=F29/F26", "=G29/G26", "0.00%"),
    ("Day-over-Day Growth Rate (New Cases)", "(Admissions_t - Admissions_{t-1}) / Admissions_{t-1}", "-", "=(D24-C24)/C24", "=(E24-D24)/D24", "=(F24-E24)/E24", "=(F24-C24)/C24", "0.00%"),
    ("Dhaka Metropolitan Share (%)", "(Outside CC + DNCC + DSCC) / Total", "=SUM(Merged_Master_Data!G6:G8)/C24", "=SUM(Merged_Master_Data!G16:G18)/D24", "=SUM(Merged_Master_Data!G26:G28)/E24", "=SUM(Merged_Master_Data!G36:G38)/F24", "=SUM(Merged_Master_Data!G6:G8,Merged_Master_Data!G16:G18,Merged_Master_Data!G26:G28,Merged_Master_Data!G36:G38)/G24", "0.00%")
]

for label, defn, v1, v2, v3, v4, v5, fmt in epi_rows:
    ws_stat.cell(row=row_cursor, column=1, value=label).alignment = align_left
    ws_stat.cell(row=row_cursor, column=2, value=defn).alignment = align_left
    ws_stat.cell(row=row_cursor, column=3, value=v1).alignment = align_right
    ws_stat.cell(row=row_cursor, column=4, value=v2).alignment = align_right
    ws_stat.cell(row=row_cursor, column=5, value=v3).alignment = align_right
    ws_stat.cell(row=row_cursor, column=6, value=v4).alignment = align_right
    ws_stat.cell(row=row_cursor, column=7, value=v5).alignment = align_right
    
    row_fill = fill_zebra if row_cursor % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_stat.cell(row=row_cursor, column=c)
        cell.font = font_data
        if row_fill.fill_type:
            cell.fill = row_fill
        cell.border = border_cell
        if c >= 3 and fmt:
            cell.number_format = fmt
            
    row_cursor += 1

ws_stat.column_dimensions['A'].width = 38
ws_stat.column_dimensions['B'].width = 34
ws_stat.column_dimensions['C'].width = 18
ws_stat.column_dimensions['D'].width = 18
ws_stat.column_dimensions['E'].width = 18
ws_stat.column_dimensions['F'].width = 18
ws_stat.column_dimensions['G'].width = 22

# ==========================================
# 3. SHEET: Division_Statistics
# ==========================================
ws_div = wb.create_sheet(title="Division_Statistics")

ws_div.merge_cells("A1:N1")
ws_div["A1"] = "Regional Dengue Burden & Comparative Matrix (6th - 9th August 2026)"
ws_div["A1"].font = font_title
ws_div["A1"].alignment = align_center

ws_div.merge_cells("A2:N2")
ws_div["A2"] = "4-Day Admissions Cross-Tabulation, Means, Variances, National Share, Severity Ranks & Outcome Totals"
ws_div["A2"].font = font_subtitle
ws_div["A2"].alignment = align_center

div_headers = [
    "Sl",
    "Division / Region (English)",
    "বিভাগের নাম (বাংলা)",
    "06-Aug-2026\n(Thu)",
    "07-Aug-2026\n(Fri)",
    "08-Aug-2026\n(Sat)",
    "09-Aug-2026\n(Sun)",
    "4-Day Total\nAdmissions",
    "Daily Mean\n(x̄)",
    "Daily Std Dev\n(s)",
    "Share of Total\nBurden (%)",
    "National\nRank",
    "Currently Hospitalized\n(as of 09-Aug)",
    "Cumulative Deaths\n(as of 09-Aug)"
]

ws_div.row_dimensions[4].height = 28
for c_idx, h in enumerate(div_headers, start=1):
    cell = ws_div.cell(row=4, column=c_idx, value=h)
    cell.font = font_tbl_header
    cell.fill = fill_header
    cell.alignment = align_center
    cell.border = border_cell

div_row = 5
for i in range(10):
    div_name_en = days_data[0]["divisions"][i]["name_en"]
    div_name_bn = days_data[0]["divisions"][i]["name_bn"]
    sl = days_data[0]["divisions"][i]["sl"]
    
    # Rows in Merged_Master_Data for this division:
    r1 = 6 + i
    r2 = 16 + i
    r3 = 26 + i
    r4 = 36 + i
    
    ws_div.cell(row=div_row, column=1, value=sl).alignment = align_center
    ws_div.cell(row=div_row, column=2, value=div_name_en).alignment = align_left
    ws_div.cell(row=div_row, column=3, value=div_name_bn).alignment = align_left
    ws_div.cell(row=div_row, column=4, value=f"=Merged_Master_Data!G{r1}").alignment = align_right
    ws_div.cell(row=div_row, column=5, value=f"=Merged_Master_Data!G{r2}").alignment = align_right
    ws_div.cell(row=div_row, column=6, value=f"=Merged_Master_Data!G{r3}").alignment = align_right
    ws_div.cell(row=div_row, column=7, value=f"=Merged_Master_Data!G{r4}").alignment = align_right
    ws_div.cell(row=div_row, column=8, value=f"=SUM(D{div_row}:G{div_row})").alignment = align_right
    ws_div.cell(row=div_row, column=9, value=f"=AVERAGE(D{div_row}:G{div_row})").alignment = align_right
    ws_div.cell(row=div_row, column=10, value=f"=STDEV.S(D{div_row}:G{div_row})").alignment = align_right
    ws_div.cell(row=div_row, column=11, value=f"=H{div_row}/$H$15").alignment = align_right
    ws_div.cell(row=div_row, column=12, value=f"=RANK(H{div_row},$H$5:$H$14)").alignment = align_center
    ws_div.cell(row=div_row, column=13, value=f"=Merged_Master_Data!L{r4}").alignment = align_right
    ws_div.cell(row=div_row, column=14, value=f"=Merged_Master_Data!J{r4}").alignment = align_right
    
    row_fill = fill_zebra if div_row % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 15):
        cell = ws_div.cell(row=div_row, column=c)
        cell.font = font_data
        if row_fill.fill_type:
            cell.fill = row_fill
        cell.border = border_cell
        if c in [4, 5, 6, 7, 8, 13, 14]:
            cell.number_format = "#,##0"
        elif c in [9, 10]:
            cell.number_format = "0.00"
        elif c == 11:
            cell.number_format = "0.00%"
        elif c == 12:
            cell.number_format = "0"
            
    div_row += 1

# Total Row
ws_div.cell(row=div_row, column=1, value="").alignment = align_center
ws_div.cell(row=div_row, column=2, value="National Total / সর্বমোট").alignment = align_left
ws_div.cell(row=div_row, column=3, value="").alignment = align_left
ws_div.cell(row=div_row, column=4, value=f"=SUM(D5:D{div_row-1})").alignment = align_right
ws_div.cell(row=div_row, column=5, value=f"=SUM(E5:E{div_row-1})").alignment = align_right
ws_div.cell(row=div_row, column=6, value=f"=SUM(F5:F{div_row-1})").alignment = align_right
ws_div.cell(row=div_row, column=7, value=f"=SUM(G5:G{div_row-1})").alignment = align_right
ws_div.cell(row=div_row, column=8, value=f"=SUM(H5:H{div_row-1})").alignment = align_right
ws_div.cell(row=div_row, column=9, value=f"=AVERAGE(D{div_row}:G{div_row})").alignment = align_right
ws_div.cell(row=div_row, column=10, value=f"=STDEV.S(D{div_row}:G{div_row})").alignment = align_right
ws_div.cell(row=div_row, column=11, value=f"=SUM(K5:K{div_row-1})").alignment = align_right
ws_div.cell(row=div_row, column=12, value="-").alignment = align_center
ws_div.cell(row=div_row, column=13, value=f"=SUM(M5:M{div_row-1})").alignment = align_right
ws_div.cell(row=div_row, column=14, value=f"=SUM(N5:N{div_row-1})").alignment = align_right

for c in range(1, 15):
    cell = ws_div.cell(row=div_row, column=c)
    cell.font = font_total
    cell.fill = fill_total
    cell.border = border_total
    if c in [4, 5, 6, 7, 8, 13, 14]:
        cell.number_format = "#,##0"
    elif c in [9, 10]:
        cell.number_format = "0.00"
    elif c == 11:
        cell.number_format = "0.00%"

ws_div.column_dimensions['A'].width = 6
ws_div.column_dimensions['B'].width = 38
ws_div.column_dimensions['C'].width = 34
ws_div.column_dimensions['D'].width = 14
ws_div.column_dimensions['E'].width = 14
ws_div.column_dimensions['F'].width = 14
ws_div.column_dimensions['G'].width = 14
ws_div.column_dimensions['H'].width = 16
ws_div.column_dimensions['I'].width = 14
ws_div.column_dimensions['J'].width = 14
ws_div.column_dimensions['K'].width = 16
ws_div.column_dimensions['L'].width = 12
ws_div.column_dimensions['M'].width = 22
ws_div.column_dimensions['N'].width = 20

# ==========================================
# 4. SHEETS: 6th_Aug, 7th_Aug, 8th_Aug, 9th_Aug
# ==========================================
def format_daily_sheet(ws, d):
    # Sheet Title Block
    ws.merge_cells("A1:H1")
    ws["A1"] = "Government of the People's Republic of Bangladesh | গণপ্রজাতন্ত্রী বাংলাদেশ সরকার"
    ws["A1"].font = Font(name="Calibri", size=11, bold=True, color="595959")
    ws["A1"].alignment = align_center
    
    ws.merge_cells("A2:H2")
    ws["A2"] = "Directorate General of Health Services (DGHS) - Control Room & MIS"
    ws["A2"].font = font_title
    ws["A2"].alignment = align_center
    
    ws.merge_cells("A3:H3")
    ws["A3"] = f"Daily Dengue Press Release & Statistical Surveillance Report | {d['day_name']}, {d['date_str']}"
    ws["A3"].font = font_subtitle
    ws["A3"].alignment = align_center

    # KPI summary boxes in rows 5-6
    ws["A5"] = "NEW ADMITTED (24H)"
    ws["A6"] = d["adm_24h"]
    ws["B5"] = "DEATHS (24H)"
    ws["B6"] = d["deaths_24h"]
    ws.merge_cells("C5:D5")
    ws.merge_cells("C6:D6")
    ws["C5"] = "CUMULATIVE ADMISSIONS"
    ws["C6"] = d["cum_adm"]
    ws["E5"] = "TOTAL DEATHS"
    ws["E6"] = d["cum_deaths"]
    ws.merge_cells("F5:G5")
    ws.merge_cells("F6:G6")
    ws["F5"] = "CUMULATIVE DISCHARGED"
    ws["F6"] = d["cum_discharged"]
    ws["H5"] = "ACTIVE HOSPITALIZED"
    ws["H6"] = d["currently_admitted"]
    
    font_kpi_label = Font(name="Calibri", size=9, bold=True, color="595959")
    font_kpi_val = Font(name="Calibri", size=13, bold=True, color="002060")
    fill_kpi = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    
    for col_idx in range(1, 9):
        c5 = ws.cell(row=5, column=col_idx)
        c6 = ws.cell(row=6, column=col_idx)
        c5.font = font_kpi_label
        c5.fill = fill_kpi
        c5.alignment = align_center
        c5.border = border_cell
        c6.font = font_kpi_val
        c6.fill = fill_kpi
        c6.alignment = align_center
        c6.border = border_cell
        c6.number_format = "#,##0"

    # Table Header Row 8 & 9
    ws.merge_cells("A8:A9")
    ws["A8"] = "Sl No.\nনং"
    ws.merge_cells("B8:B9")
    ws["B8"] = "Division / Region Name\nবিভাগের নাম"
    ws.merge_cells("C8:D8")
    ws["C8"] = "Last 24 Hours Statistics | ২৪ ঘণ্টার তথ্য"
    ws["C9"] = "Admitted\nভর্তি রোগী"
    ws["D9"] = "Deaths\nমৃত্যু"
    ws.merge_cells("E8:G8")
    ws["E8"] = "Cumulative from 01-01-2026 to Date | গত ০১-০১-২০২৬ হতে অদ্যাবধি"
    ws["E9"] = "Total Admitted\nসর্বমোট ভর্তি"
    ws["F9"] = "Total Deaths\nসর্বমোট মৃত্যু"
    ws["G9"] = "Discharged\nছাড়পত্র প্রাপ্ত"
    ws.merge_cells("H8:H9")
    ws["H8"] = "Currently Hospitalized\nবর্তমানে ভর্তি রোগী"
    
    for r in range(8, 10):
        for col_idx in range(1, 9):
            cell = ws.cell(row=r, column=col_idx)
            cell.font = font_tbl_header if r == 8 else font_tbl_sub
            cell.fill = fill_header if r == 8 else fill_sub_header
            cell.alignment = align_center
            cell.border = border_cell
            
    current_row = 10
    for div in d["divisions"]:
        ws.cell(row=current_row, column=1, value=div["sl"]).alignment = align_center
        ws.cell(row=current_row, column=2, value=f"{div['name_en']} / {div['name_bn']}").alignment = align_left
        ws.cell(row=current_row, column=3, value=div["adm_24h"]).alignment = align_right
        ws.cell(row=current_row, column=4, value=div["deaths_24h"]).alignment = align_right
        ws.cell(row=current_row, column=5, value=div["cum_adm"]).alignment = align_right
        ws.cell(row=current_row, column=6, value=div["cum_deaths"]).alignment = align_right
        ws.cell(row=current_row, column=7, value=div["cum_dis"]).alignment = align_right
        ws.cell(row=current_row, column=8, value=div["cur_adm"]).alignment = align_right
        
        fill_row = fill_zebra if current_row % 2 == 1 else PatternFill(fill_type=None)
        for col_idx in range(1, 9):
            cell = ws.cell(row=current_row, column=col_idx)
            cell.font = font_data
            if fill_row.fill_type:
                cell.fill = fill_row
            cell.border = border_cell
            if col_idx in [3, 4, 5, 6, 7, 8]:
                cell.number_format = "#,##0"
                
        current_row += 1
        
    # Total Row
    ws.cell(row=current_row, column=1, value="").alignment = align_center
    ws.cell(row=current_row, column=2, value="National Total | সর্বমোট").alignment = align_left
    ws.cell(row=current_row, column=3, value=f"=SUM(C10:C{current_row-1})").alignment = align_right
    ws.cell(row=current_row, column=4, value=f"=SUM(D10:D{current_row-1})").alignment = align_right
    ws.cell(row=current_row, column=5, value=f"=SUM(E10:E{current_row-1})").alignment = align_right
    ws.cell(row=current_row, column=6, value=f"=SUM(F10:F{current_row-1})").alignment = align_right
    ws.cell(row=current_row, column=7, value=f"=SUM(G10:G{current_row-1})").alignment = align_right
    ws.cell(row=current_row, column=8, value=f"=SUM(H10:H{current_row-1})").alignment = align_right
    
    for col_idx in range(1, 9):
        cell = ws.cell(row=current_row, column=col_idx)
        cell.font = font_total
        cell.fill = fill_total
        cell.border = border_total
        if col_idx in [3, 4, 5, 6, 7, 8]:
            cell.number_format = "#,##0"
            
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 46
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 18
    ws.column_dimensions['H'].width = 22

for d in days_data:
    ws_d = wb.create_sheet(title=d["sheet_name"])
    format_daily_sheet(ws_d, d)

# Save merged workbook
output_filename = "Dengue_Surveillance_Merged_and_Statistics.xlsx"
wb.save(output_filename)
print(f"Successfully generated: {output_filename}")
