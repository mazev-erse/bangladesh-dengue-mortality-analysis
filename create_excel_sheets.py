import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

# Data for the 4 days
days_data = [
    {
        "date_str": "06-08-2026",
        "sheet_name": "6th_Aug_2026",
        "file_name": "Dengue_Report_06_Aug_2026.xlsx",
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
        "file_name": "Dengue_Report_07_Aug_2026.xlsx",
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
        "file_name": "Dengue_Report_08_Aug_2026.xlsx",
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
        "file_name": "Dengue_Report_09_Aug_2026.xlsx",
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
font_title = Font(name="Calibri", size=14, bold=True, color="1F497D")
font_subtitle = Font(name="Calibri", size=11, bold=True, color="595959")
font_kpi_label = Font(name="Calibri", size=9, bold=True, color="595959")
font_kpi_val = Font(name="Calibri", size=14, bold=True, color="002060")
font_tbl_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
font_tbl_sub = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
font_data = Font(name="Calibri", size=10)
font_total = Font(name="Calibri", size=10, bold=True, color="000000")

fill_header = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
fill_sub_header = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
fill_kpi = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
fill_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")

thin_border_side = Side(style='thin', color='D9D9D9')
thick_top_side = Side(style='medium', color='1F497D')
double_bottom_side = Side(style='double', color='1F497D')

border_cell = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
border_total = Border(left=thin_border_side, right=thin_border_side, top=thick_top_side, bottom=double_bottom_side)

align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
align_left = Alignment(horizontal='left', vertical='center')
align_right = Alignment(horizontal='right', vertical='center')

def format_sheet(ws, d):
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
    # Box 1: New Admissions
    ws["A5"] = "NEW ADMITTED (24H)"
    ws["A6"] = d["adm_24h"]
    # Box 2: Deaths (24h)
    ws["B5"] = "DEATHS (24H)"
    ws["B6"] = d["deaths_24h"]
    # Box 3: Total Cases
    ws.merge_cells("C5:D5")
    ws.merge_cells("C6:D6")
    ws["C5"] = "CUMULATIVE ADMISSIONS (2026)"
    ws["C6"] = d["cum_adm"]
    # Box 4: Total Deaths
    ws["E5"] = "TOTAL DEATHS"
    ws["E6"] = d["cum_deaths"]
    # Box 5: Total Discharged
    ws.merge_cells("F5:G5")
    ws.merge_cells("F6:G6")
    ws["F5"] = "CUMULATIVE DISCHARGED"
    ws["F6"] = d["cum_discharged"]
    # Box 6: Currently Hospitalized
    ws["H5"] = "ACTIVE HOSPITALIZED"
    ws["H6"] = d["currently_admitted"]
    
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
            
    # Data Rows (row 10 to 19)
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
        
    # Total Row (row 20)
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
            
    # Auto-adjust Column Widths
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 46
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 18
    ws.column_dimensions['H'].width = 22
    
    ws.row_dimensions[8].height = 24
    ws.row_dimensions[9].height = 24
    ws.row_dimensions[current_row].height = 22

# 1. Create the unified workbook with all 4 sheets
wb_all = openpyxl.Workbook()
# remove default sheet
wb_all.remove(wb_all.active)

for d in days_data:
    ws = wb_all.create_sheet(title=d["sheet_name"])
    format_sheet(ws, d)

# Add a 5th comparison summary sheet in the master workbook
ws_summary = wb_all.create_sheet(title="4_Day_Trend_Comparison")
ws_summary.merge_cells("A1:G1")
ws_summary["A1"] = "Dengue Surveillance Summary: 6th, 7th, 8th, and 9th August 2026 Comparison"
ws_summary["A1"].font = font_title
ws_summary["A1"].alignment = align_center

headers_summary = ["Metric / Parameter", "6th Aug 2026 (Thu)", "7th Aug 2026 (Fri)", "8th Aug 2026 (Sat)", "9th Aug 2026 (Sun)", "4-Day Total / Net Growth"]
for c_idx, h in enumerate(headers_summary, start=1):
    c = ws_summary.cell(row=3, column=c_idx, value=h)
    c.font = font_tbl_header
    c.fill = fill_header
    c.alignment = align_center
    c.border = border_cell

metrics = [
    ("New Admissions (24h) | নতুন ভর্তি", [d["adm_24h"] for d in days_data], sum(d["adm_24h"] for d in days_data)),
    ("Deaths in 24h | মৃত্যু", [d["deaths_24h"] for d in days_data], sum(d["deaths_24h"] for d in days_data)),
    ("Cumulative Admissions (from Jan 1) | সর্বমোট ভর্তি", [d["cum_adm"] for d in days_data], days_data[3]["cum_adm"] - days_data[0]["cum_adm"] + days_data[0]["adm_24h"]),
    ("Cumulative Deaths (from Jan 1) | সর্বমোট মৃত্যু", [d["cum_deaths"] for d in days_data], days_data[3]["cum_deaths"]),
    ("Cumulative Discharged | ছাড়পত্র প্রাপ্ত", [d["cum_discharged"] for d in days_data], days_data[3]["cum_discharged"]),
    ("Active Hospitalized Patients | বর্তমানে ভর্তি রোগী", [d["currently_admitted"] for d in days_data], days_data[3]["currently_admitted"]),
    ("Dhaka Region 24h Admissions (City + Outside)", [d["divisions"][0]["adm_24h"] + d["divisions"][1]["adm_24h"] + d["divisions"][2]["adm_24h"] for d in days_data], sum(d["divisions"][0]["adm_24h"] + d["divisions"][1]["adm_24h"] + d["divisions"][2]["adm_24h"] for d in days_data)),
    ("Chattogram Division 24h Admissions", [d["divisions"][3]["adm_24h"] for d in days_data], sum(d["divisions"][3]["adm_24h"] for d in days_data)),
    ("Barishal Division 24h Admissions", [d["divisions"][4]["adm_24h"] for d in days_data], sum(d["divisions"][4]["adm_24h"] for d in days_data)),
    ("Khulna Division 24h Admissions", [d["divisions"][5]["adm_24h"] for d in days_data], sum(d["divisions"][5]["adm_24h"] for d in days_data)),
]

for r_idx, (label, vals, tot) in enumerate(metrics, start=4):
    ws_summary.cell(row=r_idx, column=1, value=label).alignment = align_left
    ws_summary.cell(row=r_idx, column=2, value=vals[0]).alignment = align_right
    ws_summary.cell(row=r_idx, column=3, value=vals[1]).alignment = align_right
    ws_summary.cell(row=r_idx, column=4, value=vals[2]).alignment = align_right
    ws_summary.cell(row=r_idx, column=5, value=vals[3]).alignment = align_right
    ws_summary.cell(row=r_idx, column=6, value=tot).alignment = align_right
    for c_idx in range(1, 7):
        cell = ws_summary.cell(row=r_idx, column=c_idx)
        cell.font = font_data if c_idx < 6 else font_total
        cell.border = border_cell
        if c_idx > 1:
            cell.number_format = "#,##0"

ws_summary.column_dimensions['A'].width = 46
ws_summary.column_dimensions['B'].width = 20
ws_summary.column_dimensions['C'].width = 20
ws_summary.column_dimensions['D'].width = 20
ws_summary.column_dimensions['E'].width = 20
ws_summary.column_dimensions['F'].width = 24

master_file = "Dengue_Surveillance_Aug_6_9_2026.xlsx"
wb_all.save(master_file)
print(f"Saved master workbook: {master_file}")

# 2. Also create the 4 individual workbooks
for d in days_data:
    wb_ind = openpyxl.Workbook()
    ws_ind = wb_ind.active
    ws_ind.title = d["sheet_name"]
    format_sheet(ws_ind, d)
    wb_ind.save(d["file_name"])
    print(f"Saved individual workbook: {d['file_name']}")

print("All Excel workbooks created successfully.")
