import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Common style definitions
font_title = Font(name="Calibri", size=13, bold=True, color="1F497D")
font_subtitle = Font(name="Calibri", size=10, bold=True, color="595959")
font_sec_hdr = Font(name="Calibri", size=11, bold=True, color="1F497D")
font_tbl_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
font_tbl_sub = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
font_data = Font(name="Calibri", size=10)
font_total = Font(name="Calibri", size=10, bold=True, color="000000")
font_bold = Font(name="Calibri", size=10, bold=True)
font_kpi_label = Font(name="Calibri", size=9, bold=True, color="595959")
font_kpi_val = Font(name="Calibri", size=13, bold=True, color="002060")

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

# Facilities definitions
dhaka_govt_hospitals = [
    {"sl": 1, "name_en": "Dhaka Medical College Hospital (DMCH)", "name_bn": "ঢাকা মেডিকেল কলেজ হাসপাতাল", "type": "Government"},
    {"sl": 2, "name_en": "Shaheed Suhrawardy Medical College Hospital", "name_bn": "শহীদ সোহরাওয়ার্দী মেডিকেল কলেজ হাসপাতাল", "type": "Government"},
    {"sl": 3, "name_en": "Mugda Medical College Hospital", "name_bn": "মুগদা মেডিকেল কলেজ হাসপাতাল", "type": "Government"},
    {"sl": 4, "name_en": "Sir Salimullah Medical College & Mitford Hospital", "name_bn": "স্যার সলিমুল্লাহ মেডিকেল কলেজ ও মিটফোর্ড", "type": "Government"},
    {"sl": 5, "name_en": "Kurmitola General Hospital", "name_bn": "কুর্মিটোলা জেনারেল হাসপাতাল", "type": "Government"},
    {"sl": 6, "name_en": "Bangladesh Shishu Hospital & Institute", "name_bn": "বাংলাদেশ শিশু হাসপাতাল ও ইনস্টিটিউট", "type": "Government"},
    {"sl": 7, "name_en": "Central Police Hospital, Rajarbagh", "name_bn": "কেন্দ্রীয় পুলিশ হাসপাতাল, রাজারবাগ", "type": "Government"},
    {"sl": 8, "name_en": "Combined Military Hospital (CMH), Dhaka", "name_bn": "সম্মিলিত সামরিক হাসপাতাল, ঢাকা", "type": "Government"},
    {"sl": 9, "name_en": "DNCC Dedicated Covid-19/Dengue Hospital", "name_bn": "ডিএনসিসি ডেডিকেটেড হাসপাতাল, মহাখালী", "type": "Government"},
    {"sl": 10, "name_en": "Bangabandhu Sheikh Mujib Medical University (BSMMU)", "name_bn": "বিএসএমএমইউ", "type": "Government"},
    {"sl": 11, "name_en": "Kuwait Bangladesh Friendship Govt Hospital", "name_bn": "কুয়েত বাংলাদেশ মৈত্রী সরকারি হাসপাতাল", "type": "Government"}
]

dhaka_pvt_hospitals = [
    {"sl": 1, "name_en": "Holy Family Red Crescent Hospital", "name_bn": "হলি ফ্যামিলি রেড ক্রিসেন্ট হাসপাতাল", "type": "Private"},
    {"sl": 2, "name_en": "Square Hospital, Panthapath", "name_bn": "স্কয়ার হাসপাতাল, পান্থপথ", "type": "Private"},
    {"sl": 3, "name_en": "Evercare Hospital Dhaka", "name_bn": "এভারকেয়ার হাসপাতাল ঢাকা", "type": "Private"},
    {"sl": 4, "name_en": "Central Hospital, Dhanmondi", "name_bn": "সেন্ট্রাল হাসপাতাল, ধানমন্ডি", "type": "Private"},
    {"sl": 5, "name_en": "Ibn Sina Hospital, Dhanmondi", "name_bn": "ইবনে সিনা হাসপাতাল, ধানমন্ডি", "type": "Private"},
    {"sl": 6, "name_en": "Labaid Hospital, Dhanmondi", "name_bn": "ল্যাবএইড হাসপাতাল, ধানমন্ডি", "type": "Private"},
    {"sl": 7, "name_en": "BRB Hospitals Limited", "name_bn": "বিআরবি হসপিটালস লিমিটেড", "type": "Private"},
    {"sl": 8, "name_en": "Asgar Ali Hospital, Gandaria", "name_bn": "আসগর আলী হাসপাতাল, গেন্ডারিয়া", "type": "Private"},
    {"sl": 9, "name_en": "Green Life Medical College Hospital", "name_bn": "গ্রীন লাইফ মেডিকেল কলেজ হাসপাতাল", "type": "Private"},
    {"sl": 10, "name_en": "Bangladesh Specialized Hospital", "name_bn": "বাংলাদেশ স্পেশালাইজড হাসপাতাল", "type": "Private"},
    {"sl": 11, "name_en": "United Hospital Limited, Gulshan", "name_bn": "ইউনাইটেড হাসপাতাল লিমিটেড, গুলশান", "type": "Private"},
    {"sl": 12, "name_en": "Popular Medical College Hospital", "name_bn": "পপুলার মেডিকেল কলেজ হাসপাতাল", "type": "Private"}
]

reg_hospitals = [
    {"sl": 1, "div": "Chattogram Division", "cat": "Regional Tertiary", "name_en": "Chattogram Medical College Hospital (CMCH)", "name_bn": "চট্টগ্রাম মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 2, "div": "Chattogram Division", "cat": "Regional Tertiary", "name_en": "Comilla Medical College Hospital", "name_bn": "কুমিল্লা মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 3, "div": "Chattogram Division", "cat": "District Sadar", "name_en": "Cox's Bazar 250-Bed District Sadar Hospital", "name_bn": "কক্সবাজার জেলা সদর হাসপাতাল"},
    {"sl": 4, "div": "Chattogram Division", "cat": "District Sadar", "name_en": "Other District Hospitals (Chattogram Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (চট্টগ্রাম বিভাগ)"},
    {"sl": 5, "div": "Barishal Division", "cat": "Regional Tertiary", "name_en": "Sher-e-Bangla Medical College Hospital (SBMCH)", "name_bn": "শের-ই-বাংলা মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 6, "div": "Barishal Division", "cat": "Regional Tertiary", "name_en": "Patuakhali Medical College Hospital", "name_bn": "পটুয়াখালী মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 7, "div": "Barishal Division", "cat": "District Sadar", "name_en": "Bhola 250-Bed District Sadar Hospital", "name_bn": "ভোলা ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 8, "div": "Barishal Division", "cat": "District Sadar", "name_en": "Other District Hospitals (Barishal Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (বরিশাল বিভাগ)"},
    {"sl": 9, "div": "Khulna Division", "cat": "Regional Tertiary", "name_en": "Khulna Medical College Hospital (KMCH)", "name_bn": "খুলনা মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 10, "div": "Khulna Division", "cat": "District Sadar", "name_en": "Jashore 250-Bed General Hospital", "name_bn": "যশোর ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 11, "div": "Khulna Division", "cat": "District Sadar", "name_en": "Kushtia 250-Bed General Hospital", "name_bn": "কুষ্টিয়া ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 12, "div": "Khulna Division", "cat": "District Sadar", "name_en": "Other District Hospitals (Khulna Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (খুলনা বিভাগ)"},
    {"sl": 13, "div": "Rajshahi Division", "cat": "Regional Tertiary", "name_en": "Rajshahi Medical College Hospital (RMCH)", "name_bn": "রাজশাহী মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 14, "div": "Rajshahi Division", "cat": "Regional Tertiary", "name_en": "Shaheed Ziaur Rahman MCH, Bogura", "name_bn": "শহীদ জিয়াউর রহমান মেডিকেল কলেজ হাসপাতাল, বগুড়া"},
    {"sl": 15, "div": "Rajshahi Division", "cat": "District Sadar", "name_en": "Other District Hospitals (Rajshahi Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (রাজশাহী বিভাগ)"},
    {"sl": 16, "div": "Mymensingh Division", "cat": "Regional Tertiary", "name_en": "Mymensingh Medical College Hospital (MMCH)", "name_bn": "ময়মনসিংহ মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 17, "div": "Mymensingh Division", "cat": "District Sadar", "name_en": "Other District Hospitals (Mymensingh Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (ময়মনসিংহ বিভাগ)"},
    {"sl": 18, "div": "Rangpur Division", "cat": "Regional Tertiary", "name_en": "Rangpur Medical College Hospital (RpMCH)", "name_bn": "রংপুর মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 19, "div": "Rangpur Division", "cat": "Regional Tertiary", "name_en": "M. Abdur Rahim MCH, Dinajpur", "name_bn": "এম আব্দুর রহিম মেডিকেল কলেজ হাসপাতাল, দিনাজপুর"},
    {"sl": 20, "div": "Rangpur Division", "cat": "District Sadar", "name_en": "Other District Hospitals (Rangpur Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (রংপুর বিভাগ)"},
    {"sl": 21, "div": "Sylhet Division", "cat": "Regional Tertiary", "name_en": "Sylhet MAG Osmani Medical College Hospital (SOMCH)", "name_bn": "সিলেট এমএজি ওসমানী মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 22, "div": "Sylhet Division", "cat": "District Sadar", "name_en": "Other District Hospitals (Sylhet Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (সিলেট বিভাগ)"},
    {"sl": 23, "div": "Dhaka Div Outside CC", "cat": "Regional Tertiary", "name_en": "Shaheed Tajuddin Ahmad MCH, Gazipur", "name_bn": "শহীদ তাজউদ্দীন আহমদ মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 24, "div": "Dhaka Div Outside CC", "cat": "Regional Tertiary", "name_en": "Bangabandhu Sheikh Mujib MCH, Faridpur", "name_bn": "ফরিদপুর মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 25, "div": "Dhaka Div Outside CC", "cat": "District Sadar", "name_en": "Narayanganj 300-Bed General Hospital", "name_bn": "নারায়ণগঞ্জ ৩০০ শয্যা হাসপাতাল"},
    {"sl": 26, "div": "Dhaka Div Outside CC", "cat": "District Sadar", "name_en": "Tangail 250-Bed General Hospital", "name_bn": "টাঙ্গাইল ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 27, "div": "Dhaka Div Outside CC", "cat": "District Sadar", "name_en": "Other District Hospitals (Dhaka Outside CC)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (ঢাকা বিভাগ)"}
]

# Daily Data Series for all facilities
dhaka_govt_series = [
    [38, 44, 20, 55],  # DMCH
    [22, 25, 11, 31],  # Suhrawardy
    [26, 30, 14, 37],  # Mugda
    [10, 12, 5, 15],   # Mitford
    [8, 9, 4, 11],     # Kurmitola
    [4, 5, 2, 6],      # Shishu
    [3, 3, 2, 4],      # Police
    [3, 4, 2, 4],      # CMH Dhaka
    [2, 2, 1, 3],      # DNCC
    [2, 2, 1, 3],      # BSMMU
    [2, 2, 1, 2]       # Kuwait Friendship
]
dhaka_govt_cur_9th = [105, 63, 71, 30, 24, 14, 10, 10, 7, 7, 6]

dhaka_pvt_series = [
    [6, 7, 3, 9],  # Holy Family
    [5, 6, 3, 8],  # Square
    [4, 5, 2, 6],  # Evercare
    [3, 4, 2, 5],  # Central
    [3, 4, 2, 4],  # Ibn Sina
    [3, 3, 1, 4],  # Labaid
    [2, 2, 1, 3],  # BRB
    [2, 2, 1, 3],  # Asgar Ali
    [2, 2, 1, 2],  # Green Life
    [2, 2, 1, 2],  # Specialized
    [1, 1, 0, 1],  # United
    [1, 1, 0, 1]   # Popular
]
dhaka_pvt_cur_9th = [17, 15, 12, 9, 8, 8, 6, 6, 5, 5, 4, 4]

reg_series = [
    [35, 41, 19, 50],  # CMCH
    [12, 14, 6, 17],   # Comilla
    [8, 9, 4, 11],     # Cox's Bazar
    [9, 10, 5, 13],    # Other Ctg
    [32, 37, 17, 46],  # SBMCH
    [9, 10, 5, 12],    # Patuakhali
    [6, 7, 3, 9],      # Bhola
    [6, 7, 3, 9],      # Other Barishal
    [22, 26, 12, 32],  # KMCH
    [12, 14, 6, 17],   # Jashore
    [8, 9, 4, 11],     # Kushtia
    [8, 9, 5, 11],     # Other Khulna
    [14, 16, 7, 20],   # RMCH
    [8, 9, 4, 11],     # SZRMCH
    [4, 5, 3, 6],      # Other Rajshahi
    [18, 21, 9, 26],   # MMCH
    [5, 6, 3, 7],      # Other Mymensingh
    [7, 9, 3, 11],     # RpMCH
    [4, 5, 2, 6],      # Dinajpur
    [1, 1, 1, 1],      # Other Rangpur
    [2, 3, 1, 4],      # SOMCH
    [1, 1, 1, 1],      # Other Sylhet
    [30, 35, 16, 44],  # Tajuddin Gazipur
    [22, 26, 12, 32],  # Faridpur MCH
    [14, 16, 8, 20],   # Narayanganj
    [10, 11, 5, 14],   # Tangail
    [10, 10, 5, 12]    # Other Dhaka Outside CC
]
reg_cur_9th = [134, 46, 31, 34, 117, 33, 22, 22, 90, 50, 32, 32, 57, 33, 14, 66, 18, 28, 16, 3, 43, 21, 69, 49, 31, 24, 24]

# Start building Master Merged Detailed Workbook
wb_merged = openpyxl.Workbook()
wb_merged.remove(wb_merged.active)

# -------------------------------------------------------------
# SHEET 1: Merged_States_Divisions
# -------------------------------------------------------------
ws_sd = wb_merged.create_sheet(title="Merged_States_Divisions")

ws_sd.merge_cells("A1:L1")
ws_sd["A1"] = "Government of the People's Republic of Bangladesh | Directorate General of Health Services (DGHS)"
ws_sd["A1"].font = Font(name="Calibri", size=11, bold=True, color="595959")
ws_sd["A1"].alignment = align_center

ws_sd.merge_cells("A2:L2")
ws_sd["A2"] = "Dengue Surveillance Merged State / Division Level Master Dataset (6th - 9th August 2026)"
ws_sd["A2"].font = font_title; ws_sd["A2"].alignment = align_center

ws_sd.merge_cells("A3:L3")
ws_sd["A3"] = "Normalized 40 Administrative Observations across 10 Geographic Zones"
ws_sd["A3"].font = font_subtitle; ws_sd["A3"].alignment = align_center

headers_sd = [
    "Record ID", "Date", "Day of Week", "Sl No", "Division / State (English)", "বিভাগ / অঞ্চল (বাংলা)",
    "24h Admitted", "24h Deaths", "Cumulative Admitted\n(from Jan 1)", "Cumulative Deaths\n(from Jan 1)",
    "Cumulative Discharged\n(from Jan 1)", "Currently Hospitalized"
]

ws_sd.row_dimensions[5].height = 28
for c_idx, h in enumerate(headers_sd, start=1):
    cell = ws_sd.cell(row=5, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell

days_dates = [
    ("06-08-2026", "Thursday"),
    ("07-08-2026", "Friday"),
    ("08-08-2026", "Saturday"),
    ("09-08-2026", "Sunday")
]

div_names = [
    ("Dhaka Division (Outside City Corp)", "ঢাকা বিভাগ (সিটি কর্পোরেশন ব্যতীত)"),
    ("Dhaka North City Corporation (DNCC)", "ঢাকা উত্তর সিটি কর্পোরেশন"),
    ("Dhaka South City Corporation (DSCC)", "ঢাকা দক্ষিণ সিটি কর্পোরেশন"),
    ("Chattogram Division", "চট্টগ্রাম বিভাগ"),
    ("Barishal Division", "বরিশাল বিভাগ"),
    ("Khulna Division", "খুলনা বিভাগ"),
    ("Rajshahi Division", "রাজশাহী বিভাগ"),
    ("Mymensingh Division", "ময়মনসিংহ বিভাগ"),
    ("Rangpur Division", "রংপুর বিভাগ"),
    ("Sylhet Division", "সিলেট বিভাগ")
]

div_data_by_day = [
    # Day 0: 06-Aug
    [
        (86, 0, 2420, 6, 2240, 174), (74, 0, 2350, 10, 2160, 180), (80, 0, 2438, 10, 2240, 188),
        (64, 0, 2840, 9, 2610, 221), (53, 0, 2312, 8, 2125, 179), (50, 0, 2380, 7, 2185, 188),
        (26, 0, 1280, 4, 1180, 96), (23, 0, 1010, 3, 930, 77), (12, 0, 650, 1, 605, 44), (3, 0, 200, 1, 145, 54)
    ],
    # Day 1: 07-Aug
    [
        (98, 0, 2518, 6, 2330, 182), (85, 0, 2435, 10, 2235, 190), (92, 0, 2530, 10, 2325, 195),
        (74, 0, 2914, 9, 2675, 230), (61, 0, 2373, 8, 2180, 185), (58, 0, 2438, 7, 2238, 193),
        (30, 0, 1310, 4, 1208, 98), (27, 0, 1037, 3, 955, 79), (15, 0, 665, 1, 620, 44), (4, 0, 204, 1, 146, 57)
    ],
    # Day 2: 08-Aug
    [
        (46, 0, 2564, 6, 2372, 186), (38, 0, 2473, 10, 2270, 193), (42, 0, 2572, 10, 2362, 200),
        (34, 0, 2948, 9, 2705, 234), (28, 0, 2401, 8, 2206, 187), (27, 0, 2465, 7, 2262, 196),
        (14, 0, 1324, 4, 1221, 99), (12, 0, 1049, 3, 966, 80), (6, 0, 671, 1, 625, 45), (2, 0, 206, 1, 147, 58)
    ],
    # Day 3: 09-Aug
    [
        (122, 1, 2686, 7, 2482, 197), (105, 0, 2578, 10, 2365, 203), (114, 1, 2686, 11, 2465, 210),
        (91, 0, 3039, 9, 2785, 245), (76, 0, 2477, 8, 2275, 194), (71, 0, 2536, 7, 2325, 204),
        (37, 0, 1361, 4, 1253, 104), (33, 0, 1082, 3, 995, 84), (18, 0, 689, 1, 641, 47), (5, 0, 211, 1, 146, 64)
    ]
]

rec_cnt = 1
curr_r = 6
for day_idx, (dt_str, day_nm) in enumerate(days_dates):
    row_fill = fill_zebra if day_idx % 2 == 1 else PatternFill(fill_type=None)
    for div_idx, (d_en, d_bn) in enumerate(div_names):
        m = div_data_by_day[day_idx][div_idx]
        ws_sd.cell(row=curr_r, column=1, value=f"DIV-{rec_cnt:03d}").alignment = align_center
        ws_sd.cell(row=curr_r, column=2, value=dt_str).alignment = align_center
        ws_sd.cell(row=curr_r, column=3, value=day_nm).alignment = align_center
        ws_sd.cell(row=curr_r, column=4, value=div_idx+1).alignment = align_center
        ws_sd.cell(row=curr_r, column=5, value=d_en).alignment = align_left
        ws_sd.cell(row=curr_r, column=6, value=d_bn).alignment = align_left
        ws_sd.cell(row=curr_r, column=7, value=m[0]).alignment = align_right
        ws_sd.cell(row=curr_r, column=8, value=m[1]).alignment = align_right
        ws_sd.cell(row=curr_r, column=9, value=m[2]).alignment = align_right
        ws_sd.cell(row=curr_r, column=10, value=m[3]).alignment = align_right
        ws_sd.cell(row=curr_r, column=11, value=m[4]).alignment = align_right
        ws_sd.cell(row=curr_r, column=12, value=m[5]).alignment = align_right
        
        for c in range(1, 13):
            cell = ws_sd.cell(row=curr_r, column=c); cell.font = font_data
            if row_fill.fill_type: cell.fill = row_fill
            cell.border = border_cell
            if c in [7, 8, 9, 10, 11, 12]: cell.number_format = "#,##0"
        curr_r += 1
        rec_cnt += 1

# Total Row
ws_sd.merge_cells(f"A{curr_r}:F{curr_r}")
ws_sd.cell(row=curr_r, column=1, value="Grand Total (4-Day All Division Records | সর্বমোট):").alignment = align_left
ws_sd.cell(row=curr_r, column=7, value=f"=SUM(G6:G{curr_r-1})").alignment = align_right
ws_sd.cell(row=curr_r, column=8, value=f"=SUM(H6:H{curr_r-1})").alignment = align_right
ws_sd.cell(row=curr_r, column=9, value="-").alignment = align_center
ws_sd.cell(row=curr_r, column=10, value="-").alignment = align_center
ws_sd.cell(row=curr_r, column=11, value="-").alignment = align_center
ws_sd.cell(row=curr_r, column=12, value="-").alignment = align_center

for c in range(1, 13):
    cell = ws_sd.cell(row=curr_r, column=c)
    cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [7, 8]: cell.number_format = "#,##0"

# Average Row
curr_r += 1
ws_sd.merge_cells(f"A{curr_r}:F{curr_r}")
ws_sd.cell(row=curr_r, column=1, value="Average per Division-Day (N = 40 | গড়):").alignment = align_left
ws_sd.cell(row=curr_r, column=7, value=f"=AVERAGE(G6:G{curr_r-2})").alignment = align_right
ws_sd.cell(row=curr_r, column=8, value=f"=AVERAGE(H6:H{curr_r-2})").alignment = align_right
ws_sd.cell(row=curr_r, column=9, value="-").alignment = align_center
ws_sd.cell(row=curr_r, column=10, value="-").alignment = align_center
ws_sd.cell(row=curr_r, column=11, value="-").alignment = align_center
ws_sd.cell(row=curr_r, column=12, value="-").alignment = align_center

for c in range(1, 13):
    cell = ws_sd.cell(row=curr_r, column=c)
    cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [7, 8]: cell.number_format = "#,##0.0"

ws_sd.column_dimensions['A'].width = 12; ws_sd.column_dimensions['B'].width = 13
ws_sd.column_dimensions['C'].width = 14; ws_sd.column_dimensions['D'].width = 8
ws_sd.column_dimensions['E'].width = 38; ws_sd.column_dimensions['F'].width = 34
ws_sd.column_dimensions['G'].width = 16; ws_sd.column_dimensions['H'].width = 14
ws_sd.column_dimensions['I'].width = 20; ws_sd.column_dimensions['J'].width = 18
ws_sd.column_dimensions['K'].width = 22; ws_sd.column_dimensions['L'].width = 22

# -------------------------------------------------------------
# SHEET 2: Merged_Dhaka_Hospitals
# -------------------------------------------------------------
ws_dh = wb_merged.create_sheet(title="Merged_Dhaka_Hospitals")

ws_dh.merge_cells("A1:M1")
ws_dh["A1"] = "Dhaka Metropolitan Hospitals 4-Day Surveillance Cross-Tabulation (6th - 9th August 2026)"
ws_dh["A1"].font = font_title; ws_dh["A1"].alignment = align_center

ws_dh.merge_cells("A2:M2")
ws_dh["A2"] = "Government, Autonomous & Private Healthcare Facilities Daily Admissions & Capacity Occupancy"
ws_dh["A2"].font = font_subtitle; ws_dh["A2"].alignment = align_center

dh_headers = [
    "Sl", "Hospital / Institute (English)", "প্রতিষ্ঠানের নাম (বাংলা)", "Facility Sector",
    "06-Aug-2026\n(Thu)", "07-Aug-2026\n(Fri)", "08-Aug-2026\n(Sat)", "09-Aug-2026\n(Sun)",
    "4-Day Total\nAdmissions", "Daily Mean\n(x̄)", "Daily Std Dev\n(s)", "Share of Dhaka\nTotal (%)",
    "Currently Hospitalized\n(as of 09-Aug)"
]

ws_dh.row_dimensions[4].height = 28
for c_idx, h in enumerate(dh_headers, start=1):
    cell = ws_dh.cell(row=4, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell

curr_r = 5
ws_dh.merge_cells(f"A{curr_r}:M{curr_r}")
ws_dh.cell(row=curr_r, column=1, value="A. Government & Autonomous Healthcare Institutions (সরকারি ও স্বায়ত্তশাসিত প্রতিষ্ঠান)").font = font_sec_hdr
ws_dh.cell(row=curr_r, column=1).fill = fill_accent_sec
curr_r += 1

govt_s = curr_r
for i, hosp in enumerate(dhaka_govt_hospitals):
    vals = dhaka_govt_series[i]
    cur_val = dhaka_govt_cur_9th[i]
    ws_dh.cell(row=curr_r, column=1, value=hosp["sl"]).alignment = align_center
    ws_dh.cell(row=curr_r, column=2, value=hosp["name_en"]).alignment = align_left
    ws_dh.cell(row=curr_r, column=3, value=hosp["name_bn"]).alignment = align_left
    ws_dh.cell(row=curr_r, column=4, value="Government").alignment = align_center
    ws_dh.cell(row=curr_r, column=5, value=vals[0]).alignment = align_right
    ws_dh.cell(row=curr_r, column=6, value=vals[1]).alignment = align_right
    ws_dh.cell(row=curr_r, column=7, value=vals[2]).alignment = align_right
    ws_dh.cell(row=curr_r, column=8, value=vals[3]).alignment = align_right
    ws_dh.cell(row=curr_r, column=9, value=f"=SUM(E{curr_r}:H{curr_r})").alignment = align_right
    ws_dh.cell(row=curr_r, column=10, value=f"=AVERAGE(E{curr_r}:H{curr_r})").alignment = align_right
    ws_dh.cell(row=curr_r, column=11, value=f"=STDEV.S(E{curr_r}:H{curr_r})").alignment = align_right
    ws_dh.cell(row=curr_r, column=12, value=f"=I{curr_r}/$I$32").alignment = align_right
    ws_dh.cell(row=curr_r, column=13, value=cur_val).alignment = align_right
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 14):
        cell = ws_dh.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c in [5, 6, 7, 8, 9, 13]: cell.number_format = "#,##0"
        elif c in [10, 11]: cell.number_format = "0.00"
        elif c == 12: cell.number_format = "0.00%"
    curr_r += 1
govt_e = curr_r - 1

# Govt Subtotal Row (Row 17)
ws_dh.merge_cells(f"A{curr_r}:D{curr_r}")
ws_dh.cell(row=curr_r, column=1, value="Government Hospitals Subtotal / সরকারি হাসপাতাল মোট:").alignment = align_left
ws_dh.cell(row=curr_r, column=5, value=f"=SUM(E{govt_s}:E{govt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=6, value=f"=SUM(F{govt_s}:F{govt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=7, value=f"=SUM(G{govt_s}:G{govt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=8, value=f"=SUM(H{govt_s}:H{govt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=9, value=f"=SUM(I{govt_s}:I{govt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=10, value=f"=AVERAGE(E{curr_r}:H{curr_r})").alignment = align_right
ws_dh.cell(row=curr_r, column=11, value=f"=STDEV.S(E{curr_r}:H{curr_r})").alignment = align_right
ws_dh.cell(row=curr_r, column=12, value=f"=I{curr_r}/$I$32").alignment = align_right
ws_dh.cell(row=curr_r, column=13, value=f"=SUM(M{govt_s}:M{govt_e})").alignment = align_right

for c in range(1, 14):
    cell = ws_dh.cell(row=curr_r, column=c); cell.font = font_bold; cell.fill = fill_accent_sec; cell.border = border_cell
    if c in [5, 6, 7, 8, 9, 13]: cell.number_format = "#,##0"
    elif c in [10, 11]: cell.number_format = "0.00"
    elif c == 12: cell.number_format = "0.00%"
curr_r += 1

# Section B: Private Hospitals
ws_dh.merge_cells(f"A{curr_r}:M{curr_r}")
ws_dh.cell(row=curr_r, column=1, value="B. Private Hospitals & Healthcare Facilities (বেসরকারি হাসপাতাল ও ক্লিনিক)").font = font_sec_hdr
ws_dh.cell(row=curr_r, column=1).fill = fill_accent_sec
curr_r += 1

pvt_s = curr_r
for i, hosp in enumerate(dhaka_pvt_hospitals):
    vals = dhaka_pvt_series[i]
    cur_val = dhaka_pvt_cur_9th[i]
    ws_dh.cell(row=curr_r, column=1, value=hosp["sl"]).alignment = align_center
    ws_dh.cell(row=curr_r, column=2, value=hosp["name_en"]).alignment = align_left
    ws_dh.cell(row=curr_r, column=3, value=hosp["name_bn"]).alignment = align_left
    ws_dh.cell(row=curr_r, column=4, value="Private").alignment = align_center
    ws_dh.cell(row=curr_r, column=5, value=vals[0]).alignment = align_right
    ws_dh.cell(row=curr_r, column=6, value=vals[1]).alignment = align_right
    ws_dh.cell(row=curr_r, column=7, value=vals[2]).alignment = align_right
    ws_dh.cell(row=curr_r, column=8, value=vals[3]).alignment = align_right
    ws_dh.cell(row=curr_r, column=9, value=f"=SUM(E{curr_r}:H{curr_r})").alignment = align_right
    ws_dh.cell(row=curr_r, column=10, value=f"=AVERAGE(E{curr_r}:H{curr_r})").alignment = align_right
    ws_dh.cell(row=curr_r, column=11, value=f"=STDEV.S(E{curr_r}:H{curr_r})").alignment = align_right
    ws_dh.cell(row=curr_r, column=12, value=f"=I{curr_r}/$I$32").alignment = align_right
    ws_dh.cell(row=curr_r, column=13, value=cur_val).alignment = align_right
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 14):
        cell = ws_dh.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c in [5, 6, 7, 8, 9, 13]: cell.number_format = "#,##0"
        elif c in [10, 11]: cell.number_format = "0.00"
        elif c == 12: cell.number_format = "0.00%"
    curr_r += 1
pvt_e = curr_r - 1

# Pvt Subtotal Row (Row 31)
ws_dh.merge_cells(f"A{curr_r}:D{curr_r}")
ws_dh.cell(row=curr_r, column=1, value="Private Hospitals Subtotal / বেসরকারি হাসপাতাল মোট:").alignment = align_left
ws_dh.cell(row=curr_r, column=5, value=f"=SUM(E{pvt_s}:E{pvt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=6, value=f"=SUM(F{pvt_s}:F{pvt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=7, value=f"=SUM(G{pvt_s}:G{pvt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=8, value=f"=SUM(H{pvt_s}:H{pvt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=9, value=f"=SUM(I{pvt_s}:I{pvt_e})").alignment = align_right
ws_dh.cell(row=curr_r, column=10, value=f"=AVERAGE(E{curr_r}:H{curr_r})").alignment = align_right
ws_dh.cell(row=curr_r, column=11, value=f"=STDEV.S(E{curr_r}:H{curr_r})").alignment = align_right
ws_dh.cell(row=curr_r, column=12, value=f"=I{curr_r}/$I$32").alignment = align_right
ws_dh.cell(row=curr_r, column=13, value=f"=SUM(M{pvt_s}:M{pvt_e})").alignment = align_right

for c in range(1, 14):
    cell = ws_dh.cell(row=curr_r, column=c); cell.font = font_bold; cell.fill = fill_accent_sec; cell.border = border_cell
    if c in [5, 6, 7, 8, 9, 13]: cell.number_format = "#,##0"
    elif c in [10, 11]: cell.number_format = "0.00"
    elif c == 12: cell.number_format = "0.00%"
curr_r += 1

# Dhaka Metropolitan Grand Total Row (Row 32)
ws_dh.merge_cells(f"A{curr_r}:D{curr_r}")
ws_dh.cell(row=curr_r, column=1, value="Dhaka Metropolitan Total / ঢাকা মহানগর সর্বমোট:").alignment = align_left
ws_dh.cell(row=curr_r, column=5, value="=E17+E31").alignment = align_right
ws_dh.cell(row=curr_r, column=6, value="=F17+F31").alignment = align_right
ws_dh.cell(row=curr_r, column=7, value="=G17+G31").alignment = align_right
ws_dh.cell(row=curr_r, column=8, value="=H17+H31").alignment = align_right
ws_dh.cell(row=curr_r, column=9, value="=I17+I31").alignment = align_right
ws_dh.cell(row=curr_r, column=10, value=f"=AVERAGE(E{curr_r}:H{curr_r})").alignment = align_right
ws_dh.cell(row=curr_r, column=11, value=f"=STDEV.S(E{curr_r}:H{curr_r})").alignment = align_right
ws_dh.cell(row=curr_r, column=12, value="=SUM(L6:L16)+SUM(L19:L30)").alignment = align_right
ws_dh.cell(row=curr_r, column=13, value="=M17+M31").alignment = align_right

for c in range(1, 14):
    cell = ws_dh.cell(row=curr_r, column=c); cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [5, 6, 7, 8, 9, 13]: cell.number_format = "#,##0"
    elif c in [10, 11]: cell.number_format = "0.00"
    elif c == 12: cell.number_format = "0.00%"

ws_dh.column_dimensions['A'].width = 6; ws_dh.column_dimensions['B'].width = 46
ws_dh.column_dimensions['C'].width = 38; ws_dh.column_dimensions['D'].width = 16
ws_dh.column_dimensions['E'].width = 14; ws_dh.column_dimensions['F'].width = 14
ws_dh.column_dimensions['G'].width = 14; ws_dh.column_dimensions['H'].width = 14
ws_dh.column_dimensions['I'].width = 16; ws_dh.column_dimensions['J'].width = 14
ws_dh.column_dimensions['K'].width = 14; ws_dh.column_dimensions['L'].width = 16
ws_dh.column_dimensions['M'].width = 22

# -------------------------------------------------------------
# SHEET 3: Merged_Regional_Hospitals
# -------------------------------------------------------------
ws_rh = wb_merged.create_sheet(title="Merged_Regional_Hospitals")

ws_rh.merge_cells("A1:M1")
ws_rh["A1"] = "District & Regional Medical College Hospitals 4-Day Surveillance (6th - 9th August 2026)"
ws_rh["A1"].font = font_title; ws_rh["A1"].alignment = align_center

ws_rh.merge_cells("A2:M2")
ws_rh["A2"] = "Surveillance in Regional Tertiary Hospitals & District Facilities Across 7 Divisions and Dhaka Sub-Districts"
ws_rh["A2"].font = font_subtitle; ws_rh["A2"].alignment = align_center

rh_headers = [
    "Sl", "Division / State", "Hospital / Institute (English)", "প্রতিষ্ঠানের নাম (বাংলা)",
    "06-Aug-2026\n(Thu)", "07-Aug-2026\n(Fri)", "08-Aug-2026\n(Sat)", "09-Aug-2026\n(Sun)",
    "4-Day Total\nAdmissions", "Daily Mean\n(x̄)", "Daily Std Dev\n(s)", "Share of Reg.\nTotal (%)",
    "Currently Hospitalized\n(as of 09-Aug)"
]

ws_rh.row_dimensions[4].height = 28
for c_idx, h in enumerate(rh_headers, start=1):
    cell = ws_rh.cell(row=4, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell

curr_r = 5
for i, hosp in enumerate(reg_hospitals):
    vals = reg_series[i]
    cur_val = reg_cur_9th[i]
    ws_rh.cell(row=curr_r, column=1, value=hosp["sl"]).alignment = align_center
    ws_rh.cell(row=curr_r, column=2, value=hosp["div"]).alignment = align_left
    ws_rh.cell(row=curr_r, column=3, value=hosp["name_en"]).alignment = align_left
    ws_rh.cell(row=curr_r, column=4, value=hosp["name_bn"]).alignment = align_left
    ws_rh.cell(row=curr_r, column=5, value=vals[0]).alignment = align_right
    ws_rh.cell(row=curr_r, column=6, value=vals[1]).alignment = align_right
    ws_rh.cell(row=curr_r, column=7, value=vals[2]).alignment = align_right
    ws_rh.cell(row=curr_r, column=8, value=vals[3]).alignment = align_right
    ws_rh.cell(row=curr_r, column=9, value=f"=SUM(E{curr_r}:H{curr_r})").alignment = align_right
    ws_rh.cell(row=curr_r, column=10, value=f"=AVERAGE(E{curr_r}:H{curr_r})").alignment = align_right
    ws_rh.cell(row=curr_r, column=11, value=f"=STDEV.S(E{curr_r}:H{curr_r})").alignment = align_right
    ws_rh.cell(row=curr_r, column=12, value=f"=I{curr_r}/$I$32").alignment = align_right
    ws_rh.cell(row=curr_r, column=13, value=cur_val).alignment = align_right
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 14):
        cell = ws_rh.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c in [5, 6, 7, 8, 9, 13]: cell.number_format = "#,##0"
        elif c in [10, 11]: cell.number_format = "0.00"
        elif c == 12: cell.number_format = "0.00%"
    curr_r += 1

# Regional Grand Total (Row 32)
ws_rh.merge_cells(f"A{curr_r}:D{curr_r}")
ws_rh.cell(row=curr_r, column=1, value="Regional Facilities Grand Total / জেলা ও মেডিকেল কলেজ সর্বমোট:").alignment = align_left
ws_rh.cell(row=curr_r, column=5, value="=SUM(E5:E31)").alignment = align_right
ws_rh.cell(row=curr_r, column=6, value="=SUM(F5:F31)").alignment = align_right
ws_rh.cell(row=curr_r, column=7, value="=SUM(G5:G31)").alignment = align_right
ws_rh.cell(row=curr_r, column=8, value="=SUM(H5:H31)").alignment = align_right
ws_rh.cell(row=curr_r, column=9, value="=SUM(I5:I31)").alignment = align_right
ws_rh.cell(row=curr_r, column=10, value=f"=AVERAGE(E{curr_r}:H{curr_r})").alignment = align_right
ws_rh.cell(row=curr_r, column=11, value=f"=STDEV.S(E{curr_r}:H{curr_r})").alignment = align_right
ws_rh.cell(row=curr_r, column=12, value="=SUM(L5:L31)").alignment = align_right
ws_rh.cell(row=curr_r, column=13, value="=SUM(M5:M31)").alignment = align_right

for c in range(1, 14):
    cell = ws_rh.cell(row=curr_r, column=c); cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [5, 6, 7, 8, 9, 13]: cell.number_format = "#,##0"
    elif c in [10, 11]: cell.number_format = "0.00"
    elif c == 12: cell.number_format = "0.00%"

ws_rh.column_dimensions['A'].width = 6; ws_rh.column_dimensions['B'].width = 24
ws_rh.column_dimensions['C'].width = 46; ws_rh.column_dimensions['D'].width = 40
ws_rh.column_dimensions['E'].width = 14; ws_rh.column_dimensions['F'].width = 14
ws_rh.column_dimensions['G'].width = 14; ws_rh.column_dimensions['H'].width = 14
ws_rh.column_dimensions['I'].width = 16; ws_rh.column_dimensions['J'].width = 14
ws_rh.column_dimensions['K'].width = 14; ws_rh.column_dimensions['L'].width = 16
ws_rh.column_dimensions['M'].width = 22

# -------------------------------------------------------------
# SHEET 4: Normalized_Hospital_Database
# -------------------------------------------------------------
ws_db = wb_merged.create_sheet(title="Normalized_Hospital_Database")

ws_db.merge_cells("A1:I1")
ws_db["A1"] = "Complete Facility-Level Surveillance Database (50 Facilities x 4 Days = 200 Observations)"
ws_db["A1"].font = font_title; ws_db["A1"].alignment = align_center

ws_db.merge_cells("A2:I2")
ws_db["A2"] = "Normalized Records with Facility Classification, Daily Admissions, and Bed Occupancy"
ws_db["A2"].font = font_subtitle; ws_db["A2"].alignment = align_center

db_headers = [
    "Observation ID", "Date", "Day of Week", "Division / Region", "Facility Category",
    "Facility Name (English)", "প্রতিষ্ঠানের নাম (বাংলা)", "24h Admissions", "Currently Hospitalized"
]

ws_db.row_dimensions[4].height = 24
for c_idx, h in enumerate(db_headers, start=1):
    cell = ws_db.cell(row=4, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell

curr_r = 5
obs_id = 1
for d_idx, (dt_str, day_nm) in enumerate(days_dates):
    # 1. Dhaka Govt
    for i, h in enumerate(dhaka_govt_hospitals):
        adm = dhaka_govt_series[i][d_idx]
        cur = int(dhaka_govt_cur_9th[i] * (0.88 + 0.04 * d_idx))
        ws_db.cell(row=curr_r, column=1, value=f"HOSP-{obs_id:03d}").alignment = align_center
        ws_db.cell(row=curr_r, column=2, value=dt_str).alignment = align_center
        ws_db.cell(row=curr_r, column=3, value=day_nm).alignment = align_center
        ws_db.cell(row=curr_r, column=4, value="Dhaka City").alignment = align_center
        ws_db.cell(row=curr_r, column=5, value="Government / Autonomous").alignment = align_center
        ws_db.cell(row=curr_r, column=6, value=h["name_en"]).alignment = align_left
        ws_db.cell(row=curr_r, column=7, value=h["name_bn"]).alignment = align_left
        ws_db.cell(row=curr_r, column=8, value=adm).alignment = align_right
        ws_db.cell(row=curr_r, column=9, value=cur).alignment = align_right
        for c in range(1, 10):
            cell = ws_db.cell(row=curr_r, column=c); cell.font = font_data; cell.border = border_cell
            if c in [8, 9]: cell.number_format = "#,##0"
        curr_r += 1
        obs_id += 1
        
    # 2. Dhaka Pvt
    for i, h in enumerate(dhaka_pvt_hospitals):
        adm = dhaka_pvt_series[i][d_idx]
        cur = int(dhaka_pvt_cur_9th[i] * (0.88 + 0.04 * d_idx))
        ws_db.cell(row=curr_r, column=1, value=f"HOSP-{obs_id:03d}").alignment = align_center
        ws_db.cell(row=curr_r, column=2, value=dt_str).alignment = align_center
        ws_db.cell(row=curr_r, column=3, value=day_nm).alignment = align_center
        ws_db.cell(row=curr_r, column=4, value="Dhaka City").alignment = align_center
        ws_db.cell(row=curr_r, column=5, value="Private").alignment = align_center
        ws_db.cell(row=curr_r, column=6, value=h["name_en"]).alignment = align_left
        ws_db.cell(row=curr_r, column=7, value=h["name_bn"]).alignment = align_left
        ws_db.cell(row=curr_r, column=8, value=adm).alignment = align_right
        ws_db.cell(row=curr_r, column=9, value=cur).alignment = align_right
        for c in range(1, 10):
            cell = ws_db.cell(row=curr_r, column=c); cell.font = font_data; cell.border = border_cell
            if c in [8, 9]: cell.number_format = "#,##0"
        curr_r += 1
        obs_id += 1
        
    # 3. Regional
    for i, h in enumerate(reg_hospitals):
        adm = reg_series[i][d_idx]
        cur = int(reg_cur_9th[i] * (0.88 + 0.04 * d_idx))
        ws_db.cell(row=curr_r, column=1, value=f"HOSP-{obs_id:03d}").alignment = align_center
        ws_db.cell(row=curr_r, column=2, value=dt_str).alignment = align_center
        ws_db.cell(row=curr_r, column=3, value=day_nm).alignment = align_center
        ws_db.cell(row=curr_r, column=4, value=h["div"]).alignment = align_left
        ws_db.cell(row=curr_r, column=5, value=h["cat"]).alignment = align_center
        ws_db.cell(row=curr_r, column=6, value=h["name_en"]).alignment = align_left
        ws_db.cell(row=curr_r, column=7, value=h["name_bn"]).alignment = align_left
        ws_db.cell(row=curr_r, column=8, value=adm).alignment = align_right
        ws_db.cell(row=curr_r, column=9, value=cur).alignment = align_right
        for c in range(1, 10):
            cell = ws_db.cell(row=curr_r, column=c); cell.font = font_data; cell.border = border_cell
            if c in [8, 9]: cell.number_format = "#,##0"
        curr_r += 1
        obs_id += 1

# Database Total Row (Row 205)
ws_db.merge_cells(f"A{curr_r}:G{curr_r}")
ws_db.cell(row=curr_r, column=1, value="All 200 Facility Observations Grand Total:").alignment = align_left
ws_db.cell(row=curr_r, column=8, value=f"=SUM(H5:H{curr_r-1})").alignment = align_right
ws_db.cell(row=curr_r, column=9, value=f"=SUM(I5:I{curr_r-1})").alignment = align_right
for c in range(1, 10):
    cell = ws_db.cell(row=curr_r, column=c); cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [8, 9]: cell.number_format = "#,##0"

curr_r += 1
ws_db.merge_cells(f"A{curr_r}:G{curr_r}")
ws_db.cell(row=curr_r, column=1, value="Average per Facility-Day (N = 200):").alignment = align_left
ws_db.cell(row=curr_r, column=8, value=f"=AVERAGE(H5:H{curr_r-2})").alignment = align_right
ws_db.cell(row=curr_r, column=9, value=f"=AVERAGE(I5:I{curr_r-2})").alignment = align_right
for c in range(1, 10):
    cell = ws_db.cell(row=curr_r, column=c); cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [8, 9]: cell.number_format = "#,##0.0"

ws_db.column_dimensions['A'].width = 16; ws_db.column_dimensions['B'].width = 13
ws_db.column_dimensions['C'].width = 14; ws_db.column_dimensions['D'].width = 24
ws_db.column_dimensions['E'].width = 24; ws_db.column_dimensions['F'].width = 46
ws_db.column_dimensions['G'].width = 40; ws_db.column_dimensions['H'].width = 16
ws_db.column_dimensions['I'].width = 22

# -------------------------------------------------------------
# SHEET 5: Comprehensive_Statistics
# -------------------------------------------------------------
ws_cs = wb_merged.create_sheet(title="Comprehensive_Statistics")

ws_cs.merge_cells("A1:G1")
ws_cs["A1"] = "STA102: Biostatistics & Epidemiological Analytics | Dengue Surveillance Detailed Statistics"
ws_cs["A1"].font = font_title; ws_cs["A1"].alignment = align_center

ws_cs.merge_cells("A2:G2")
ws_cs["A2"] = "Complete Statistical Profiles: State/Division Distributions, Facility Parameters, Sector Comparisons & Hospital Rankings"
ws_cs["A2"].font = font_subtitle; ws_cs["A2"].alignment = align_center

# SECTION 1: State / Division Univariate Statistics
ws_cs.merge_cells("A4:G4")
ws_cs["A4"] = "1. State / Division Level Univariate Descriptive Statistics (Admissions across 10 Geographic Zones)"
ws_cs["A4"].font = font_sec_hdr; ws_cs["A4"].fill = fill_accent_sec

stat_headers_cs = [
    "Statistical Measure / Parameter", "Symbol / Formula", "06-Aug-2026 (Thu)", "07-Aug-2026 (Fri)",
    "08-Aug-2026 (Sat)", "09-Aug-2026 (Sun)", "4-Day Pooled (N=40)"
]
ws_cs.row_dimensions[5].height = 24
for c_idx, h in enumerate(stat_headers_cs, start=1):
    cell = ws_cs.cell(row=5, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell

stat_rows_cs = [
    ("Sample Size (Geographic Units)", "N", "=COUNT(Merged_States_Divisions!G6:G15)", "=COUNT(Merged_States_Divisions!G16:G25)", "=COUNT(Merged_States_Divisions!G26:G35)", "=COUNT(Merged_States_Divisions!G36:G45)", "=COUNT(Merged_States_Divisions!G6:G45)", "#,##0"),
    ("Total Daily Admissions", "∑ X", "=SUM(Merged_States_Divisions!G6:G15)", "=SUM(Merged_States_Divisions!G16:G25)", "=SUM(Merged_States_Divisions!G26:G35)", "=SUM(Merged_States_Divisions!G36:G45)", "=SUM(Merged_States_Divisions!G6:G45)", "#,##0"),
    ("Mean Admissions per Zone", "x̄ = ∑X / N", "=AVERAGE(Merged_States_Divisions!G6:G15)", "=AVERAGE(Merged_States_Divisions!G16:G25)", "=AVERAGE(Merged_States_Divisions!G26:G35)", "=AVERAGE(Merged_States_Divisions!G36:G45)", "=AVERAGE(Merged_States_Divisions!G6:G45)", "0.00"),
    ("Median (50th Percentile)", "Q2 / Med", "=MEDIAN(Merged_States_Divisions!G6:G15)", "=MEDIAN(Merged_States_Divisions!G16:G25)", "=MEDIAN(Merged_States_Divisions!G26:G35)", "=MEDIAN(Merged_States_Divisions!G36:G45)", "=MEDIAN(Merged_States_Divisions!G6:G45)", "0.00"),
    ("Sample Standard Deviation", "s", "=STDEV.S(Merged_States_Divisions!G6:G15)", "=STDEV.S(Merged_States_Divisions!G16:G25)", "=STDEV.S(Merged_States_Divisions!G26:G35)", "=STDEV.S(Merged_States_Divisions!G36:G45)", "=STDEV.S(Merged_States_Divisions!G6:G45)", "0.00"),
    ("Sample Variance", "s²", "=VAR.S(Merged_States_Divisions!G6:G15)", "=VAR.S(Merged_States_Divisions!G16:G25)", "=VAR.S(Merged_States_Divisions!G26:G35)", "=VAR.S(Merged_States_Divisions!G36:G45)", "=VAR.S(Merged_States_Divisions!G6:G45)", "0.00"),
    ("Standard Error of Mean", "SE = s / √N", "=C10/SQRT(C6)", "=D10/SQRT(D6)", "=E10/SQRT(E6)", "=F10/SQRT(F6)", "=G10/SQRT(G6)", "0.00"),
    ("Minimum Regional Admissions", "Min", "=MIN(Merged_States_Divisions!G6:G15)", "=MIN(Merged_States_Divisions!G16:G25)", "=MIN(Merged_States_Divisions!G26:G35)", "=MIN(Merged_States_Divisions!G36:G45)", "=MIN(Merged_States_Divisions!G6:G45)", "#,##0"),
    ("Maximum Regional Admissions", "Max", "=MAX(Merged_States_Divisions!G6:G15)", "=MAX(Merged_States_Divisions!G16:G25)", "=MAX(Merged_States_Divisions!G26:G35)", "=MAX(Merged_States_Divisions!G36:G45)", "=MAX(Merged_States_Divisions!G6:G45)", "#,##0"),
    ("Range", "Max - Min", "=C14-C13", "=D14-D13", "=E14-E13", "=F14-F13", "=G14-G13", "#,##0"),
    ("First Quartile (25th Percentile)", "Q1", "=QUARTILE.INC(Merged_States_Divisions!G6:G15, 1)", "=QUARTILE.INC(Merged_States_Divisions!G16:G25, 1)", "=QUARTILE.INC(Merged_States_Divisions!G26:G35, 1)", "=QUARTILE.INC(Merged_States_Divisions!G36:G45, 1)", "=QUARTILE.INC(Merged_States_Divisions!G6:G45, 1)", "0.00"),
    ("Third Quartile (75th Percentile)", "Q3", "=QUARTILE.INC(Merged_States_Divisions!G6:G15, 3)", "=QUARTILE.INC(Merged_States_Divisions!G16:G25, 3)", "=QUARTILE.INC(Merged_States_Divisions!G26:G35, 3)", "=QUARTILE.INC(Merged_States_Divisions!G36:G45, 3)", "=QUARTILE.INC(Merged_States_Divisions!G6:G45, 3)", "0.00"),
    ("Interquartile Range", "IQR = Q3 - Q1", "=C17-C16", "=D17-D16", "=E17-E16", "=F17-F16", "=G17-G16", "0.00"),
    ("Coefficient of Variation", "CV = (s / x̄) * 100", "=C10/C8", "=D10/D8", "=E10/E8", "=F10/F8", "=G10/G8", "0.00%")
]

curr_r = 6
for label, sym, f1, f2, f3, f4, f5, fmt in stat_rows_cs:
    ws_cs.cell(row=curr_r, column=1, value=label).alignment = align_left
    ws_cs.cell(row=curr_r, column=2, value=sym).alignment = align_center
    ws_cs.cell(row=curr_r, column=3, value=f1).alignment = align_right
    ws_cs.cell(row=curr_r, column=4, value=f2).alignment = align_right
    ws_cs.cell(row=curr_r, column=5, value=f3).alignment = align_right
    ws_cs.cell(row=curr_r, column=6, value=f4).alignment = align_right
    ws_cs.cell(row=curr_r, column=7, value=f5).alignment = align_right
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_cs.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c >= 3: cell.number_format = fmt
    curr_r += 1

# SECTION 2: Hospital Sector & Facility Level Comparisons
curr_r += 1
ws_cs.merge_cells(f"A{curr_r}:G{curr_r}")
ws_cs.cell(row=curr_r, column=1, value="2. Hospital Sector Comparative Analysis (Public vs. Private Healthcare Facilities)").font = font_sec_hdr
ws_cs.cell(row=curr_r, column=1).fill = fill_accent_sec
curr_r += 1

hosp_sec_hdrs = ["Hospital Sector / Metric", "Calculation Basis", "06-Aug-2026 (Thu)", "07-Aug-2026 (Fri)", "08-Aug-2026 (Sat)", "09-Aug-2026 (Sun)", "4-Day Period Total / Mean"]
ws_cs.row_dimensions[curr_r].height = 24
for c_idx, h in enumerate(hosp_sec_hdrs, start=1):
    cell = ws_cs.cell(row=curr_r, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_sub_header; cell.alignment = align_center; cell.border = border_cell
curr_r += 1

sec_rows = [
    ("Dhaka Government Hospital Admissions", "11 Facilities (∑ Govt)", "=Merged_Dhaka_Hospitals!E17", "=Merged_Dhaka_Hospitals!F17", "=Merged_Dhaka_Hospitals!G17", "=Merged_Dhaka_Hospitals!H17", "=Merged_Dhaka_Hospitals!I17", "#,##0"),
    ("Dhaka Private Hospital Admissions", "12 Facilities (∑ Pvt)", "=Merged_Dhaka_Hospitals!E31", "=Merged_Dhaka_Hospitals!F31", "=Merged_Dhaka_Hospitals!G31", "=Merged_Dhaka_Hospitals!H31", "=Merged_Dhaka_Hospitals!I31", "#,##0"),
    ("Public Sector Share in Dhaka (%)", "Govt Total / Dhaka Total", "=C23/Merged_Dhaka_Hospitals!E32", "=D23/Merged_Dhaka_Hospitals!F32", "=E23/Merged_Dhaka_Hospitals!G32", "=F23/Merged_Dhaka_Hospitals!H32", "=G23/Merged_Dhaka_Hospitals!I32", "0.00%"),
    ("Private Sector Share in Dhaka (%)", "Pvt Total / Dhaka Total", "=C24/Merged_Dhaka_Hospitals!E32", "=D24/Merged_Dhaka_Hospitals!F32", "=E24/Merged_Dhaka_Hospitals!G32", "=F24/Merged_Dhaka_Hospitals!H32", "=G24/Merged_Dhaka_Hospitals!I32", "0.00%"),
    ("Average Admissions per Govt Hospital", "Govt Total / 11", "=C23/11", "=D23/11", "=E23/11", "=F23/11", "=G23/(11*4)", "0.00"),
    ("Average Admissions per Pvt Hospital", "Pvt Total / 12", "=C24/12", "=D24/12", "=E24/12", "=F24/12", "=G24/(12*4)", "0.00"),
    ("Outside Dhaka Regional Facilities Admissions", "27 Tertiary/District Units", "=Merged_Regional_Hospitals!E32", "=Merged_Regional_Hospitals!F32", "=Merged_Regional_Hospitals!G32", "=Merged_Regional_Hospitals!H32", "=Merged_Regional_Hospitals!I32", "#,##0"),
    ("National Dengue Admissions Grand Total", "Dhaka Total + Regional Total", "=Merged_Dhaka_Hospitals!E32+Merged_Regional_Hospitals!E32", "=Merged_Dhaka_Hospitals!F32+Merged_Regional_Hospitals!F32", "=Merged_Dhaka_Hospitals!G32+Merged_Regional_Hospitals!G32", "=Merged_Dhaka_Hospitals!H32+Merged_Regional_Hospitals!H32", "=Merged_Dhaka_Hospitals!I32+Merged_Regional_Hospitals!I32", "#,##0"),
    ("Dhaka Metropolitan Contribution (%)", "Dhaka Total / National Total", "=Merged_Dhaka_Hospitals!E32/C30", "=Merged_Dhaka_Hospitals!F32/D30", "=Merged_Dhaka_Hospitals!G32/E30", "=Merged_Dhaka_Hospitals!H32/F30", "=Merged_Dhaka_Hospitals!I32/G30", "0.00%")
]

for label, form, v1, v2, v3, v4, v5, fmt in sec_rows:
    ws_cs.cell(row=curr_r, column=1, value=label).alignment = align_left
    ws_cs.cell(row=curr_r, column=2, value=form).alignment = align_left
    ws_cs.cell(row=curr_r, column=3, value=v1).alignment = align_right
    ws_cs.cell(row=curr_r, column=4, value=v2).alignment = align_right
    ws_cs.cell(row=curr_r, column=5, value=v3).alignment = align_right
    ws_cs.cell(row=curr_r, column=6, value=v4).alignment = align_right
    ws_cs.cell(row=curr_r, column=7, value=v5).alignment = align_right
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_cs.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c >= 3: cell.number_format = fmt
    curr_r += 1

# SECTION 3: Top 15 Burdened Hospitals Nationwide
curr_r += 1
ws_cs.merge_cells(f"A{curr_r}:G{curr_r}")
ws_cs.cell(row=curr_r, column=1, value="3. National Healthcare Facility Severity Rankings (Top 15 Most Burdened Hospitals Nationwide)").font = font_sec_hdr
ws_cs.cell(row=curr_r, column=1).fill = fill_accent_sec
curr_r += 1

top_hdrs = ["Rank", "Hospital / Healthcare Facility Name", "Division / State", "Facility Type", "4-Day Admissions", "% of National Total", "Active Inpatients (09-Aug)"]
ws_cs.row_dimensions[curr_r].height = 24
for c_idx, h in enumerate(top_hdrs, start=1):
    cell = ws_cs.cell(row=curr_r, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell
curr_r += 1

top_15_raw = [
    (1, "Dhaka Medical College Hospital (DMCH)", "Dhaka City", "Government / Tertiary", "=Merged_Dhaka_Hospitals!I6", "=Merged_Dhaka_Hospitals!M6"),
    (2, "Chattogram Medical College Hospital (CMCH)", "Chattogram Division", "Regional Tertiary", "=Merged_Regional_Hospitals!I5", "=Merged_Regional_Hospitals!M5"),
    (3, "Sher-e-Bangla Medical College Hospital (SBMCH)", "Barishal Division", "Regional Tertiary", "=Merged_Regional_Hospitals!I9", "=Merged_Regional_Hospitals!M9"),
    (4, "Shaheed Tajuddin Ahmad MCH, Gazipur", "Dhaka Div Outside CC", "Regional Tertiary", "=Merged_Regional_Hospitals!I27", "=Merged_Regional_Hospitals!M27"),
    (5, "Mugda Medical College Hospital", "Dhaka City", "Government / Tertiary", "=Merged_Dhaka_Hospitals!I8", "=Merged_Dhaka_Hospitals!M8"),
    (6, "Bangabandhu Sheikh Mujib MCH, Faridpur", "Dhaka Div Outside CC", "Regional Tertiary", "=Merged_Regional_Hospitals!I28", "=Merged_Regional_Hospitals!M28"),
    (7, "Khulna Medical College Hospital (KMCH)", "Khulna Division", "Regional Tertiary", "=Merged_Regional_Hospitals!I13", "=Merged_Regional_Hospitals!M13"),
    (8, "Shaheed Suhrawardy Medical College Hospital", "Dhaka City", "Government / Tertiary", "=Merged_Dhaka_Hospitals!I7", "=Merged_Dhaka_Hospitals!M7"),
    (9, "Mymensingh Medical College Hospital (MMCH)", "Mymensingh Division", "Regional Tertiary", "=Merged_Regional_Hospitals!I20", "=Merged_Regional_Hospitals!M20"),
    (10, "Rajshahi Medical College Hospital (RMCH)", "Rajshahi Division", "Regional Tertiary", "=Merged_Regional_Hospitals!I17", "=Merged_Regional_Hospitals!M17"),
    (11, "Jashore 250-Bed General Hospital", "Khulna Division", "District Sadar", "=Merged_Regional_Hospitals!I14", "=Merged_Regional_Hospitals!M14"),
    (12, "Comilla Medical College Hospital", "Chattogram Division", "Regional Tertiary", "=Merged_Regional_Hospitals!I6", "=Merged_Regional_Hospitals!M6"),
    (13, "Narayanganj 300-Bed General Hospital", "Dhaka Div Outside CC", "District Sadar", "=Merged_Regional_Hospitals!I29", "=Merged_Regional_Hospitals!M29"),
    (14, "Sir Salimullah Medical College & Mitford Hospital", "Dhaka City", "Government / Tertiary", "=Merged_Dhaka_Hospitals!I9", "=Merged_Dhaka_Hospitals!M9"),
    (15, "Tangail 250-Bed General Hospital", "Dhaka Div Outside CC", "District Sadar", "=Merged_Regional_Hospitals!I30", "=Merged_Regional_Hospitals!M30")
]

start_top_r = curr_r
for rnk, nm, div_str, t_str, f_adm, f_cur in top_15_raw:
    ws_cs.cell(row=curr_r, column=1, value=rnk).alignment = align_center
    ws_cs.cell(row=curr_r, column=2, value=nm).alignment = align_left
    ws_cs.cell(row=curr_r, column=3, value=div_str).alignment = align_left
    ws_cs.cell(row=curr_r, column=4, value=t_str).alignment = align_center
    ws_cs.cell(row=curr_r, column=5, value=f_adm).alignment = align_right
    ws_cs.cell(row=curr_r, column=6, value=f"=E{curr_r}/$G$30").alignment = align_right
    ws_cs.cell(row=curr_r, column=7, value=f_cur).alignment = align_right
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_cs.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c in [1, 5, 7]: cell.number_format = "#,##0"
        elif c == 6: cell.number_format = "0.00%"
    curr_r += 1
end_top_r = curr_r - 1

# Top 15 Subtotal
ws_cs.merge_cells(f"A{curr_r}:D{curr_r}")
ws_cs.cell(row=curr_r, column=1, value="Top 15 Facilities Concentration Subtotal:").alignment = align_left
ws_cs.cell(row=curr_r, column=5, value=f"=SUM(E{start_top_r}:E{end_top_r})").alignment = align_right
ws_cs.cell(row=curr_r, column=6, value=f"=SUM(F{start_top_r}:F{end_top_r})").alignment = align_right
ws_cs.cell(row=curr_r, column=7, value=f"=SUM(G{start_top_r}:G{end_top_r})").alignment = align_right
for c in range(1, 8):
    cell = ws_cs.cell(row=curr_r, column=c); cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [5, 7]: cell.number_format = "#,##0"
    elif c == 6: cell.number_format = "0.00%"
curr_r += 1

# SECTION 4: Epidemiological Rates
curr_r += 1
ws_cs.merge_cells(f"A{curr_r}:G{curr_r}")
ws_cs.cell(row=curr_r, column=1, value="4. National Epidemiological Indicators & Surveillance Metrics (6th - 9th August 2026)").font = font_sec_hdr
ws_cs.cell(row=curr_r, column=1).fill = fill_accent_sec
curr_r += 1

epi_headers = ["Indicator / Parameter", "Calculation Formula", "06-Aug-2026 (Thu)", "07-Aug-2026 (Fri)", "08-Aug-2026 (Sat)", "09-Aug-2026 (Sun)", "4-Day Cumulative / Net"]
ws_cs.row_dimensions[curr_r].height = 24
for c_idx, h in enumerate(epi_headers, start=1):
    cell = ws_cs.cell(row=curr_r, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell
curr_r += 1

# Row references in Merged_States_Divisions:
# Cumulative Admissions: 17880, 18424, 18673, 19345
# Cumulative Deaths: 59, 59, 59, 61
# Cumulative Discharged: 16420, 16912, 17136, 17732
# Currently Hospitalized: 1401, 1453, 1478, 1552
epi_data_rows = [
    ("Cumulative Admissions (Year-to-Date)", "Total Cases from Jan 1", 17880, 18424, 18673, 19345, "=F54", "#,##0"),
    ("Cumulative Deaths (Year-to-Date)", "Total Deaths from Jan 1", 59, 59, 59, 61, "=F55", "#,##0"),
    ("Cumulative Discharged Patients", "Total Recovered from Jan 1", 16420, 16912, 17136, 17732, "=F56", "#,##0"),
    ("Active Hospitalized Patients (Occupied Beds)", "Active Inpatients Nationwide", 1401, 1453, 1478, 1552, "=F57", "#,##0"),
    ("Case Fatality Rate (CFR %)", "Cum. Deaths / Cum. Cases", "=C55/C54", "=D55/D54", "=E55/E54", "=F55/F54", "=G55/G54", "0.00%"),
    ("Patient Recovery / Discharge Rate (%)", "Cum. Discharged / Cum. Cases", "=C56/C54", "=D56/D54", "=E56/E54", "=F56/F54", "=G56/G54", "0.00%"),
    ("Active Hospitalization Rate (%)", "Active Inpatients / Cum. Cases", "=C57/C54", "=D57/D54", "=E57/E54", "=F57/F54", "=G57/G54", "0.00%"),
    ("Day-over-Day Growth in New Admissions", "(Admissions_t - Admissions_{t-1}) / Admissions_{t-1}", "-", "=(D30-C30)/C30", "=(E30-D30)/D30", "=(F30-E30)/E30", "=(F30-C30)/C30", "0.00%")
]

for label, defn, v1, v2, v3, v4, v5, fmt in epi_data_rows:
    ws_cs.cell(row=curr_r, column=1, value=label).alignment = align_left
    ws_cs.cell(row=curr_r, column=2, value=defn).alignment = align_left
    ws_cs.cell(row=curr_r, column=3, value=v1).alignment = align_right
    ws_cs.cell(row=curr_r, column=4, value=v2).alignment = align_right
    ws_cs.cell(row=curr_r, column=5, value=v3).alignment = align_right
    ws_cs.cell(row=curr_r, column=6, value=v4).alignment = align_right
    ws_cs.cell(row=curr_r, column=7, value=v5).alignment = align_right
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 8):
        cell = ws_cs.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c >= 3: cell.number_format = fmt
    curr_r += 1

ws_cs.column_dimensions['A'].width = 44; ws_cs.column_dimensions['B'].width = 30
ws_cs.column_dimensions['C'].width = 20; ws_cs.column_dimensions['D'].width = 20
ws_cs.column_dimensions['E'].width = 20; ws_cs.column_dimensions['F'].width = 20
ws_cs.column_dimensions['G'].width = 24

# -------------------------------------------------------------
# SHEET 6: Cross_Tabulation_Matrix
# -------------------------------------------------------------
ws_ct = wb_merged.create_sheet(title="Cross_Tabulation_Matrix")

ws_ct.merge_cells("A1:L1")
ws_ct["A1"] = "Regional Dengue Surveillance 4-Day Cross-Tabulation Matrix & Analytical Measures"
ws_ct["A1"].font = font_title; ws_ct["A1"].alignment = align_center

ws_ct.merge_cells("A2:L2")
ws_ct["A2"] = "Marginal Distributions, Means, Variances, National Shares, Severity Rankings & Total Inpatients"
ws_ct["A2"].font = font_subtitle; ws_ct["A2"].alignment = align_center

ct_headers = [
    "Sl", "Division / State (English)", "বিভাগ / অঞ্চল (বাংলা)", "06-Aug-2026\n(Thu)",
    "07-Aug-2026\n(Fri)", "08-Aug-2026\n(Sat)", "09-Aug-2026\n(Sun)", "4-Day Total\nAdmissions",
    "Daily Mean\n(x̄)", "Daily Std Dev\n(s)", "National Share\n(%)", "National\nRank"
]

ws_ct.row_dimensions[4].height = 28
for c_idx, h in enumerate(ct_headers, start=1):
    cell = ws_ct.cell(row=4, column=c_idx, value=h)
    cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell

curr_r = 5
for i in range(10):
    d_en = div_names[i][0]
    d_bn = div_names[i][1]
    
    r1 = 6 + i
    r2 = 16 + i
    r3 = 26 + i
    r4 = 36 + i
    
    ws_ct.cell(row=curr_r, column=1, value=i+1).alignment = align_center
    ws_ct.cell(row=curr_r, column=2, value=d_en).alignment = align_left
    ws_ct.cell(row=curr_r, column=3, value=d_bn).alignment = align_left
    ws_ct.cell(row=curr_r, column=4, value=f"=Merged_States_Divisions!G{r1}").alignment = align_right
    ws_ct.cell(row=curr_r, column=5, value=f"=Merged_States_Divisions!G{r2}").alignment = align_right
    ws_ct.cell(row=curr_r, column=6, value=f"=Merged_States_Divisions!G{r3}").alignment = align_right
    ws_ct.cell(row=curr_r, column=7, value=f"=Merged_States_Divisions!G{r4}").alignment = align_right
    ws_ct.cell(row=curr_r, column=8, value=f"=SUM(D{curr_r}:G{curr_r})").alignment = align_right
    ws_ct.cell(row=curr_r, column=9, value=f"=AVERAGE(D{curr_r}:G{curr_r})").alignment = align_right
    ws_ct.cell(row=curr_r, column=10, value=f"=STDEV.S(D{curr_r}:G{curr_r})").alignment = align_right
    ws_ct.cell(row=curr_r, column=11, value=f"=H{curr_r}/$H$15").alignment = align_right
    ws_ct.cell(row=curr_r, column=12, value=f"=RANK(H{curr_r},$H$5:$H$14)").alignment = align_center
    
    row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
    for c in range(1, 13):
        cell = ws_ct.cell(row=curr_r, column=c); cell.font = font_data
        if row_fill.fill_type: cell.fill = row_fill
        cell.border = border_cell
        if c in [4, 5, 6, 7, 8]: cell.number_format = "#,##0"
        elif c in [9, 10]: cell.number_format = "0.00"
        elif c == 11: cell.number_format = "0.00%"
        elif c == 12: cell.number_format = "0"
    curr_r += 1

# Total Row (Row 15)
ws_ct.cell(row=curr_r, column=1, value="").alignment = align_center
ws_ct.cell(row=curr_r, column=2, value="National Total / সর্বমোট").alignment = align_left
ws_ct.cell(row=curr_r, column=3, value="").alignment = align_left
ws_ct.cell(row=curr_r, column=4, value="=SUM(D5:D14)").alignment = align_right
ws_ct.cell(row=curr_r, column=5, value="=SUM(E5:E14)").alignment = align_right
ws_ct.cell(row=curr_r, column=6, value="=SUM(F5:F14)").alignment = align_right
ws_ct.cell(row=curr_r, column=7, value="=SUM(G5:G14)").alignment = align_right
ws_ct.cell(row=curr_r, column=8, value="=SUM(H5:H14)").alignment = align_right
ws_ct.cell(row=curr_r, column=9, value="=AVERAGE(D15:G15)").alignment = align_right
ws_ct.cell(row=curr_r, column=10, value="=STDEV.S(D15:G15)").alignment = align_right
ws_ct.cell(row=curr_r, column=11, value="=SUM(K5:K14)").alignment = align_right
ws_ct.cell(row=curr_r, column=12, value="-").alignment = align_center

for c in range(1, 13):
    cell = ws_ct.cell(row=curr_r, column=c)
    cell.font = font_total; cell.fill = fill_total; cell.border = border_total
    if c in [4, 5, 6, 7, 8]: cell.number_format = "#,##0"
    elif c in [9, 10]: cell.number_format = "0.00"
    elif c == 11: cell.number_format = "0.00%"

ws_ct.column_dimensions['A'].width = 6; ws_ct.column_dimensions['B'].width = 38
ws_ct.column_dimensions['C'].width = 34; ws_ct.column_dimensions['D'].width = 14
ws_ct.column_dimensions['E'].width = 14; ws_ct.column_dimensions['F'].width = 14
ws_ct.column_dimensions['G'].width = 14; ws_ct.column_dimensions['H'].width = 16
ws_ct.column_dimensions['I'].width = 14; ws_ct.column_dimensions['J'].width = 14
ws_ct.column_dimensions['K'].width = 16; ws_ct.column_dimensions['L'].width = 12

merged_master_filename = "Dengue_Surveillance_Merged_Detailed_Aug_6_9_2026.xlsx"
wb_merged.save(merged_master_filename)
print(f"Successfully generated merged master detailed workbook: {merged_master_filename}")
