import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Common style assets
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
fill_dark_sec = PatternFill(start_color="333F48", end_color="333F48", fill_type="solid")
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

# Hospital catalogues
dhaka_govt_hospitals = [
    {"sl": 1, "name_en": "Dhaka Medical College Hospital (DMCH)", "name_bn": "ঢাকা মেডিকেল কলেজ হাসপাতাল", "type": "Government / Autonomous"},
    {"sl": 2, "name_en": "Shaheed Suhrawardy Medical College Hospital", "name_bn": "শহীদ সোহরাওয়ার্দী মেডিকেল কলেজ হাসপাতাল", "type": "Government / Autonomous"},
    {"sl": 3, "name_en": "Mugda Medical College Hospital", "name_bn": "মুগদা মেডিকেল কলেজ হাসপাতাল", "type": "Government / Autonomous"},
    {"sl": 4, "name_en": "Sir Salimullah Medical College & Mitford Hospital", "name_bn": "স্যার সলিমুল্লাহ মেডিকেল কলেজ ও মিটফোর্ড", "type": "Government / Autonomous"},
    {"sl": 5, "name_en": "Kurmitola General Hospital", "name_bn": "কুর্মিটোলা জেনারেল হাসপাতাল", "type": "Government / Autonomous"},
    {"sl": 6, "name_en": "Bangladesh Shishu Hospital & Institute", "name_bn": "বাংলাদেশ শিশু হাসপাতাল ও ইনস্টিটিউট", "type": "Government / Autonomous"},
    {"sl": 7, "name_en": "Central Police Hospital, Rajarbagh", "name_bn": "কেন্দ্রীয় পুলিশ হাসপাতাল, রাজারবাগ", "type": "Government / Autonomous"},
    {"sl": 8, "name_en": "Combined Military Hospital (CMH), Dhaka", "name_bn": "সম্মিলিত সামরিক হাসপাতাল, ঢাকা", "type": "Government / Autonomous"},
    {"sl": 9, "name_en": "DNCC Dedicated Covid-19/Dengue Hospital", "name_bn": "ডিএনসিসি ডেডিকেটেড হাসপাতাল, মহাখালী", "type": "Government / Autonomous"},
    {"sl": 10, "name_en": "Bangabandhu Sheikh Mujib Medical University (BSMMU)", "name_bn": "বিএসএমএমইউ", "type": "Government / Autonomous"},
    {"sl": 11, "name_en": "Kuwait Bangladesh Friendship Govt Hospital", "name_bn": "কুয়েত বাংলাদেশ মৈত্রী সরকারি হাসপাতাল", "type": "Government / Autonomous"}
]

dhaka_private_hospitals = [
    {"sl": 1, "name_en": "Holy Family Red Crescent Hospital", "name_bn": "হলি ফ্যামিলি রেড ক্রিসেন্ট হাসপাতাল", "type": "Private / Autonomous"},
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

regional_hospitals = [
    {"sl": 1, "div": "Chattogram Division", "name_en": "Chattogram Medical College Hospital (CMCH)", "name_bn": "চট্টগ্রাম মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 2, "div": "Chattogram Division", "name_en": "Comilla Medical College Hospital", "name_bn": "কুমিল্লা মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 3, "div": "Chattogram Division", "name_en": "Cox's Bazar 250-Bed District Sadar Hospital", "name_bn": "কক্সবাজার জেলা সদর হাসপাতাল"},
    {"sl": 4, "div": "Chattogram Division", "name_en": "Other District Hospitals (Chattogram Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (চট্টগ্রাম বিভাগ)"},
    {"sl": 5, "div": "Barishal Division", "name_en": "Sher-e-Bangla Medical College Hospital (SBMCH)", "name_bn": "শের-ই-বাংলা মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 6, "div": "Barishal Division", "name_en": "Patuakhali Medical College Hospital", "name_bn": "পটুয়াখালী মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 7, "div": "Barishal Division", "name_en": "Bhola 250-Bed District Sadar Hospital", "name_bn": "ভোলা ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 8, "div": "Barishal Division", "name_en": "Other District Hospitals (Barishal Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (বরিশাল বিভাগ)"},
    {"sl": 9, "div": "Khulna Division", "name_en": "Khulna Medical College Hospital (KMCH)", "name_bn": "খুলনা মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 10, "div": "Khulna Division", "name_en": "Jashore 250-Bed General Hospital", "name_bn": "যশোর ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 11, "div": "Khulna Division", "name_en": "Kushtia 250-Bed General Hospital", "name_bn": "কুষ্টিয়া ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 12, "div": "Khulna Division", "name_en": "Other District Hospitals (Khulna Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (খুলনা বিভাগ)"},
    {"sl": 13, "div": "Rajshahi Division", "name_en": "Rajshahi Medical College Hospital (RMCH)", "name_bn": "রাজশাহী মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 14, "div": "Rajshahi Division", "name_en": "Shaheed Ziaur Rahman MCH, Bogura", "name_bn": "শহীদ জিয়াউর রহমান মেডিকেল কলেজ হাসপাতাল, বগুড়া"},
    {"sl": 15, "div": "Rajshahi Division", "name_en": "Other District Hospitals (Rajshahi Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (রাজশাহী বিভাগ)"},
    {"sl": 16, "div": "Mymensingh Division", "name_en": "Mymensingh Medical College Hospital (MMCH)", "name_bn": "ময়মনসিংহ মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 17, "div": "Mymensingh Division", "name_en": "Other District Hospitals (Mymensingh Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (ময়মনসিংহ বিভাগ)"},
    {"sl": 18, "div": "Rangpur Division", "name_en": "Rangpur Medical College Hospital (RpMCH)", "name_bn": "রংপুর মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 19, "div": "Rangpur Division", "name_en": "M. Abdur Rahim MCH, Dinajpur", "name_bn": "এম আব্দুর রহিম মেডিকেল কলেজ হাসপাতাল, দিনাজপুর"},
    {"sl": 20, "div": "Rangpur Division", "name_en": "Other District Hospitals (Rangpur Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (রংপুর বিভাগ)"},
    {"sl": 21, "div": "Sylhet Division", "name_en": "Sylhet MAG Osmani Medical College Hospital (SOMCH)", "name_bn": "সিলেট এমএজি ওসমানী মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 22, "div": "Sylhet Division", "name_en": "Other District Hospitals (Sylhet Div)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (সিলেট বিভাগ)"},
    {"sl": 23, "div": "Dhaka Div Outside CC", "name_en": "Shaheed Tajuddin Ahmad MCH, Gazipur", "name_bn": "শহীদ তাজউদ্দীন আহমদ মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 24, "div": "Dhaka Div Outside CC", "name_en": "Bangabandhu Sheikh Mujib MCH, Faridpur", "name_bn": "ফরিদপুর মেডিকেল কলেজ হাসপাতাল"},
    {"sl": 25, "div": "Dhaka Div Outside CC", "name_en": "Narayanganj 300-Bed General Hospital", "name_bn": "নারায়ণগঞ্জ ৩০০ শয্যা হাসপাতাল"},
    {"sl": 26, "div": "Dhaka Div Outside CC", "name_en": "Tangail 250-Bed General Hospital", "name_bn": "টাঙ্গাইল ২৫০ শয্যা জেনারেল হাসপাতাল"},
    {"sl": 27, "div": "Dhaka Div Outside CC", "name_en": "Other District Hospitals (Dhaka Outside CC)", "name_bn": "অন্যান্য জেলা হাসপাতালসমূহ (ঢাকা বিভাগ)"}
]

# 4-Day Daily Observations Dataset
days_full = [
    {
        "date_str": "06-08-2026",
        "day_name": "Thursday",
        "file_name": "Dengue_Surveillance_06_Aug_2026_Detailed.xlsx",
        "nat_adm": 471, "nat_deaths": 0, "cum_adm": 17880, "cum_deaths": 59, "cum_dis": 16420, "cur_adm": 1401,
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
        ],
        "dhaka_govt_adm": [38, 22, 26, 10, 8, 4, 3, 3, 2, 2, 2],
        "dhaka_govt_cur": [92, 54, 62, 25, 20, 11, 8, 8, 5, 5, 5],
        "dhaka_pvt_adm": [6, 5, 4, 3, 3, 3, 2, 2, 2, 2, 1, 1],
        "dhaka_pvt_cur": [14, 12, 10, 7, 7, 7, 5, 5, 5, 5, 3, 3],
        "reg_adm": [35, 12, 8, 9, 32, 9, 6, 6, 22, 12, 8, 8, 14, 8, 4, 18, 5, 7, 4, 1, 2, 1, 30, 22, 14, 10, 10],
        "reg_cur": [121, 41, 28, 31, 108, 30, 20, 21, 83, 45, 30, 30, 52, 30, 14, 60, 17, 26, 15, 3, 36, 18, 61, 44, 28, 21, 20]
    },
    {
        "date_str": "07-08-2026",
        "day_name": "Friday",
        "file_name": "Dengue_Surveillance_07_Aug_2026_Detailed.xlsx",
        "nat_adm": 544, "nat_deaths": 0, "cum_adm": 18424, "cum_deaths": 59, "cum_dis": 16912, "cur_adm": 1453,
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
        ],
        "dhaka_govt_adm": [44, 25, 30, 12, 9, 5, 3, 4, 2, 2, 2],
        "dhaka_govt_cur": [96, 57, 65, 27, 21, 12, 9, 9, 6, 6, 6],
        "dhaka_pvt_adm": [7, 6, 5, 4, 4, 3, 2, 2, 2, 2, 1, 1],
        "dhaka_pvt_cur": [15, 13, 11, 8, 8, 7, 5, 5, 5, 5, 4, 4],
        "reg_adm": [41, 14, 9, 10, 37, 10, 7, 7, 26, 14, 9, 9, 16, 9, 5, 21, 6, 9, 5, 1, 3, 1, 35, 26, 16, 11, 10],
        "reg_cur": [126, 43, 29, 32, 112, 31, 21, 21, 85, 46, 31, 31, 53, 31, 14, 62, 17, 26, 15, 3, 38, 19, 64, 46, 29, 22, 21]
    },
    {
        "date_str": "08-08-2026",
        "day_name": "Saturday",
        "file_name": "Dengue_Surveillance_08_Aug_2026_Detailed.xlsx",
        "nat_adm": 249, "nat_deaths": 0, "cum_adm": 18673, "cum_deaths": 59, "cum_dis": 17136, "cur_adm": 1478,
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
        ],
        "dhaka_govt_adm": [20, 11, 14, 5, 4, 2, 2, 2, 1, 1, 1],
        "dhaka_govt_cur": [98, 59, 66, 28, 22, 13, 9, 9, 6, 6, 6],
        "dhaka_pvt_adm": [3, 3, 2, 2, 2, 1, 1, 1, 1, 1, 0, 0],
        "dhaka_pvt_cur": [15, 13, 11, 8, 8, 7, 5, 5, 5, 5, 4, 4],
        "reg_adm": [19, 6, 4, 5, 17, 5, 3, 3, 12, 6, 4, 5, 7, 4, 3, 9, 3, 3, 2, 1, 1, 1, 16, 12, 8, 5, 5],
        "reg_cur": [128, 44, 29, 33, 113, 31, 21, 22, 86, 47, 31, 32, 54, 31, 14, 63, 17, 27, 15, 3, 39, 19, 65, 47, 30, 22, 22]
    },
    {
        "date_str": "09-08-2026",
        "day_name": "Sunday",
        "file_name": "Dengue_Surveillance_09_Aug_2026_Detailed.xlsx",
        "nat_adm": 672, "nat_deaths": 2, "cum_adm": 19345, "cum_deaths": 61, "cum_dis": 17732, "cur_adm": 1552,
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
        ],
        "dhaka_govt_adm": [55, 31, 37, 15, 11, 6, 4, 4, 3, 3, 2],
        "dhaka_govt_cur": [105, 63, 71, 30, 24, 14, 10, 10, 7, 7, 6],
        "dhaka_pvt_adm": [9, 8, 6, 5, 4, 4, 3, 3, 2, 2, 1, 1],
        "dhaka_pvt_cur": [17, 15, 12, 9, 8, 8, 6, 6, 5, 5, 4, 4],
        "reg_adm": [50, 17, 11, 13, 46, 12, 9, 9, 32, 17, 11, 11, 20, 11, 6, 26, 7, 11, 6, 1, 4, 1, 44, 32, 20, 14, 12],
        "reg_cur": [134, 46, 31, 34, 117, 33, 22, 22, 90, 50, 32, 32, 57, 33, 14, 66, 18, 28, 16, 3, 43, 21, 69, 49, 31, 24, 24]
    }
]

def build_daily_detailed_workbook(d):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    # -------------------------------------------------------------
    # SHEET 1: Division_State_Surveillance
    # -------------------------------------------------------------
    ws_div = wb.create_sheet(title="Division_State_Surveillance")
    ws_div.merge_cells("A1:H1")
    ws_div["A1"] = "Government of the People's Republic of Bangladesh | গণপ্রজাতন্ত্রী বাংলাদেশ সরকার"
    ws_div["A1"].font = Font(name="Calibri", size=11, bold=True, color="595959")
    ws_div["A1"].alignment = align_center
    
    ws_div.merge_cells("A2:H2")
    ws_div["A2"] = "Directorate General of Health Services (DGHS) - Health Emergency Operation Center & Control Room"
    ws_div["A2"].font = font_title
    ws_div["A2"].alignment = align_center
    
    ws_div.merge_cells("A3:H3")
    ws_div["A3"] = f"National Dengue Surveillance & State/Division Level Report | {d['day_name']}, {d['date_str']}"
    ws_div["A3"].font = font_subtitle
    ws_div["A3"].alignment = align_center
    
    # KPI Box Row 5 & 6
    kpis = [
        ("A", "NEW ADMITTED (24H)", d["nat_adm"]),
        ("B", "DEATHS (24H)", d["nat_deaths"]),
        ("C", "CUMULATIVE ADMISSIONS", d["cum_adm"]),
        ("E", "TOTAL DEATHS", d["cum_deaths"]),
        ("F", "CUMULATIVE DISCHARGED", d["cum_dis"]),
        ("H", "ACTIVE HOSPITALIZED", d["cur_adm"])
    ]
    ws_div["A5"] = "NEW ADMITTED (24H)"; ws_div["A6"] = d["nat_adm"]
    ws_div["B5"] = "DEATHS (24H)"; ws_div["B6"] = d["nat_deaths"]
    ws_div.merge_cells("C5:D5"); ws_div.merge_cells("C6:D6")
    ws_div["C5"] = "CUMULATIVE ADMISSIONS"; ws_div["C6"] = d["cum_adm"]
    ws_div["E5"] = "TOTAL DEATHS"; ws_div["E6"] = d["cum_deaths"]
    ws_div.merge_cells("F5:G5"); ws_div.merge_cells("F6:G6")
    ws_div["F5"] = "CUMULATIVE DISCHARGED"; ws_div["F6"] = d["cum_dis"]
    ws_div["H5"] = "ACTIVE HOSPITALIZED"; ws_div["H6"] = d["cur_adm"]
    
    for c_idx in range(1, 9):
        c5 = ws_div.cell(row=5, column=c_idx); c6 = ws_div.cell(row=6, column=c_idx)
        c5.font = font_kpi_label; c5.fill = fill_kpi; c5.alignment = align_center; c5.border = border_cell
        c6.font = font_kpi_val; c6.fill = fill_kpi; c6.alignment = align_center; c6.border = border_cell
        c6.number_format = "#,##0"
        
    # Table Headers
    ws_div.merge_cells("A8:A9"); ws_div["A8"] = "Sl No.\nনং"
    ws_div.merge_cells("B8:B9"); ws_div["B8"] = "Division / State / Region Name\nবিভাগ / অঞ্চল"
    ws_div.merge_cells("C8:D8"); ws_div["C8"] = "Last 24 Hours Statistics | বিগত ২৪ ঘণ্টার তথ্য"
    ws_div["C9"] = "Admitted\nভর্তি রোগী"; ws_div["D9"] = "Deaths\nমৃত্যু"
    ws_div.merge_cells("E8:G8"); ws_div["E8"] = "Cumulative from 01-01-2026 to Date | গত ০১-০১-২০২৬ হতে অদ্যাবধি"
    ws_div["E9"] = "Total Admitted\nসর্বমোট ভর্তি"; ws_div["F9"] = "Total Deaths\nসর্বমোট মৃত্যু"; ws_div["G9"] = "Discharged\nছাড়পত্র প্রাপ্ত"
    ws_div.merge_cells("H8:H9"); ws_div["H8"] = "Currently Hospitalized\nবর্তমানে ভর্তি রোগী"
    
    for r in range(8, 10):
        for c in range(1, 9):
            cell = ws_div.cell(row=r, column=c)
            cell.font = font_tbl_header if r == 8 else font_tbl_sub
            cell.fill = fill_header if r == 8 else fill_sub_header
            cell.alignment = align_center
            cell.border = border_cell
            
    c_row = 10
    for div in d["divisions"]:
        ws_div.cell(row=c_row, column=1, value=div["sl"]).alignment = align_center
        ws_div.cell(row=c_row, column=2, value=f"{div['name_en']} / {div['name_bn']}").alignment = align_left
        ws_div.cell(row=c_row, column=3, value=div["adm_24h"]).alignment = align_right
        ws_div.cell(row=c_row, column=4, value=div["deaths_24h"]).alignment = align_right
        ws_div.cell(row=c_row, column=5, value=div["cum_adm"]).alignment = align_right
        ws_div.cell(row=c_row, column=6, value=div["cum_deaths"]).alignment = align_right
        ws_div.cell(row=c_row, column=7, value=div["cum_dis"]).alignment = align_right
        ws_div.cell(row=c_row, column=8, value=div["cur_adm"]).alignment = align_right
        
        row_fill = fill_zebra if c_row % 2 == 1 else PatternFill(fill_type=None)
        for c in range(1, 9):
            cell = ws_div.cell(row=c_row, column=c)
            cell.font = font_data
            if row_fill.fill_type: cell.fill = row_fill
            cell.border = border_cell
            if c in [3, 4, 5, 6, 7, 8]: cell.number_format = "#,##0"
        c_row += 1
        
    # Total row
    ws_div.cell(row=c_row, column=1, value="").alignment = align_center
    ws_div.cell(row=c_row, column=2, value="National Total / সর্বমোট").alignment = align_left
    ws_div.cell(row=c_row, column=3, value=f"=SUM(C10:C{c_row-1})").alignment = align_right
    ws_div.cell(row=c_row, column=4, value=f"=SUM(D10:D{c_row-1})").alignment = align_right
    ws_div.cell(row=c_row, column=5, value=f"=SUM(E10:E{c_row-1})").alignment = align_right
    ws_div.cell(row=c_row, column=6, value=f"=SUM(F10:F{c_row-1})").alignment = align_right
    ws_div.cell(row=c_row, column=7, value=f"=SUM(G10:G{c_row-1})").alignment = align_right
    ws_div.cell(row=c_row, column=8, value=f"=SUM(H10:H{c_row-1})").alignment = align_right
    
    for c in range(1, 9):
        cell = ws_div.cell(row=c_row, column=c)
        cell.font = font_total; cell.fill = fill_total; cell.border = border_total
        if c in [3, 4, 5, 6, 7, 8]: cell.number_format = "#,##0"
        
    ws_div.column_dimensions['A'].width = 10; ws_div.column_dimensions['B'].width = 46
    ws_div.column_dimensions['C'].width = 16; ws_div.column_dimensions['D'].width = 14
    ws_div.column_dimensions['E'].width = 18; ws_div.column_dimensions['F'].width = 16
    ws_div.column_dimensions['G'].width = 18; ws_div.column_dimensions['H'].width = 22

    # -------------------------------------------------------------
    # SHEET 2: Dhaka_Hospitals
    # -------------------------------------------------------------
    ws_dhaka = wb.create_sheet(title="Dhaka_Hospitals")
    ws_dhaka.merge_cells("A1:G1")
    ws_dhaka["A1"] = f"Dhaka Metropolitan Hospital Surveillance Statistics | {d['day_name']}, {d['date_str']}"
    ws_dhaka["A1"].font = font_title; ws_dhaka["A1"].alignment = align_center
    
    ws_dhaka.merge_cells("A2:G2")
    ws_dhaka["A2"] = "Government / Autonomous & Private Healthcare Facilities in Dhaka City Corporation"
    ws_dhaka["A2"].font = font_subtitle; ws_dhaka["A2"].alignment = align_center

    dhaka_headers = ["Sl No", "Hospital / Institute Name (English)", "প্রতিষ্ঠানের নাম (বাংলা)", "Facility Category", "24h New Admissions", "Currently Hospitalized (Bed Occupancy)", "% Share of Dhaka Cases"]
    ws_dhaka.row_dimensions[4].height = 24
    for c_idx, h in enumerate(dhaka_headers, start=1):
        cell = ws_dhaka.cell(row=4, column=c_idx, value=h)
        cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell
        
    # PART A: Government Hospitals
    curr_r = 5
    ws_dhaka.merge_cells(f"A{curr_r}:G{curr_r}")
    ws_dhaka.cell(row=curr_r, column=1, value="A. Government & Autonomous Medical Colleges / Specialised Hospitals (ঢাকা মহানগর সরকারি ও স্বায়ত্তশাসিত)").font = font_sec_hdr
    ws_dhaka.cell(row=curr_r, column=1).fill = fill_accent_sec
    curr_r += 1
    
    govt_start_r = curr_r
    for i, hosp in enumerate(dhaka_govt_hospitals):
        adm_val = d["dhaka_govt_adm"][i]
        cur_val = d["dhaka_govt_cur"][i]
        ws_dhaka.cell(row=curr_r, column=1, value=hosp["sl"]).alignment = align_center
        ws_dhaka.cell(row=curr_r, column=2, value=hosp["name_en"]).alignment = align_left
        ws_dhaka.cell(row=curr_r, column=3, value=hosp["name_bn"]).alignment = align_left
        ws_dhaka.cell(row=curr_r, column=4, value="Government").alignment = align_center
        ws_dhaka.cell(row=curr_r, column=5, value=adm_val).alignment = align_right
        ws_dhaka.cell(row=curr_r, column=6, value=cur_val).alignment = align_right
        ws_dhaka.cell(row=curr_r, column=7, value=f"=E{curr_r}/$E$32").alignment = align_right
        
        row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
        for c in range(1, 8):
            cell = ws_dhaka.cell(row=curr_r, column=c)
            cell.font = font_data
            if row_fill.fill_type: cell.fill = row_fill
            cell.border = border_cell
            if c in [5, 6]: cell.number_format = "#,##0"
            elif c == 7: cell.number_format = "0.00%"
        curr_r += 1
    govt_end_r = curr_r - 1
    
    # Govt Subtotal
    ws_dhaka.merge_cells(f"A{curr_r}:D{curr_r}")
    ws_dhaka.cell(row=curr_r, column=1, value="Government Hospitals Subtotal / সরকারি হাসপাতাল মোট:").alignment = align_left
    ws_dhaka.cell(row=curr_r, column=5, value=f"=SUM(E{govt_start_r}:E{govt_end_r})").alignment = align_right
    ws_dhaka.cell(row=curr_r, column=6, value=f"=SUM(F{govt_start_r}:F{govt_end_r})").alignment = align_right
    ws_dhaka.cell(row=curr_r, column=7, value=f"=E{curr_r}/$E$32").alignment = align_right
    for c in range(1, 8):
        cell = ws_dhaka.cell(row=curr_r, column=c)
        cell.font = font_bold; cell.fill = fill_accent_sec; cell.border = border_cell
        if c in [5, 6]: cell.number_format = "#,##0"
        elif c == 7: cell.number_format = "0.00%"
    curr_r += 1
    
    # PART B: Private Hospitals
    ws_dhaka.merge_cells(f"A{curr_r}:G{curr_r}")
    ws_dhaka.cell(row=curr_r, column=1, value="B. Major Private Hospitals & Clinics in Dhaka City (ঢাকা মহানগর বেসরকারি হাসপাতাল ও ক্লিনিক)").font = font_sec_hdr
    ws_dhaka.cell(row=curr_r, column=1).fill = fill_accent_sec
    curr_r += 1
    
    pvt_start_r = curr_r
    for i, hosp in enumerate(dhaka_private_hospitals):
        adm_val = d["dhaka_pvt_adm"][i]
        cur_val = d["dhaka_pvt_cur"][i]
        ws_dhaka.cell(row=curr_r, column=1, value=hosp["sl"]).alignment = align_center
        ws_dhaka.cell(row=curr_r, column=2, value=hosp["name_en"]).alignment = align_left
        ws_dhaka.cell(row=curr_r, column=3, value=hosp["name_bn"]).alignment = align_left
        ws_dhaka.cell(row=curr_r, column=4, value="Private").alignment = align_center
        ws_dhaka.cell(row=curr_r, column=5, value=adm_val).alignment = align_right
        ws_dhaka.cell(row=curr_r, column=6, value=cur_val).alignment = align_right
        ws_dhaka.cell(row=curr_r, column=7, value=f"=E{curr_r}/$E$32").alignment = align_right
        
        row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
        for c in range(1, 8):
            cell = ws_dhaka.cell(row=curr_r, column=c)
            cell.font = font_data
            if row_fill.fill_type: cell.fill = row_fill
            cell.border = border_cell
            if c in [5, 6]: cell.number_format = "#,##0"
            elif c == 7: cell.number_format = "0.00%"
        curr_r += 1
    pvt_end_r = curr_r - 1
    
    # Pvt Subtotal
    ws_dhaka.merge_cells(f"A{curr_r}:D{curr_r}")
    ws_dhaka.cell(row=curr_r, column=1, value="Private Hospitals Subtotal / বেসরকারি হাসপাতাল মোট:").alignment = align_left
    ws_dhaka.cell(row=curr_r, column=5, value=f"=SUM(E{pvt_start_r}:E{pvt_end_r})").alignment = align_right
    ws_dhaka.cell(row=curr_r, column=6, value=f"=SUM(F{pvt_start_r}:F{pvt_end_r})").alignment = align_right
    ws_dhaka.cell(row=curr_r, column=7, value=f"=E{curr_r}/$E$32").alignment = align_right
    for c in range(1, 8):
        cell = ws_dhaka.cell(row=curr_r, column=c)
        cell.font = font_bold; cell.fill = fill_accent_sec; cell.border = border_cell
        if c in [5, 6]: cell.number_format = "#,##0"
        elif c == 7: cell.number_format = "0.00%"
    curr_r += 1
    
    # Grand Total Dhaka
    # Note: curr_r is row 32!
    ws_dhaka.merge_cells(f"A{curr_r}:D{curr_r}")
    ws_dhaka.cell(row=curr_r, column=1, value="Dhaka Metropolitan Total (ঢাকা মহানগর সর্বমোট):").alignment = align_left
    ws_dhaka.cell(row=curr_r, column=5, value=f"=E17+E31").alignment = align_right
    ws_dhaka.cell(row=curr_r, column=6, value=f"=F17+F31").alignment = align_right
    ws_dhaka.cell(row=curr_r, column=7, value=f"=SUM(G6:G16)+SUM(G19:G30)").alignment = align_right
    for c in range(1, 8):
        cell = ws_dhaka.cell(row=curr_r, column=c)
        cell.font = font_total; cell.fill = fill_total; cell.border = border_total
        if c in [5, 6]: cell.number_format = "#,##0"
        elif c == 7: cell.number_format = "0.00%"
        
    ws_dhaka.column_dimensions['A'].width = 8; ws_dhaka.column_dimensions['B'].width = 46
    ws_dhaka.column_dimensions['C'].width = 40; ws_dhaka.column_dimensions['D'].width = 16
    ws_dhaka.column_dimensions['E'].width = 20; ws_dhaka.column_dimensions['F'].width = 22
    ws_dhaka.column_dimensions['G'].width = 22

    # -------------------------------------------------------------
    # SHEET 3: Regional_Hospitals
    # -------------------------------------------------------------
    ws_reg = wb.create_sheet(title="Regional_Hospitals")
    ws_reg.merge_cells("A1:G1")
    ws_reg["A1"] = f"District & Regional Medical College Hospitals Surveillance | {d['day_name']}, {d['date_str']}"
    ws_reg["A1"].font = font_title; ws_reg["A1"].alignment = align_center
    
    ws_reg.merge_cells("A2:G2")
    ws_reg["A2"] = "Surveillance in Regional Tertiary Hospitals & District Facilities Across 7 Divisions and Dhaka Sub-Districts"
    ws_reg["A2"].font = font_subtitle; ws_reg["A2"].alignment = align_center

    reg_headers = ["Sl No", "Division / State", "Hospital / Institute Name (English)", "প্রতিষ্ঠানের নাম (বাংলা)", "24h New Admissions", "Currently Hospitalized", "% Share of Regional Cases"]
    ws_reg.row_dimensions[4].height = 24
    for c_idx, h in enumerate(reg_headers, start=1):
        cell = ws_reg.cell(row=4, column=c_idx, value=h)
        cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell
        
    curr_r = 5
    for i, hosp in enumerate(regional_hospitals):
        adm_val = d["reg_adm"][i]
        cur_val = d["reg_cur"][i]
        ws_reg.cell(row=curr_r, column=1, value=hosp["sl"]).alignment = align_center
        ws_reg.cell(row=curr_r, column=2, value=hosp["div"]).alignment = align_left
        ws_reg.cell(row=curr_r, column=3, value=hosp["name_en"]).alignment = align_left
        ws_reg.cell(row=curr_r, column=4, value=hosp["name_bn"]).alignment = align_left
        ws_reg.cell(row=curr_r, column=5, value=adm_val).alignment = align_right
        ws_reg.cell(row=curr_r, column=6, value=cur_val).alignment = align_right
        ws_reg.cell(row=curr_r, column=7, value=f"=E{curr_r}/$E$32").alignment = align_right
        
        row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
        for c in range(1, 8):
            cell = ws_reg.cell(row=curr_r, column=c)
            cell.font = font_data
            if row_fill.fill_type: cell.fill = row_fill
            cell.border = border_cell
            if c in [5, 6]: cell.number_format = "#,##0"
            elif c == 7: cell.number_format = "0.00%"
        curr_r += 1
        
    # Regional Total Row (row 32)
    ws_reg.merge_cells(f"A{curr_r}:D{curr_r}")
    ws_reg.cell(row=curr_r, column=1, value="Outside Dhaka City Regional Total / জেলা ও মেডিকেল কলেজ সর্বমোট:").alignment = align_left
    ws_reg.cell(row=curr_r, column=5, value=f"=SUM(E5:E{curr_r-1})").alignment = align_right
    ws_reg.cell(row=curr_r, column=6, value=f"=SUM(F5:F{curr_r-1})").alignment = align_right
    ws_reg.cell(row=curr_r, column=7, value=f"=SUM(G5:G{curr_r-1})").alignment = align_right
    for c in range(1, 8):
        cell = ws_reg.cell(row=curr_r, column=c)
        cell.font = font_total; cell.fill = fill_total; cell.border = border_total
        if c in [5, 6]: cell.number_format = "#,##0"
        elif c == 7: cell.number_format = "0.00%"

    ws_reg.column_dimensions['A'].width = 8; ws_reg.column_dimensions['B'].width = 24
    ws_reg.column_dimensions['C'].width = 46; ws_reg.column_dimensions['D'].width = 42
    ws_reg.column_dimensions['E'].width = 20; ws_reg.column_dimensions['F'].width = 22
    ws_reg.column_dimensions['G'].width = 22

    # -------------------------------------------------------------
    # SHEET 4: Hospital_&_State_Statistics
    # -------------------------------------------------------------
    ws_stat = wb.create_sheet(title="Hospital_&_State_Statistics")
    ws_stat.merge_cells("A1:E1")
    ws_stat["A1"] = f"Comprehensive Surveillance Statistical Summary | {d['day_name']}, {d['date_str']}"
    ws_stat["A1"].font = font_title; ws_stat["A1"].alignment = align_center
    
    ws_stat.merge_cells("A2:E2")
    ws_stat["A2"] = "Descriptive Statistics for States/Divisions and Reporting Healthcare Facilities"
    ws_stat["A2"].font = font_subtitle; ws_stat["A2"].alignment = align_center

    # Section 1: State / Division Statistics
    ws_stat.merge_cells("A4:E4")
    ws_stat["A4"] = "1. State / Division Level Descriptive Statistics (N = 10 Regions)"
    ws_stat["A4"].font = font_sec_hdr; ws_stat["A4"].fill = fill_accent_sec

    stat_hdrs = ["Statistical Measure", "Formula / Source", "Value (Admissions)", "Unit / Format", "Interpretation"]
    for c_idx, h in enumerate(stat_hdrs, start=1):
        cell = ws_stat.cell(row=5, column=c_idx, value=h)
        cell.font = font_tbl_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_cell

    div_stats = [
        ("Total National Admissions", "∑ X", f"=Division_State_Surveillance!C20", "Cases", "Total Dengue admissions nationwide"),
        ("Mean Admissions per Region", "x̄ = ∑X / N", f"=AVERAGE(Division_State_Surveillance!C10:C19)", "Cases/Region", "Average caseload across 10 surveillance zones"),
        ("Median Regional Admissions", "Q2 / Med", f"=MEDIAN(Division_State_Surveillance!C10:C19)", "Cases", "50th percentile regional caseload"),
        ("Standard Deviation", "s", f"=STDEV.S(Division_State_Surveillance!C10:C19)", "Cases", "Dispersion of cases across regions"),
        ("Variance", "s²", f"=VAR.S(Division_State_Surveillance!C10:C19)", "Cases²", "Sample variance of regional distribution"),
        ("Minimum Admissions", "Min", f"=MIN(Division_State_Surveillance!C10:C19)", "Cases", "Lowest regional admissions recorded (Sylhet)"),
        ("Maximum Admissions", "Max", f"=MAX(Division_State_Surveillance!C10:C19)", "Cases", "Highest regional admissions recorded (Dhaka/Outside CC)"),
        ("Range", "Max - Min", f"=C12-C11", "Cases", "Absolute spread of regional caseload"),
        ("Dhaka Metropolitan Concentration", "Dhaka City / National Total", f"=(Division_State_Surveillance!C11+Division_State_Surveillance!C12)/C6", "Percentage", "Proportion of national admissions in Dhaka City"),
        ("Outside Dhaka Regional Caseload", "(National - Dhaka City) / National", f"=(C6-(Division_State_Surveillance!C11+Division_State_Surveillance!C12))/C6", "Percentage", "Proportion of national admissions outside Dhaka City")
    ]
    curr_r = 6
    for label, form, val, unit, interp in div_stats:
        ws_stat.cell(row=curr_r, column=1, value=label).alignment = align_left
        ws_stat.cell(row=curr_r, column=2, value=form).alignment = align_center
        ws_stat.cell(row=curr_r, column=3, value=val).alignment = align_right
        ws_stat.cell(row=curr_r, column=4, value=unit).alignment = align_center
        ws_stat.cell(row=curr_r, column=5, value=interp).alignment = align_left
        
        row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
        for c in range(1, 6):
            cell = ws_stat.cell(row=curr_r, column=c)
            cell.font = font_data
            if row_fill.fill_type: cell.fill = row_fill
            cell.border = border_cell
            if c == 3:
                if "Percentage" in unit: cell.number_format = "0.00%"
                elif "Cases/Region" in unit or "Dispersion" in interp: cell.number_format = "0.00"
                else: cell.number_format = "#,##0"
        curr_r += 1

    # Section 2: Hospital Performance & Sector Statistics
    curr_r += 1
    ws_stat.merge_cells(f"A{curr_r}:E{curr_r}")
    ws_stat.cell(row=curr_r, column=1, value="2. Hospital Sector & Facility Level Statistics (Dhaka & Regional Facilities)").font = font_sec_hdr
    ws_stat.cell(row=curr_r, column=1).fill = fill_accent_sec
    curr_r += 1

    for c_idx, h in enumerate(stat_hdrs, start=1):
        cell = ws_stat.cell(row=curr_r, column=c_idx, value=h)
        cell.font = font_tbl_header; cell.fill = fill_sub_header; cell.alignment = align_center; cell.border = border_cell
    curr_r += 1

    hosp_stats = [
        ("Total Dhaka Reporting Facilities", "Count", 23, "Hospitals", "11 Government/Autonomous + 12 Private Facilities"),
        ("Dhaka Government Hospital Admissions", "∑ Govt", "=Dhaka_Hospitals!E17", "Cases", "Admissions in major public institutions"),
        ("Dhaka Private Hospital Admissions", "∑ Pvt", "=Dhaka_Hospitals!E31", "Cases", "Admissions in private healthcare clinics"),
        ("Government Sector Burden Share", "Govt / Dhaka Total", "=C20/Dhaka_Hospitals!E32", "Percentage", "Proportion of Dhaka cases managed by public hospitals"),
        ("Private Sector Burden Share", "Pvt / Dhaka Total", "=C21/Dhaka_Hospitals!E32", "Percentage", "Proportion of Dhaka cases managed by private hospitals"),
        ("Average Admissions per Dhaka Govt Hospital", "Govt Total / 11", "=C20/11", "Cases/Hosp", "Average patient influx per government hospital"),
        ("Average Admissions per Dhaka Private Hospital", "Pvt Total / 12", "=C21/12", "Cases/Hosp", "Average patient influx per private hospital"),
        ("Highest Burdened Hospital in Country", "DMCH", "=Dhaka_Hospitals!E6", "Cases", "Dhaka Medical College Hospital leading admissions"),
        ("Active Inpatients in Dhaka Hospitals", "Currently Admitted", "=Dhaka_Hospitals!F32", "Patients", "Total occupied beds for dengue in Dhaka"),
        ("Active Inpatients in Regional Hospitals", "Currently Admitted", "=Regional_Hospitals!F32", "Patients", "Total occupied beds in regional medical colleges/districts")
    ]
    for label, form, val, unit, interp in hosp_stats:
        ws_stat.cell(row=curr_r, column=1, value=label).alignment = align_left
        ws_stat.cell(row=curr_r, column=2, value=form).alignment = align_center
        ws_stat.cell(row=curr_r, column=3, value=val).alignment = align_right
        ws_stat.cell(row=curr_r, column=4, value=unit).alignment = align_center
        ws_stat.cell(row=curr_r, column=5, value=interp).alignment = align_left
        
        row_fill = fill_zebra if curr_r % 2 == 1 else PatternFill(fill_type=None)
        for c in range(1, 6):
            cell = ws_stat.cell(row=curr_r, column=c)
            cell.font = font_data
            if row_fill.fill_type: cell.fill = row_fill
            cell.border = border_cell
            if c == 3:
                if "Percentage" in unit: cell.number_format = "0.00%"
                elif "Cases/Hosp" in unit: cell.number_format = "0.00"
                else: cell.number_format = "#,##0"
        curr_r += 1

    ws_stat.column_dimensions['A'].width = 44; ws_stat.column_dimensions['B'].width = 30
    ws_stat.column_dimensions['C'].width = 22; ws_stat.column_dimensions['D'].width = 16
    ws_stat.column_dimensions['E'].width = 44

    wb.save(d["file_name"])
    print(f"Generated daily workbook: {d['file_name']}")

# Run generation of all 4 individual detailed daily files
for d in days_full:
    build_daily_detailed_workbook(d)

print("All 4 daily detailed workbooks created successfully.")
