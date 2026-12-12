import pdfplumber
import os
import json
import re
import csv
from datetime import datetime

bn_to_en = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")

def clean_int(val):
    if val is None:
        return 0
    s = re.sub(r'[^\d]', '', str(val).translate(bn_to_en))
    return int(s) if s else 0

def decode_3pass(s):
    if len(s) >= 3 and len(s) % 3 == 0:
        return s[::3]
    return s

with open("entries.json", "r", encoding="utf-8") as f:
    entries = json.load(f)

daily_records = []
division_records = []

div_names = [
    "Dhaka", "Mymensingh", "Chattogram", "Khulna",
    "Rajshahi", "Rangpur", "Barishal", "Sylhet"
]

for idx, e in enumerate(entries):
    title = e["title"]
    pdf_url = e["pdf_url"]
    pub_date = e["publish_date"]
    
    file_path = f"pdfs_indexed/{idx:02d}.pdf"
    if not os.path.exists(file_path):
        continue
        
    with pdfplumber.open(file_path) as pdf:
        p0 = pdf.pages[0]
        t0 = p0.extract_text() or ""
        
        is_bangla = "গণপ্রজাতন্ত্রী" in t0 or "স্বাস্থ্ু" in t0 or "স্বাস্থ্য" in t0
        
        if is_bangla:
            # --- BENGALI TABULAR REPORT ---
            table = p0.extract_tables()[0]
            
            # Extract date
            date_m = re.search(r'তারিখ[:\s]*([০-৯\d]+[-/.][০-৯\d]+[-/.][০-৯\d]+)', t0)
            date_raw = date_m.group(1).translate(bn_to_en) if date_m else ""
            if not date_raw:
                m_title = re.search(r'(\d{2})[/.-](\d{2})[/.-](\d{4})', title.translate(bn_to_en))
                if m_title:
                    date_raw = f"{m_title.group(1)}-{m_title.group(2)}-{m_title.group(3)}"
            
            parts = re.split(r'[-/.]', date_raw)
            d, m, y = parts[0].zfill(2), parts[1].zfill(2), parts[2]
            if len(y) == 2:
                y = "20" + y
            iso_date = f"{y}-{m}-{d}"
            
            # Row 13 is grand total
            tot_row = table[13]
            tot_nums = [clean_int(c) for c in tot_row if c is not None and clean_int(c) > 0]
            
            adm_24h = tot_nums[0] if len(tot_nums) >= 1 else 0
            deaths_24h = tot_nums[1] if len(tot_nums) >= 2 else 0
            cum_adm = tot_nums[2] if len(tot_nums) >= 3 else 0
            cum_deaths = tot_nums[3] if len(tot_nums) >= 4 else 0
            cum_discharged = tot_nums[4] if len(tot_nums) >= 5 else 0
            currently_admitted = tot_nums[5] if len(tot_nums) >= 6 else 0
            
            # Division rows 5 to 12
            for d_idx, d_name in enumerate(div_names):
                r_idx = 5 + d_idx
                if r_idx < len(table):
                    r = table[r_idx]
                    d_adm_24 = clean_int(r[2]) if len(r) > 2 else 0
                    d_dth_24 = clean_int(r[3]) if len(r) > 3 else 0
                    d_cum_adm = clean_int(r[4]) if len(r) > 4 else 0
                    d_cum_dth = clean_int(r[5]) if len(r) > 5 else 0
                    d_cum_dis = clean_int(r[6]) if len(r) > 6 else 0
                    d_cur_adm = clean_int(r[7]) if len(r) > 7 else 0
                    
                    division_records.append({
                        "Date": iso_date,
                        "Division": d_name,
                        "Admitted_24h": d_adm_24,
                        "Deaths_24h": d_dth_24,
                        "Cum_Admitted": d_cum_adm,
                        "Cum_Deaths": d_cum_dth,
                        "Cum_Discharged": d_cum_dis,
                        "Currently_Hospitalized": d_cur_adm
                    })
            
            dt_obj = datetime.strptime(iso_date, "%Y-%m-%d")
            daily_records.append({
                "Date": iso_date,
                "Day": dt_obj.strftime("%d"),
                "Month": dt_obj.strftime("%m"),
                "Year": dt_obj.strftime("%Y"),
                "Day_Of_Week": dt_obj.strftime("%A"),
                "Admitted_24h": adm_24h,
                "Deaths_24h": deaths_24h,
                "Cum_Admitted": cum_adm,
                "Cum_Deaths": cum_deaths,
                "Cum_Discharged": cum_discharged,
                "Currently_Hospitalized": currently_admitted,
                "Discharged_24h": None,
                "Male_Cases_24h": None,
                "Female_Cases_24h": None,
                "Male_Deaths_24h": None,
                "Female_Deaths_24h": None,
                "Report_Language": "Bengali",
                "Source_Title": title,
                "Source_PDF_URL": pdf_url
            })
            
        else:
            # --- ENGLISH INFOGRAPHIC REPORT ---
            date_m = re.search(r'(\d{1,2}-[A-Za-z]{3}-\d{4})', t0)
            date_str = date_m.group(1) if date_m else ""
            dt_obj = datetime.strptime(date_str, "%d-%b-%Y")
            iso_date = dt_obj.strftime("%Y-%m-%d")
            
            # Summary numbers line (week_cases, week_deaths, cum_cases, cum_deaths)
            lines = [l.strip() for l in t0.split('\n') if l.strip()]
            cum_adm = 0
            cum_deaths = 0
            for i, line in enumerate(lines):
                if date_str in line and i + 1 < len(lines):
                    m = re.findall(r'[\d,]+', lines[i+1])
                    if len(m) >= 4:
                        cum_adm = clean_int(m[2])
                        cum_deaths = clean_int(m[3])
                    break
            
            # 24h cases and deaths from p0 tables
            cases_24h = 0
            deaths_24h = 0
            cases_male = 0
            cases_female = 0
            deaths_male = 0
            deaths_female = 0
            
            tables = p0.extract_tables()
            for t in tables:
                for row in t:
                    row_str = " ".join([str(c) for c in row if c])
                    if "Grand Total" in row_str:
                        nums = [clean_int(c) for c in row if re.search(r'\d+', str(c))]
                        if len(nums) >= 3:
                            if nums[2] > 20:
                                cases_male = nums[0]
                                cases_female = nums[1]
                                cases_24h = nums[2]
                            else:
                                deaths_male = nums[0]
                                deaths_female = nums[1]
                                deaths_24h = nums[2]
                                
            # Page 2 for Discharged with coordinate bounding box
            cum_discharged = 0
            discharged_24h = 0
            if len(pdf.pages) > 1:
                p1 = pdf.pages[1]
                words = p1.extract_words()
                for w in words:
                    top = w['top']
                    x0 = w['x0']
                    text = w['text']
                    if 100 <= top <= 310 and 500 <= x0 <= 750:
                        dec = decode_3pass(text)
                        num = clean_int(dec)
                        if num > 5000:
                            cum_discharged = num
                        elif 0 < num <= 5000 and discharged_24h == 0:
                            discharged_24h = num
            
            currently_admitted = max(0, cum_adm - cum_deaths - cum_discharged) if cum_discharged > 0 else None
            
            daily_records.append({
                "Date": iso_date,
                "Day": dt_obj.strftime("%d"),
                "Month": dt_obj.strftime("%m"),
                "Year": dt_obj.strftime("%Y"),
                "Day_Of_Week": dt_obj.strftime("%A"),
                "Admitted_24h": cases_24h,
                "Deaths_24h": deaths_24h,
                "Cum_Admitted": cum_adm,
                "Cum_Deaths": cum_deaths,
                "Cum_Discharged": cum_discharged if cum_discharged > 0 else None,
                "Currently_Hospitalized": currently_admitted,
                "Discharged_24h": discharged_24h if discharged_24h > 0 else None,
                "Male_Cases_24h": cases_male if cases_male > 0 else None,
                "Female_Cases_24h": cases_female if cases_female > 0 else None,
                "Male_Deaths_24h": deaths_male if deaths_24h > 0 else 0,
                "Female_Deaths_24h": deaths_female if deaths_24h > 0 else 0,
                "Report_Language": "English",
                "Source_Title": title,
                "Source_PDF_URL": pdf_url
            })

# Sort strictly in DAY ORDER (chronological)
daily_records = sorted(daily_records, key=lambda x: x["Date"])
division_records = sorted(division_records, key=lambda x: (x["Date"], x["Division"]))

print(f"Total daily records: {len(daily_records)}")
print(f"Total division records: {len(division_records)}")

# Write to file named "info"
fieldnames_daily = list(daily_records[0].keys())
with open("info", "w", encoding="utf-8-sig", newline="") as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames_daily)
    writer.writeheader()
    writer.writerows(daily_records)

# Also write to info.csv
with open("info.csv", "w", encoding="utf-8-sig", newline="") as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames_daily)
    writer.writeheader()
    writer.writerows(daily_records)

# Also write to dengue_daily_statistical_info.csv
with open("dengue_daily_statistical_info.csv", "w", encoding="utf-8-sig", newline="") as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames_daily)
    writer.writeheader()
    writer.writerows(daily_records)

# Write division records
if division_records:
    fieldnames_div = list(division_records[0].keys())
    with open("dengue_division_statistical_info.csv", "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames_div)
        writer.writeheader()
        writer.writerows(division_records)

print("Saved info, info.csv, dengue_daily_statistical_info.csv, and dengue_division_statistical_info.csv successfully.")
