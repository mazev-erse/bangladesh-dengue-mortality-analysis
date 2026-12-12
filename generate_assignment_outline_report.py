"""
Generate STA102 Assignment Outline-Aligned Word Report for November 2026 Dengue Mortality Data.

Follows the exact structure of the Assignment Outline:
  1. Data Description (source, study period, qualitative & quantitative variables, observation counts)
  2. Qualitative Data Analysis
     - Group A: District-wise Dengue Data
       * Frequency table: District (Zilla) | Dengue Deaths | Relative Frequency | % Relative Frequency
       * District-wise Bar Charts (19 active districts + 64-district overview)
       * Division-only Pie Chart (all 8 divisions)
     - Group B: Hospital and Dhaka Area Dengue Data
       * Categories: Government Hospitals, Private Hospitals, Dhaka District (excluding Dhaka Metropolitan Area)
       * Frequency table: Category | Count (Observations) | Dengue Deaths | Relative Frequency | % Relative Frequency
       * Category-wise Bar Chart, Category-wise Pie Chart, & Dhaka South (DSCC) vs. Dhaka North (DNCC) Pie Chart
  3. Quantitative Data Analysis
     - 5 equal class intervals (0-12, 13-25, 26-38, 39-51, 52-64; width = 13)
     - Frequency table: Deaths Interval | Count Zilla | Frequency | Relative Frequency | % Relative Frequency | Cumulative
     - Histogram, Frequency Polygon, and Ogive (Cumulative Frequency Curve)
  * Includes clear statistical interpretation for every table and visualization.

Input : D:\\STA102 PROJECT\\Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx (Nov 1-25, 2026)
Output: D:\\STA102 PROJECT\\Dengue_November_2026_Assignment_Outline_Report.docx
"""

import os
import math
import textwrap
from collections import Counter
import openpyxl
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx")
CHART_DIR = r"C:\Users\User\.gemini\antigravity\brain\d9331ab3-eee1-48ea-bcce-9bfc893c2a45\scratch\outline_charts"
OUT_DOCX = os.path.join(BASE_DIR, "Dengue_November_2026_Assignment_Outline_Report.docx")

os.makedirs(CHART_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# Palette & Styling Constants
# ---------------------------------------------------------------------------
plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

NAVY = "#1B365D"
STEEL = "#2E75B6"
SLATE = "#4A5568"
MUTED = "#64748B"

DIV_COLORS = {
    "Dhaka": "#1B365D",
    "Chattogram": "#D95F02",
    "Mymensingh": "#2E86AB",
    "Khulna": "#1B9E77",
    "Barishal": "#66A61E",
    "Rajshahi": "#7570B3",
    "Rangpur": "#E7298A",
    "Sylhet": "#B8860B",
}

HEX_NAVY = "1B365D"
HEX_BLUE = "2E75B6"
HEX_SUBHDR = "E8EFF7"
HEX_ZEBRA = "F7FAFC"
HEX_TOTAL = "DCE6F2"
HEX_BORDER = "CBD5E1"
HEX_ACCENT = "EEF4FB"

RGB_NAVY = RGBColor(0x1B, 0x36, 0x5D)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x64, 0x74, 0x8B)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# Verified Dhaka City Corporation Zone Mapping (DSCC / DNCC / Outside CC)
DHAKA_HOSPITAL_ZONE = {
    # Government & Autonomous (Rows 3..20)
    "Dhaka Medical College Hospital": "Dhaka South (DSCC)",
    "SSMC and Mitford Hospital": "Dhaka South (DSCC)",
    "Bangladesh Shishu (Children's) Hospital and Institute": "Dhaka North (DNCC)",
    "Shaheed Suhrawardy Medical College Hospital": "Dhaka North (DNCC)",
    "BSMMU": "Dhaka South (DSCC)",
    "Police Hospital, Rajarbagh": "Dhaka South (DSCC)",
    "Mugda Medical College Hospital": "Dhaka South (DSCC)",
    "BGB Hospital, Pilkhana, Dhaka": "Dhaka South (DSCC)",
    "Combined Military Hospital (CMH), Dhaka": "Dhaka North (DNCC)",
    "Kurmitola General Hospital": "Dhaka North (DNCC)",
    "Kuwait Bangladesh Friendship Hospital": "Dhaka North (DNCC)",
    "250-Bed TB Hospital, Shyamoli": "Dhaka North (DNCC)",
    "Infectious Diseases Hospital, Dhaka": "Dhaka North (DNCC)",
    "Combined Military Hospital (CMH), Savar": "Outside City Corporations",
    "Government Employees Hospital": "Dhaka South (DSCC)",
    "Dhaka Metropolitan General Hospital": "Dhaka South (DSCC)",
    "Dhaka Metropolitan Children's Hospital, Dhaka South City Corporation": "Dhaka South (DSCC)",
    "DNCC Dedicated COVID-19 Hospital, Mohakhali, Dhaka": "Dhaka North (DNCC)",
    # Private Hospitals & Clinics (Rows 21..78)
    "Bangladesh Medical College Hospital": "Dhaka South (DSCC)",
    "Holy Family Red Crescent Hospital": "Dhaka South (DSCC)",
    "Ibn Sina Hospital, Dhanmondi": "Dhaka South (DSCC)",
    "Ibn Sina Hospital, Kalyanpur": "Dhaka North (DNCC)",
    "Square Hospital, Dhanmondi": "Dhaka North (DNCC)",
    "Comfort Nursing, Dhanmondi": "Dhaka South (DSCC)",
    "Shamrita Hospital, Panthapath": "Dhaka North (DNCC)",
    "Delta Medical College, Mirpur": "Dhaka North (DNCC)",
    "Lab Aid Hospital": "Dhaka South (DSCC)",
    "Central Hospital, Dhanmondi": "Dhaka South (DSCC)",
    "High Care Hospital Limited": "Dhaka North (DNCC)",
    "Health and Hope Hospital": "Dhaka South (DSCC)",
    "Green Life Medical Hospital": "Dhaka South (DSCC)",
    "Islami Bank Central Hospital, Kakrail": "Dhaka South (DSCC)",
    "Islami Bank Central Hospital, Mugda": "Dhaka South (DSCC)",
    "United Hospital Limited": "Dhaka North (DNCC)",
    "Khidmah Hospital, Khilgaon": "Dhaka South (DSCC)",
    "Shaheed Monsur Ali Medical College Hospital": "Dhaka North (DNCC)",
    "Sirajul Islam Medical College Hospital": "Dhaka South (DSCC)",
    "Evercare Hospital": "Dhaka North (DNCC)",
    "Ad-Din Women's Medical College Hospital": "Dhaka North (DNCC)",
    "Universal Medical College and Hospital": "Dhaka North (DNCC)",
    "BRB Hospitals Limited": "Dhaka North (DNCC)",
    "Asgar Ali Hospital": "Dhaka South (DSCC)",
    "Bangladesh Specialized Hospital": "Dhaka North (DNCC)",
    "Uttara Adhunik Medical College Hospital": "Dhaka North (DNCC)",
    "Salauddin Hospital": "Dhaka South (DSCC)",
    "Popular Medical College Hospital": "Dhaka South (DSCC)",
    "Uttara Crescent Hospital": "Dhaka North (DNCC)",
    "Anwar Khan Modern Medical College Hospital": "Dhaka South (DSCC)",
    "Medical College for Women and Hospital": "Dhaka North (DNCC)",
    "Dr. M R Khan Shishu (Children's) Hospital": "Dhaka North (DNCC)",
    "Dhaka Central International Medical College Hospital": "Dhaka North (DNCC)",
    "ICH Hospitals Limited": "Dhaka North (DNCC)",
    "Monowara Hospital Private Limited": "Dhaka South (DSCC)",
    "Zainul Haque Sikder Medical College Hospital": "Dhaka South (DSCC)",
    "Enam Medical College Hospital": "Outside City Corporations",
    "AMZ Hospital": "Dhaka North (DNCC)",
    "Life and Care Hospital": "Dhaka South (DSCC)",
    "Farabi General Hospital": "Dhaka South (DSCC)",
    "Japan Bangladesh Friendship Hospital": "Dhaka South (DSCC)",
    "EXIM Bank Hospital": "Dhaka North (DNCC)",
    "Al-Manar Hospital": "Dhaka North (DNCC)",
    "Dhaka Healthcare Hospital": "Dhaka North (DNCC)",
    "Metropolitan Medical Center Limited": "Dhaka North (DNCC)",
    "Bashundhara Ad-din Medical College": "Outside City Corporations",
    "BIHS General Hospital": "Dhaka North (DNCC)",
    "Dhaka Community Medical College Hospital": "Dhaka North (DNCC)",
    "Northern International Medical College and Hospital": "Dhaka South (DSCC)",
    "Ad-Din Barrister Rafique-Ul Haque Hospital, Postogola, Dhaka": "Dhaka South (DSCC)",
    "Alok Hospital, Mirpur": "Dhaka North (DNCC)",
    "City Hospital, Dhaka": "Dhaka North (DNCC)",
    "Crescent Gastroliver and General Hospital": "Dhaka South (DSCC)",
    "Islami Bank Hospital, Mirpur": "Dhaka North (DNCC)",
    "Marks Medical College Hospital": "Dhaka North (DNCC)",
    "Millennium Specialized Hospital Ltd.": "Dhaka South (DSCC)",
    "ICDDR, B Hospital, Mohakhali, Dhaka": "Dhaka North (DNCC)",
    "Insaf Barakah Kidney & General Hospital": "Dhaka North (DNCC)",
    # Row 79
    "Except Dhaka Mohanagar": "Outside City Corporations",
}


# ---------------------------------------------------------------------------
# 1. Data Loading & Exact Validation
# ---------------------------------------------------------------------------
def load_dataset():
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    ws = wb.active

    # Columns 5..29 = Nov 1..25, 2026 (25 active days; cols 30..34 = Nov 26..30 are empty)
    day_cols = list(range(5, 30))

    # Group B: Dhaka Hospitals & Dhaka District (excluding Dhaka Metropolitan Area) (Rows 3..79)
    dhaka_rows = []
    for idx, r in enumerate(range(3, 80), start=1):
        hosp_name = str(ws.cell(r, 4).value or "").strip()
        deaths = sum(int(ws.cell(r, c).value or 0) for c in day_cols)
        if r <= 20:
            category = "Government Hospitals"
        elif r <= 78:
            category = "Private Hospitals"
        else:
            category = "Dhaka District (excluding Dhaka Metropolitan Area)"
        dhaka_rows.append({
            "sl": idx,
            "excel_row": r,
            "hospital": hosp_name,
            "category": category,
            "zone": DHAKA_HOSPITAL_ZONE[hosp_name],
            "deaths": deaths,
        })

    # Aggregate Group B categories
    group_b_order = [
        "Government Hospitals",
        "Private Hospitals",
        "Dhaka District (excluding Dhaka Metropolitan Area)",
    ]
    dhaka_total = sum(x["deaths"] for x in dhaka_rows)
    group_b = []
    for cat in group_b_order:
        cat_rows = [x for x in dhaka_rows if x["category"] == cat]
        obs_count = len(cat_rows)
        cat_deaths = sum(x["deaths"] for x in cat_rows)
        rf = cat_deaths / dhaka_total
        group_b.append({
            "category": cat,
            "count_obs": obs_count,
            "deaths": cat_deaths,
            "rf": rf,
            "pct_rf": rf * 100.0,
        })

    assert sum(x["count_obs"] for x in group_b) == 77
    assert sum(x["deaths"] for x in group_b) == 60

    # Aggregate Dhaka North (DNCC) vs Dhaka South (DSCC) vs Outside City Corporations
    zone_order = [
        "Dhaka South (DSCC)",
        "Dhaka North (DNCC)",
        "Outside City Corporations",
    ]
    dhaka_zones = []
    for z in zone_order:
        z_rows = [x for x in dhaka_rows if x["zone"] == z]
        z_deaths = sum(x["deaths"] for x in z_rows)
        z_rf = z_deaths / dhaka_total
        dhaka_zones.append({
            "zone": z,
            "count_obs": len(z_rows),
            "deaths": z_deaths,
            "rf": z_rf,
            "pct_rf": z_rf * 100.0,
        })
    assert dhaka_zones[0]["deaths"] == 44
    assert dhaka_zones[1]["deaths"] == 16
    assert dhaka_zones[2]["deaths"] == 0

    # Group A: All 64 Districts grouped by 8 Divisions
    div_specs = [
        ("Dhaka", 3, 91),
        ("Mymensingh", 93, 96),
        ("Chattogram", 98, 108),
        ("Khulna", 110, 119),
        ("Rajshahi", 121, 128),
        ("Rangpur", 130, 137),
        ("Barishal", 139, 144),
        ("Sylhet", 146, 149),
    ]

    districts = []
    divisions = {}

    for div_name, r_start, r_end in div_specs:
        div_districts = []
        if div_name == "Dhaka":
            rec_dhaka = {
                "sl": 1,
                "division": "Dhaka",
                "district": "Dhaka",
                "note": "76 Metropolitan Hospitals + Except Dhaka Mohanagar",
                "deaths": dhaka_total,
            }
            districts.append(rec_dhaka)
            div_districts.append(rec_dhaka)
            for r in range(80, 92):
                sl = int(ws.cell(r, 2).value)
                dist_name = str(ws.cell(r, 3).value).strip()
                note = str(ws.cell(r, 4).value or "").strip()
                deaths = sum(int(ws.cell(r, c).value or 0) for c in day_cols)
                rec = {
                    "sl": sl,
                    "division": div_name,
                    "district": dist_name,
                    "note": note,
                    "deaths": deaths,
                }
                districts.append(rec)
                div_districts.append(rec)
        else:
            for r in range(r_start, r_end + 1):
                sl = int(ws.cell(r, 2).value)
                dist_name = str(ws.cell(r, 3).value).strip()
                note = str(ws.cell(r, 4).value or "").strip()
                deaths = sum(int(ws.cell(r, c).value or 0) for c in day_cols)
                rec = {
                    "sl": sl,
                    "division": div_name,
                    "district": dist_name,
                    "note": note,
                    "deaths": deaths,
                }
                districts.append(rec)
                div_districts.append(rec)
        divisions[div_name] = div_districts

    grand_total = sum(d["deaths"] for d in districts)
    assert len(districts) == 64
    assert grand_total == 107

    # Division summary
    division_summary = []
    for div_name, _rs, _re in div_specs:
        d_list = divisions[div_name]
        d_sum = sum(x["deaths"] for x in d_list)
        rf = d_sum / grand_total
        division_summary.append({
            "division": div_name,
            "num_districts": len(d_list),
            "active_districts": sum(1 for x in d_list if x["deaths"] > 0),
            "deaths": d_sum,
            "rf": rf,
            "pct_rf": rf * 100.0,
        })
    division_summary.sort(key=lambda x: (-x["deaths"], x["division"]))

    # Quantitative Data Analysis: 5 equal class intervals across 64 districts
    # Min = 0, Max = 60 -> integer range span = 61 -> width = ceil(61 / 5) = 13
    # Classes: 0-12, 13-25, 26-38, 39-51, 52-64
    intervals = [
        (0, 12, -0.5, 12.5, 6.0),
        (13, 25, 12.5, 25.5, 19.0),
        (26, 38, 25.5, 38.5, 32.0),
        (39, 51, 38.5, 51.5, 45.0),
        (52, 64, 51.5, 64.5, 58.0),
    ]
    quant_rows = []
    cum_deaths = 0
    cum_zillas = 0
    for lo, hi, b_lo, b_hi, mid in intervals:
        in_bin = [d for d in districts if lo <= d["deaths"] <= hi]
        cnt_zilla = len(in_bin)
        freq_deaths = sum(d["deaths"] for d in in_bin)
        rf = freq_deaths / grand_total
        cum_deaths += freq_deaths
        cum_zillas += cnt_zilla
        quant_rows.append({
            "label": f"{lo} – {hi}",
            "lo": lo,
            "hi": hi,
            "b_lo": b_lo,
            "b_hi": b_hi,
            "mid": mid,
            "count_zilla": cnt_zilla,
            "freq": freq_deaths,
            "rf": rf,
            "pct_rf": rf * 100.0,
            "cum_freq": cum_deaths,
            "cum_pct": (cum_deaths / grand_total) * 100.0,
            "cum_zilla": cum_zillas,
        })

    assert sum(q["count_zilla"] for q in quant_rows) == 64
    assert sum(q["freq"] for q in quant_rows) == 107

    # Daily totals across the 25 active days (Nov 1-25, 2026)
    daily_dhaka = [sum(int(ws.cell(r, c).value or 0) for r in range(3, 80)) for c in day_cols]
    daily_other = [
        sum(int(ws.cell(r, c).value or 0) for r in range(80, 150) if ws.cell(r, 2).value is not None)
        for c in day_cols
    ]
    daily_national = [a + b for a, b in zip(daily_dhaka, daily_other)]
    assert sum(daily_dhaka) == 60
    assert sum(daily_other) == 47
    assert sum(daily_national) == 107

    # Helper for Descriptive Statistics (Central Tendency, Dispersion & Position)
    def calc_desc(arr):
        a = np.array(arr, dtype=float)
        n = len(a)
        mean = float(a.mean())
        q1, med, q3 = [float(x) for x in np.percentile(a, [25, 50, 75])]
        iqr = q3 - q1
        cnt = Counter(arr)
        max_f = max(cnt.values())
        modes = sorted([k for k, v in cnt.items() if v == max_f])
        mode_str = ", ".join(str(m) for m in modes) + f" (f={max_f})"
        var = float(a.var(ddof=1))
        sd = float(a.std(ddof=1))
        cv = (sd / mean) * 100.0 if mean > 0 else 0.0
        # Sample skewness (Fisher-Pearson adjusted)
        if sd > 0 and n > 2:
            skew = float((n / ((n - 1) * (n - 2))) * np.sum(((a - mean) / sd) ** 3))
        else:
            skew = 0.0
        return {
            "n": n,
            "sum": int(sum(arr)),
            "mean": mean,
            "median": med,
            "mode_str": mode_str,
            "q1": q1,
            "q3": q3,
            "iqr": iqr,
            "min": int(min(arr)),
            "max": int(max(arr)),
            "range": int(max(arr) - min(arr)),
            "var": var,
            "sd": sd,
            "cv": cv,
            "skew": skew,
            "upper_fence": q3 + 1.5 * iqr,
            "values": list(arr),
        }

    dist_values = [d["deaths"] for d in districts]
    desc_stats = {
        "daily_national": calc_desc(daily_national),
        "daily_dhaka": calc_desc(daily_dhaka),
        "daily_other": calc_desc(daily_other),
        "districts_64": calc_desc(dist_values),
    }

    # Probability Distributions
    def pois_pmf(lam, k):
        return (math.exp(-lam) * (lam ** k)) / math.factorial(k)

    def pois_cdf(lam, k):
        return sum(pois_pmf(lam, i) for i in range(0, k + 1))

    def binom_pmf(n, p, k):
        return math.comb(n, k) * (p ** k) * ((1.0 - p) ** (n - k))

    def binom_cdf(n, p, k):
        return sum(binom_pmf(n, p, i) for i in range(0, k + 1))

    # Poisson models (rate per day across 25 active days)
    poisson_models = []
    for label, lam, obs_arr in [
        ("National Daily Deaths", sum(daily_national) / 25.0, daily_national),
        ("Dhaka District Daily Deaths", sum(daily_dhaka) / 25.0, daily_dhaka),
        ("Outside-Dhaka Daily Deaths", sum(daily_other) / 25.0, daily_other),
    ]:
        p0 = pois_pmf(lam, 0)
        p_ge1 = 1.0 - p0
        p_le4 = pois_cdf(lam, 4)
        p_ge5 = 1.0 - p_le4
        p_ge8 = 1.0 - pois_cdf(lam, 7)
        obs_var = float(np.var(obs_arr, ddof=1))
        poisson_models.append({
            "label": label,
            "lam": lam,
            "vmr": obs_var / lam,
            "p0": p0,
            "p_ge1": p_ge1,
            "p_le4": p_le4,
            "p_ge5": p_ge5,
            "p_ge8": p_ge8,
        })

    # Exponential models (inter-arrival time between consecutive deaths, T ~ Exp(lambda))
    exp_models = []
    for label, deaths_25d in [
        ("National (All Bangladesh)", 107),
        ("Dhaka District", 60),
        ("Dhaka South (DSCC)", 44),
        ("Dhaka North (DNCC)", 16),
    ]:
        lam = deaths_25d / 25.0
        mu_days = 1.0 / lam
        mu_hours = mu_days * 24.0
        exp_models.append({
            "label": label,
            "lam": lam,
            "mu_days": mu_days,
            "mu_hours": mu_hours,
            "p_1h": 1.0 - math.exp(-lam * (1.0 / 24.0)),
            "p_6h": 1.0 - math.exp(-lam * (6.0 / 24.0)),
            "p_12h": 1.0 - math.exp(-lam * 0.5),
            "p_1d": 1.0 - math.exp(-lam * 1.0),
        })

    # Binomial models (3 data-grounded binary scenarios)
    surge_days = sum(1 for x in daily_national if x >= 5)
    binom_specs = [
        ("Dhaka Death Concentration", "Death occurs in Dhaka District", 10, 60 / 107.0, 5),
        ("District Mortality Spread", "Randomly selected district has ≥1 death", 10, 19 / 64.0, 3),
        ("Weekly Surge Days (≥5 deaths)", "Day records ≥5 national deaths (7-day week)", 7, surge_days / 25.0, 3),
    ]
    binom_models = []
    for title, event_desc, n_tr, p_val, k_thr in binom_specs:
        mean_b = n_tr * p_val
        sd_b = math.sqrt(n_tr * p_val * (1.0 - p_val))
        p0 = binom_pmf(n_tr, p_val, 0)
        p_ge1 = 1.0 - p0
        p_ge_k = 1.0 - binom_cdf(n_tr, p_val, k_thr - 1)
        pmf_list = [binom_pmf(n_tr, p_val, k) for k in range(n_tr + 1)]
        binom_models.append({
            "title": title,
            "event_desc": event_desc,
            "n": n_tr,
            "p": p_val,
            "k_thr": k_thr,
            "mean": mean_b,
            "sd": sd_b,
            "p0": p0,
            "p_ge1": p_ge1,
            "p_ge_k": p_ge_k,
            "pmf": pmf_list,
        })

    return {
        "dhaka_rows": dhaka_rows,
        "group_b": group_b,
        "dhaka_zones": dhaka_zones,
        "districts": districts,
        "divisions": divisions,
        "division_summary": division_summary,
        "quant_rows": quant_rows,
        "grand_total": grand_total,
        "dhaka_total": dhaka_total,
        "daily_national": daily_national,
        "daily_dhaka": daily_dhaka,
        "daily_other": daily_other,
        "desc_stats": desc_stats,
        "poisson_models": poisson_models,
        "exp_models": exp_models,
        "binom_models": binom_models,
    }


# ---------------------------------------------------------------------------
# 2. Chart Generation (300 DPI, Publication Grade)
# ---------------------------------------------------------------------------
def make_division_only_pie(division_summary, grand_total):
    """Single pie chart using divisions only (all 8 divisions)."""
    fig, ax = plt.subplots(figsize=(8.6, 5.0), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.04, right=0.58, top=0.83, bottom=0.08)

    labels = [d["division"] for d in division_summary]
    values = [d["deaths"] for d in division_summary]
    colors = [DIV_COLORS[d["division"]] for d in division_summary]

    explode = [0.04 if v == max(values) else 0.0 for v in values]
    wedges, _texts, autotexts = ax.pie(
        values,
        explode=explode,
        colors=colors,
        startangle=135,
        counterclock=False,
        autopct=lambda p: f"{p:.1f}%" if p >= 3.5 else "",
        pctdistance=0.72,
        wedgeprops={"edgecolor": "white", "linewidth": 1.6},
        textprops={"fontsize": 9.2, "fontweight": "bold", "color": "white"},
    )
    ax.axis("equal")

    # Side legend showing all 8 divisions with exact counts & % (prevents tiny-slice overlap)
    legend_labels = [
        f"{d['division']} Division:  {d['deaths']}  ({d['pct_rf']:.2f}%)"
        for d in division_summary
    ]
    ax.legend(
        wedges,
        legend_labels,
        title="Administrative Divisions (n = 107)",
        title_fontsize=9.2,
        loc="center left",
        bbox_to_anchor=(1.02, 0.50),
        frameon=True,
        facecolor="#F8FAFC",
        edgecolor="#CBD5E0",
        fontsize=8.6,
        labelspacing=0.65,
    )

    fig.text(
        0.04, 0.955,
        "Figure 1: Division-Wise Share of Dengue Deaths (All 8 Divisions)",
        fontsize=12.2, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.04, 0.900,
        f"DGHS Surveillance Data (Nov 1–25, 2026)  |  Total National Deaths: n = {grand_total}",
        fontsize=8.5, color=MUTED, ha="left", va="top",
    )

    out_path = os.path.join(CHART_DIR, "fig1_groupA_division_pie.png")
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


def make_district_bar_chart(districts, grand_total):
    """Ranked bar chart of the 19 mortality-reporting districts (%rf) with inset."""
    active = [d for d in districts if d["deaths"] > 0]
    zeros = [d["district"] for d in districts if d["deaths"] == 0]
    active.sort(key=lambda d: (-d["deaths"], d["sl"]))

    fig, ax = plt.subplots(figsize=(10.2, 5.15), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.078, right=0.980, top=0.835, bottom=0.31)

    x_pos = np.arange(len(active))
    names = [d["district"] for d in active]

    for i, d in enumerate(active):
        p_val = (d["deaths"] / grand_total) * 100.0
        col = DIV_COLORS[d["division"]]
        ax.bar(i, p_val, width=0.72, color=col, edgecolor="white", linewidth=0.75, zorder=3)
        ax.text(
            i, p_val + 0.9, f"{p_val:.2f}%\n({d['deaths']})" if i == 0 else f"{p_val:.2f}%",
            ha="center", va="bottom",
            fontsize=7.3 if i == 0 else 6.0,
            fontweight="bold", color=NAVY if i == 0 else "#1A202C",
        )

    ax.set_xticks(x_pos)
    ax.set_xticklabels(names, rotation=42, ha="right", fontsize=8.4, fontweight="bold", color="#1A202C")
    ax.set_ylabel("Percentage Relative Frequency (%rf)", fontsize=9.2, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 64)
    ax.set_yticks([0, 10, 20, 30, 40, 50, 60])
    ax.set_yticklabels(["0%", "10%", "20%", "30%", "40%", "50%", "60%"], fontsize=8.4, color=SLATE)
    ax.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#94A3B8")
    ax.spines["bottom"].set_color("#94A3B8")

    legend_handles = [mpatches.Patch(color=DIV_COLORS[dv], label=dv) for dv in DIV_COLORS]
    ax.legend(
        handles=legend_handles, loc="upper right", bbox_to_anchor=(1.0, 1.03),
        ncol=4, frameon=True, facecolor="#F8FAFC", edgecolor="#CBD5E0",
        fontsize=6.8, handlelength=1.2, columnspacing=1.0,
    )

    # Zoomed inset for the 18 districts outside Dhaka
    ax_in = ax.inset_axes([0.25, 0.36, 0.73, 0.39])
    ax_in.set_facecolor("#FAFBFD")
    other_18 = active[1:]
    xi = np.arange(len(other_18))
    for j, d in enumerate(other_18):
        pv = (d["deaths"] / grand_total) * 100.0
        ax_in.bar(j, pv, width=0.68, color=DIV_COLORS[d["division"]], edgecolor="white", linewidth=0.5, zorder=3)
        ax_in.text(j, pv + 0.35, f"{pv:.2f}%", ha="center", va="bottom", fontsize=5.1, fontweight="bold", color="#1A202C")
    ax_in.set_xticks(xi)
    ax_in.set_xticklabels([d["district"] for d in other_18], rotation=36, ha="right", fontsize=5.6, color="#334155")
    ax_in.set_ylim(0, 12.2)
    ax_in.set_yticks([0, 3, 6, 9])
    ax_in.set_yticklabels(["0%", "3%", "6%", "9%"], fontsize=6.3, color=SLATE)
    ax_in.yaxis.grid(True, linestyle=":", alpha=0.55, color="#94A3B8", zorder=0)
    ax_in.set_axisbelow(True)
    ax_in.set_title(
        "Zoomed View: Outside-Dhaka Districts (18 Districts, 0%–11%)",
        fontsize=7.0, fontweight="bold", color=NAVY, pad=3, loc="left",
    )
    for sp in ("top", "right"):
        ax_in.spines[sp].set_color("#E2E8F0")
        ax_in.spines[sp].set_linewidth(0.6)
    for sp in ("left", "bottom"):
        ax_in.spines[sp].set_color("#94A3B8")
        ax_in.spines[sp].set_linewidth(0.75)

    fig.text(
        0.03, 0.96,
        "Figure 2: District-Wise Bar Chart (% Relative Frequency of Dengue Deaths)",
        fontsize=12.0, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.03, 0.902,
        f"19 Mortality-Reporting Districts Ranked by %rf = (f / n) × 100%  (n = {grand_total} Total Deaths, Nov 1–25, 2026)",
        fontsize=8.1, color=MUTED, ha="left", va="top",
    )

    zero_note = textwrap.fill(
        "Note: Sum of all 64 district %rf = 100.00% (n = 107). The remaining 45 districts recorded 0.00% (0 deaths): "
        + ", ".join(zeros) + ".",
        width=150,
    )
    fig.text(0.03, 0.015, zero_note, fontsize=6.8, color=MUTED, ha="left", va="bottom", linespacing=1.22)

    out_path = os.path.join(CHART_DIR, "fig2_groupA_district_bar.png")
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


def make_group_b_charts(group_b, dhaka_total):
    """Category-wise bar chart and category-wise pie chart for Group B."""
    short_labels = [
        "Government\nHospitals\n(18 entries)",
        "Private\nHospitals\n(58 entries)",
        "Dhaka District\n(excl. Metro Area)\n(1 entry)",
    ]
    legend_names = [
        "Government Hospitals",
        "Private Hospitals",
        "Dhaka District (excl. DMA)",
    ]
    values = [g["deaths"] for g in group_b]
    pcts = [g["pct_rf"] for g in group_b]
    colors = ["#1B365D", "#D95F02", "#64748B"]

    # --- Bar Chart ---
    fig, ax = plt.subplots(figsize=(8.2, 4.4), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.10, right=0.96, top=0.80, bottom=0.22)

    x = np.arange(len(group_b))
    bars = ax.bar(x, values, width=0.52, color=colors, edgecolor="white", linewidth=1.0, zorder=3)
    for idx, bar in enumerate(bars):
        h = bar.get_height()
        ax.text(
            bar.get_x() + bar.get_width() / 2.0,
            h + 1.4,
            f"{h} deaths\n({pcts[idx]:.2f}%)",
            ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY if idx == 0 else "#1A202C",
        )

    ax.set_xticks(x)
    ax.set_xticklabels(short_labels, fontsize=8.8, fontweight="bold", color="#1A202C")
    ax.set_ylabel("Dengue Deaths (f)", fontsize=9.2, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 70)
    ax.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    fig.text(
        0.04, 0.94,
        "Figure 3: Category-Wise Bar Chart — Hospital & Dhaka Area Dengue Deaths",
        fontsize=11.6, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.04, 0.878,
        f"Government vs. Private Hospitals vs. Dhaka District excl. DMA (n = {dhaka_total} Dhaka District Deaths, Nov 1–25, 2026)",
        fontsize=8.2, color=MUTED, ha="left", va="top",
    )

    bar_path = os.path.join(CHART_DIR, "fig3_groupB_category_bar.png")
    fig.savefig(bar_path, dpi=300, facecolor="white")
    plt.close(fig)

    # --- Pie Chart ---
    fig2, ax2 = plt.subplots(figsize=(8.4, 4.5), dpi=300, facecolor="white")
    fig2.subplots_adjust(left=0.04, right=0.56, top=0.80, bottom=0.08)

    # Plot only non-zero wedges so matplotlib doesn't overlap 0% text, and put all 3 in legend
    nz_indices = [i for i, v in enumerate(values) if v > 0]
    nz_vals = [values[i] for i in nz_indices]
    nz_cols = [colors[i] for i in nz_indices]

    wedges, _t, autotexts = ax2.pie(
        nz_vals,
        explode=[0.04 if i == 0 else 0.0 for i in range(len(nz_vals))],
        colors=nz_cols,
        startangle=120,
        counterclock=False,
        autopct=lambda p: f"{p:.2f}%" if p >= 10 else "",
        pctdistance=0.60,
        wedgeprops={"edgecolor": "white", "linewidth": 1.6},
        textprops={"fontsize": 9.5, "fontweight": "bold", "color": "white"},
    )
    # Place clean callout for the narrow 5.00% Private Hospitals wedge outside the circle
    ang = (wedges[1].theta2 + wedges[1].theta1) / 2.0
    rad = np.deg2rad(ang)
    ax2.annotate(
        "5.00%",
        xy=(0.88 * np.cos(rad), 0.88 * np.sin(rad)),
        xytext=(1.22 * np.cos(rad), 1.22 * np.sin(rad)),
        ha="center", va="center",
        fontsize=9.0, fontweight="bold", color="#C2410C",
        arrowprops={"arrowstyle": "-", "color": "#C2410C", "lw": 1.2},
    )
    ax2.axis("equal")

    # Build legend handles for ALL 3 categories (including 0.00% outside DMA)
    legend_handles = [
        mpatches.Patch(color=colors[i], label=f"{legend_names[i]}:  {values[i]} ({pcts[i]:.2f}%)")
        for i in range(len(group_b))
    ]
    ax2.legend(
        handles=legend_handles,
        title="Dhaka Area Categories (n = 60)",
        title_fontsize=9.0,
        loc="center left",
        bbox_to_anchor=(1.02, 0.50),
        frameon=True,
        facecolor="#F8FAFC",
        edgecolor="#CBD5E0",
        fontsize=8.5,
        labelspacing=0.75,
    )

    fig2.text(
        0.04, 0.94,
        "Figure 4: Category-Wise Pie Chart — Hospital & Dhaka Area Dengue Deaths",
        fontsize=11.6, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig2.text(
        0.04, 0.878,
        f"Share of Dhaka District Mortality by Facility Sector & Area (n = {dhaka_total} Deaths, Nov 1–25, 2026)",
        fontsize=8.2, color=MUTED, ha="left", va="top",
    )

    pie_path = os.path.join(CHART_DIR, "fig4_groupB_category_pie.png")
    fig2.savefig(pie_path, dpi=300, facecolor="white")
    plt.close(fig2)

    return bar_path, pie_path


def make_dhaka_north_south_pie(dhaka_zones, dhaka_total):
    """Pie chart comparing Dhaka South (DSCC) vs. Dhaka North (DNCC) dengue deaths."""
    fig, ax = plt.subplots(figsize=(8.4, 4.5), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.04, right=0.56, top=0.80, bottom=0.08)

    colors = ["#1B365D", "#2E86AB", "#94A3B8"]
    values = [z["deaths"] for z in dhaka_zones]
    pcts = [z["pct_rf"] for z in dhaka_zones]
    labels = [z["zone"] for z in dhaka_zones]

    # Plot only non-zero slices (DSCC & DNCC); list Outside City Corporations in legend for completeness
    nz_indices = [i for i, v in enumerate(values) if v > 0]
    nz_vals = [values[i] for i in nz_indices]
    nz_cols = [colors[i] for i in nz_indices]

    wedges, _texts, autotexts = ax.pie(
        nz_vals,
        explode=[0.04 if i == 0 else 0.0 for i in range(len(nz_vals))],
        colors=nz_cols,
        startangle=130,
        counterclock=False,
        autopct=lambda p: f"{p:.2f}%",
        pctdistance=0.58,
        wedgeprops={"edgecolor": "white", "linewidth": 1.8},
        textprops={"fontsize": 10.0, "fontweight": "bold", "color": "white"},
    )
    ax.axis("equal")

    legend_handles = [
        mpatches.Patch(
            color=colors[i],
            label=f"{labels[i]}:  {values[i]} ({pcts[i]:.2f}%)",
        )
        for i in range(len(dhaka_zones))
    ]
    ax.legend(
        handles=legend_handles,
        title=f"Dhaka City Corporation Zones (n = {dhaka_total})",
        title_fontsize=9.0,
        loc="center left",
        bbox_to_anchor=(1.02, 0.50),
        frameon=True,
        facecolor="#F8FAFC",
        edgecolor="#CBD5E0",
        fontsize=8.5,
        labelspacing=0.75,
    )

    fig.text(
        0.04, 0.94,
        "Figure 5: Dhaka South (DSCC) vs. Dhaka North (DNCC) Pie Chart",
        fontsize=11.6, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.04, 0.878,
        f"Share of Dhaka District Dengue Deaths by City Corporation Zone (n = {dhaka_total} Deaths, Nov 1–25, 2026)",
        fontsize=8.2, color=MUTED, ha="left", va="top",
    )

    out_path = os.path.join(CHART_DIR, "fig5_groupB_dhaka_north_south_pie.png")
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


def make_quantitative_charts(quant_rows, grand_total):
    """Create Histogram, Frequency Polygon, and Ogive (Cumulative Frequency Curve)."""
    b_los = [q["b_lo"] for q in quant_rows]
    b_his = [q["b_hi"] for q in quant_rows]
    mids = [q["mid"] for q in quant_rows]
    freqs = [q["freq"] for q in quant_rows]
    zillas = [q["count_zilla"] for q in quant_rows]
    cums = [q["cum_freq"] for q in quant_rows]
    labels = [q["label"] for q in quant_rows]
    width = 13.0

    # --- Figure 6: Histogram (Touching Bars across True Class Boundaries) ---
    fig1, ax1 = plt.subplots(figsize=(8.6, 4.6), dpi=300, facecolor="white")
    fig1.subplots_adjust(left=0.10, right=0.96, top=0.81, bottom=0.17)

    bars = ax1.bar(
        mids, freqs, width=width, align="center",
        color="#2E75B6", edgecolor="#1B365D", linewidth=1.2, alpha=0.92, zorder=3,
    )
    for bar, f, z, pct in zip(bars, freqs, zillas, [q["pct_rf"] for q in quant_rows]):
        ax1.text(
            bar.get_x() + bar.get_width() / 2.0,
            f + 1.5,
            f"{f} deaths ({pct:.2f}%)\n[{z} {'Zilla' if z == 1 else 'Zillas'}]",
            ha="center", va="bottom", fontsize=7.8, fontweight="bold",
            color=NAVY if f > 0 else MUTED,
        )

    ax1.set_xticks(mids)
    ax1.set_xticklabels([f"{lbl}\n(Mid: {int(m)})" for lbl, m in zip(labels, mids)], fontsize=8.4, fontweight="bold", color="#1A202C")
    ax1.set_xlim(-3, 67)
    ax1.set_ylim(0, 72)
    ax1.set_xlabel("Dengue Deaths Class Interval (Deaths per Zilla)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Frequency (Total Dengue Deaths)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax1.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    fig1.text(
        0.04, 0.945,
        "Figure 6: Histogram of Grouped Dengue Deaths Across 64 Zillas (5 Equal Intervals)",
        fontsize=11.5, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig1.text(
        0.04, 0.885,
        f"Equal Class Width = 13  |  True Boundaries: [-0.5, 12.5] to [51.5, 64.5]  |  n = {grand_total} Deaths across 64 Zillas",
        fontsize=8.1, color=MUTED, ha="left", va="top",
    )
    hist_path = os.path.join(CHART_DIR, "fig6_quant_histogram.png")
    fig1.savefig(hist_path, dpi=300, facecolor="white")
    plt.close(fig1)

    # --- Figure 7: Frequency Polygon ---
    fig2, ax2 = plt.subplots(figsize=(8.6, 4.6), dpi=300, facecolor="white")
    fig2.subplots_adjust(left=0.10, right=0.96, top=0.81, bottom=0.17)

    # Anchor polygon at adjacent midpoints (-7 and 71) at y = 0
    poly_x = [-7.0] + mids + [71.0]
    poly_y = [0] + freqs + [0]

    # Faint reference histogram bars behind polygon
    ax2.bar(mids, freqs, width=width, align="center", color="#DCE6F2", edgecolor="#B8C9DF", linewidth=0.8, alpha=0.55, zorder=2, label="Class Histogram (Reference)")
    ax2.plot(poly_x, poly_y, color="#D95F02", linewidth=2.3, marker="o", markersize=7, markerfacecolor="#1B365D", markeredgecolor="white", markeredgewidth=1.0, zorder=4, label="Frequency Polygon")

    for mx, fy, z in zip(mids, freqs, zillas):
        ax2.text(
            mx, fy + 2.5 if fy > 0 else 3.2,
            f"{fy}\n({z} {'Zilla' if z == 1 else 'Zillas'})",
            ha="center", va="bottom", fontsize=7.8, fontweight="bold",
            color=NAVY if fy > 0 else MUTED,
            bbox={"boxstyle": "round,pad=0.18", "facecolor": "white", "edgecolor": "none", "alpha": 0.88},
            zorder=5,
        )

    ax2.set_xticks(mids)
    ax2.set_xticklabels([f"Mid {int(m)}\n({lbl})" for lbl, m in zip(labels, mids)], fontsize=8.4, fontweight="bold", color="#1A202C")
    ax2.set_xlim(-10, 74)
    ax2.set_ylim(0, 72)
    ax2.set_xlabel("Class Midpoints (Deaths per Zilla)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Frequency (Total Dengue Deaths)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax2.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper center", frameon=True, facecolor="#F8FAFC", edgecolor="#CBD5E0", fontsize=8.2)

    fig2.text(
        0.04, 0.945,
        "Figure 7: Frequency Polygon of Grouped Dengue Deaths (5 Equal Class Intervals)",
        fontsize=11.5, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig2.text(
        0.04, 0.885,
        "Plotted at Class Midpoints (6, 19, 32, 45, 58) with Zero-Anchored Tails at -7 and 71",
        fontsize=8.1, color=MUTED, ha="left", va="top",
    )
    poly_path = os.path.join(CHART_DIR, "fig7_quant_polygon.png")
    fig2.savefig(poly_path, dpi=300, facecolor="white")
    plt.close(fig2)

    # --- Figure 8: Ogive (Less-Than Cumulative Frequency Curve) ---
    fig3, ax3 = plt.subplots(figsize=(8.6, 4.6), dpi=300, facecolor="white")
    fig3.subplots_adjust(left=0.10, right=0.90, top=0.81, bottom=0.17)

    ogive_x = [b_los[0]] + b_his
    ogive_y = [0] + cums

    ax3.plot(ogive_x, ogive_y, color="#1B365D", linewidth=2.5, marker="s", markersize=6.8, markerfacecolor="#2E75B6", markeredgecolor="white", markeredgewidth=1.0, zorder=4)
    ax3.fill_between(ogive_x, ogive_y, color="#2E75B6", alpha=0.10, zorder=2)

    for idx_o, (ox, oy) in enumerate(zip(ogive_x, ogive_y)):
        pct = (oy / grand_total) * 100.0
        if idx_o == 0:
            tx, ty, ha, va = ox + 0.5, oy + 5.0, "left", "bottom"
        elif idx_o == len(ogive_x) - 2:
            tx, ty, ha, va = ox - 1.2, oy + 4.0, "right", "bottom"
        elif idx_o == len(ogive_x) - 1:
            tx, ty, ha, va = ox - 0.8, oy + 4.5, "right", "bottom"
        else:
            tx, ty, ha, va = ox, oy + 4.0, "center", "bottom"
        ax3.text(
            tx, ty,
            f"{oy} ({pct:.1f}%)",
            ha=ha, va=va,
            fontsize=7.8, fontweight="bold", color=NAVY,
            bbox={"boxstyle": "round,pad=0.15", "facecolor": "white", "edgecolor": "none", "alpha": 0.85},
            zorder=5,
        )

    ax3.set_xticks(ogive_x)
    ax3.set_xticklabels([f"{x:.1f}" for x in ogive_x], fontsize=8.4, fontweight="bold", color="#1A202C")
    ax3.set_xlim(-4, 68)
    ax3.set_ylim(0, 124)
    ax3.set_xlabel("Upper Class Boundaries (Dengue Deaths per Zilla)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax3.set_ylabel("Cumulative Frequency (Deaths)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax3.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax3.set_axisbelow(True)
    ax3.spines["top"].set_visible(False)

    ax3_r = ax3.twinx()
    ax3_r.set_ylim(0, (124 / grand_total) * 100.0)
    ax3_r.set_yticks([0, 25, 50, 75, 100])
    ax3_r.set_yticklabels(["0%", "25%", "50%", "75%", "100%"], fontsize=8.2, color=MUTED)
    ax3_r.set_ylabel("Cumulative % Relative Frequency", fontsize=8.8, fontweight="bold", color=MUTED)
    ax3_r.spines["top"].set_visible(False)

    fig3.text(
        0.04, 0.945,
        "Figure 8: Ogive (Less-Than Cumulative Frequency Curve) of Dengue Deaths",
        fontsize=11.5, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig3.text(
        0.04, 0.885,
        f"Cumulative Deaths Across Upper Class Boundaries (-0.5 to 64.5)  |  Total = {grand_total} Deaths (100.0%)",
        fontsize=8.1, color=MUTED, ha="left", va="top",
    )
    ogive_path = os.path.join(CHART_DIR, "fig8_quant_ogive.png")
    fig3.savefig(ogive_path, dpi=300, facecolor="white")
    plt.close(fig3)

    return hist_path, poly_path, ogive_path


def make_boxplot_chart(data):
    """Figure 9: Side-by-side Box Plots (Daily Deaths across 25 days & 64-Zilla Outlier View)."""
    fig, (ax1, ax2) = plt.subplots(
        1, 2, figsize=(9.6, 4.6), dpi=300, facecolor="white",
        gridspec_kw={"width_ratios": [1.35, 1.0]},
    )
    fig.subplots_adjust(left=0.07, right=0.97, top=0.79, bottom=0.14, wspace=0.28)

    # Panel A: Daily Deaths (National, Dhaka, Outside Dhaka)
    daily_groups = [data["daily_national"], data["daily_dhaka"], data["daily_other"]]
    daily_labels = ["National\n(25 days)", "Dhaka District\n(25 days)", "Outside Dhaka\n(25 days)"]
    box_cols = ["#1B365D", "#2E75B6", "#1B9E77"]

    bp1 = ax1.boxplot(
        daily_groups,
        patch_artist=True,
        widths=0.48,
        showmeans=True,
        meanprops={"marker": "D", "markerfacecolor": "#D95F02", "markeredgecolor": "white", "markersize": 6.5},
        medianprops={"color": "#F59E0B", "linewidth": 2.2},
        whiskerprops={"color": "#475569", "linewidth": 1.3},
        capprops={"color": "#475569", "linewidth": 1.3},
        flierprops={"marker": "o", "markerfacecolor": "#DC2626", "markeredgecolor": "white", "markersize": 6.5},
    )
    for patch, col in zip(bp1["boxes"], box_cols):
        patch.set_facecolor(col)
        patch.set_alpha(0.85)
        patch.set_edgecolor("#0F172A")
        patch.set_linewidth(1.0)

    ax1.set_xticklabels(daily_labels, fontsize=8.4, fontweight="bold", color="#1E293B")
    ax1.set_ylabel("Daily Dengue Deaths", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_title("A. Daily Deaths Distribution (Nov 1–25, 2026)", fontsize=9.4, fontweight="bold", color=NAVY, pad=8)
    ax1.set_ylim(-0.5, 9.5)
    ax1.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8")
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Annotate means neatly
    for i, grp in enumerate(daily_groups, start=1):
        m_val = float(np.mean(grp))
        ax1.text(i + 0.28, m_val, f"μ={m_val:.2f}", fontsize=7.2, fontweight="bold", color="#C2410C", va="center")

    # Panel B: District-Wise Total Deaths (64 Zillas) — clearly flags Dhaka = 60 outlier
    dist_vals = [d["deaths"] for d in data["districts"]]
    bp2 = ax2.boxplot(
        [dist_vals],
        patch_artist=True,
        widths=0.42,
        showmeans=True,
        meanprops={"marker": "D", "markerfacecolor": "#D95F02", "markeredgecolor": "white", "markersize": 6.5},
        medianprops={"color": "#F59E0B", "linewidth": 2.2},
        whiskerprops={"color": "#475569", "linewidth": 1.3},
        capprops={"color": "#475569", "linewidth": 1.3},
        flierprops={"marker": "o", "markerfacecolor": "#DC2626", "markeredgecolor": "white", "markersize": 6.2},
    )
    bp2["boxes"][0].set_facecolor("#2E86AB")
    bp2["boxes"][0].set_alpha(0.85)
    bp2["boxes"][0].set_edgecolor("#0F172A")

    ax2.set_xticklabels(["All 64 Zillas\n(25-Day Total)"], fontsize=8.4, fontweight="bold", color="#1E293B")
    ax2.set_ylabel("Total Deaths per Zilla", fontsize=8.8, fontweight="bold", color=NAVY)
    ax2.set_title("B. 64-Zilla Spread & Outliers", fontsize=9.4, fontweight="bold", color=NAVY, pad=8)
    ax2.set_ylim(-3, 68)
    ax2.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8")
    ax2.set_axisbelow(True)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    ax2.annotate(
        "Extreme Outlier:\nDhaka (60 deaths)",
        xy=(1.0, 60),
        xytext=(1.18, 52),
        fontsize=7.6, fontweight="bold", color="#B91C1C",
        arrowprops={"arrowstyle": "->", "color": "#B91C1C", "lw": 1.2},
    )
    ax2.annotate(
        "Secondary Outliers:\nChattogram (10), Mymensingh (9),\nTangail (6), etc.",
        xy=(1.0, 10),
        xytext=(1.16, 20),
        fontsize=7.0, color="#475569",
        arrowprops={"arrowstyle": "->", "color": "#64748B", "lw": 1.0},
    )
    ax2.set_xlim(0.55, 1.78)

    fig.text(
        0.04, 0.95,
        "Figure 9: Box Plots of Daily Dengue Deaths (25 Days) and 64-Zilla Totals",
        fontsize=11.6, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.04, 0.89,
        "Orange Line = Median (Q2)  |  Orange Diamond = Mean  |  Red Dots = Statistical Outliers (> Q3 + 1.5 × IQR)",
        fontsize=8.0, color=MUTED, ha="left", va="top",
    )

    out_path = os.path.join(CHART_DIR, "fig9_descriptive_boxplot.png")
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


def make_poisson_chart(data):
    """Figure 10: Observed Daily National Deaths vs. Theoretical Poisson(lambda = 4.28) Distribution."""
    daily_nat = data["daily_national"]
    lam = sum(daily_nat) / 25.0
    ks = list(range(0, 11))
    obs_cnt = Counter(daily_nat)
    obs_probs = [obs_cnt.get(k, 0) / 25.0 for k in ks]
    pois_probs = [(math.exp(-lam) * (lam ** k)) / math.factorial(k) for k in ks]

    fig, ax = plt.subplots(figsize=(8.6, 4.5), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.10, right=0.96, top=0.80, bottom=0.15)

    x = np.arange(len(ks))
    ax.bar(x, obs_probs, width=0.58, color="#2E75B6", edgecolor=NAVY, linewidth=1.0, alpha=0.82, label="Observed Relative Frequency (25 Days)", zorder=3)
    ax.plot(x, pois_probs, color="#D95F02", linewidth=2.4, marker="o", markersize=6.5, markerfacecolor="#1B365D", markeredgecolor="white", label=f"Theoretical Poisson PMF (λ = {lam:.2f})", zorder=4)

    for xi, pp in zip(x, pois_probs):
        if pp >= 0.02:
            ax.text(xi, pp + 0.014, f"{pp:.3f}", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color="#C2410C")

    ax.set_xticks(x)
    ax.set_xticklabels([str(k) for k in ks], fontsize=8.5, fontweight="bold", color="#1E293B")
    ax.set_xlabel("Daily National Dengue Deaths (k)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax.set_ylabel("Probability / Relative Frequency", fontsize=9.0, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 0.34)
    ax.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper right", frameon=True, facecolor="#F8FAFC", edgecolor="#CBD5E0", fontsize=8.2)

    fig.text(
        0.04, 0.945,
        "Figure 10: Observed Daily Deaths vs. Theoretical Poisson Distribution (λ = 4.28)",
        fontsize=11.4, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.04, 0.885,
        f"National Daily Mortality (n = 25 Days, Total = 107)  |  Mean = 4.28, Sample Variance = 5.04 (VMR = 1.18 ≈ 1)",
        fontsize=8.1, color=MUTED, ha="left", va="top",
    )

    out_path = os.path.join(CHART_DIR, "fig10_poisson_fit.png")
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


def make_exponential_chart(data):
    """Figure 11: Exponential CDF Curves P(T <= t) for Inter-Arrival Time Between Deaths."""
    t_hours = np.linspace(0, 36, 300)
    t_days = t_hours / 24.0

    fig, ax = plt.subplots(figsize=(8.6, 4.5), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.10, right=0.96, top=0.80, bottom=0.15)

    line_colors = ["#1B365D", "#D95F02", "#2E86AB", "#1B9E77"]
    for em, col in zip(data["exp_models"], line_colors):
        cdf = 1.0 - np.exp(-em["lam"] * t_days)
        ax.plot(
            t_hours, cdf * 100.0, linewidth=2.3, color=col,
            label=f"{em['label']} (λ={em['lam']:.2f}/d, μ={em['mu_hours']:.1f}h)",
        )

    # Mark 6h and 24h reference lines
    for hr, lbl, y_pos in [(6, "6 hrs", 8), (24, "24 hrs (1 day)", 56)]:
        ax.axvline(hr, color="#94A3B8", linestyle=":", linewidth=1.2)
        ax.text(hr + 0.4, y_pos, lbl, fontsize=7.6, color=SLATE, fontweight="bold")

    ax.set_xlabel("Waiting Time Between Consecutive Deaths, t (Hours)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax.set_ylabel("Cumulative Probability P(T ≤ t) (%)", fontsize=9.0, fontweight="bold", color=NAVY)
    ax.set_xlim(0, 36)
    ax.set_ylim(0, 105)
    ax.set_xticks([0, 6, 12, 18, 24, 30, 36])
    ax.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8")
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower right", frameon=True, facecolor="#F8FAFC", edgecolor="#CBD5E0", fontsize=8.0)

    fig.text(
        0.04, 0.945,
        "Figure 11: Exponential Inter-Arrival Time CDF — Probability of Next Death Within t Hours",
        fontsize=11.2, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.04, 0.885,
        "Derived from Poisson Death Rates (λ = Deaths / 25 Days)  |  Mean Inter-Arrival Time μ = 1 / λ",
        fontsize=8.1, color=MUTED, ha="left", va="top",
    )

    out_path = os.path.join(CHART_DIR, "fig11_exponential_cdf.png")
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


def make_binomial_chart(data):
    """Figure 12: Binomial PMF Bar Charts Across 3 Data-Grounded Risk Scenarios."""
    fig, axes = plt.subplots(1, 3, figsize=(9.8, 4.1), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.065, right=0.985, top=0.75, bottom=0.16, wspace=0.26)

    bar_cols = ["#1B365D", "#2E86AB", "#D95F02"]
    for ax, bm, col in zip(axes, data["binom_models"], bar_cols):
        ks = list(range(bm["n"] + 1))
        pmf = bm["pmf"]
        colors = [col if k >= bm["k_thr"] else "#CBD5E1" for k in ks]
        ax.bar(ks, pmf, width=0.72, color=colors, edgecolor="white", linewidth=0.6, zorder=3)
        ax.set_xticks(ks)
        ax.set_xticklabels([str(k) for k in ks], fontsize=7.2, color="#1E293B")
        ax.set_xlabel("Successes (k)", fontsize=8.0, fontweight="bold", color=NAVY)
        ax.set_title(
            f"{bm['title']}\n(n={bm['n']}, p={bm['p']:.3f})",
            fontsize=8.2, fontweight="bold", color=NAVY, pad=6,
        )
        ax.set_ylim(0, max(pmf) * 1.24)
        ax.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
        ax.set_axisbelow(True)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.text(
            0.97, 0.94,
            f"Shaded: k ≥ {bm['k_thr']}\nP = {bm['p_ge_k']:.4f}",
            transform=ax.transAxes, ha="right", va="top",
            fontsize=7.2, fontweight="bold", color=col,
            bbox={"boxstyle": "round,pad=0.25", "facecolor": "#F8FAFC", "edgecolor": col, "linewidth": 0.8},
        )
    axes[0].set_ylabel("Probability P(X = k)", fontsize=8.5, fontweight="bold", color=NAVY)

    fig.text(
        0.03, 0.945,
        "Figure 12: Binomial Probability Distributions Across Three Dengue Risk Scenarios",
        fontsize=11.4, fontweight="bold", color=NAVY, ha="left", va="top",
    )
    fig.text(
        0.03, 0.875,
        "Colored Bars Highlight Tail Event P(X ≥ k)  |  Parameters p Estimated Directly from Nov 1–25, 2026 Surveillance Data",
        fontsize=8.0, color=MUTED, ha="left", va="top",
    )

    out_path = os.path.join(CHART_DIR, "fig12_binomial_pmf.png")
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


# ---------------------------------------------------------------------------
# 3. Word Formatting Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag == qn("w:shd"):
            tcPr.remove(child)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag == qn("w:tcMar"):
            tcPr.remove(child)
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag == qn("w:tcBorders"):
            tcPr.remove(child)
    tcBorders = OxmlElement("w:tcBorders")
    for side_name, spec in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        if spec is not None:
            val, sz, color = spec
            el = OxmlElement(f"w:{side_name}")
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
            tcBorders.append(el)
    tcPr.append(tcBorders)


def set_table_borders(table, color=HEX_BORDER, sz=4):
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        if child.tag == qn("w:tblBorders"):
            tblPr.remove(child)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_repeat_header(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def set_col_widths(table, widths_in):
    table.autofit = False
    for row in table.rows:
        for cell, w in zip(row.cells, widths_in):
            cell.width = Inches(w)
            tcPr = cell._tc.get_or_add_tcPr()
            for child in list(tcPr):
                if child.tag == qn("w:tcW"):
                    tcPr.remove(child)
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(int(w * 1440)))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)


def write_cell(cell, text, size=8.5, bold=False, italic=False, color=RGB_DARK,
               align=WD_ALIGN_PARAGRAPH.LEFT, fill=None, pad=(45, 45, 70, 70)):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.08
    run = p.add_run(str(text))
    run.font.name = "Calibri"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    if fill:
        set_cell_shading(cell, fill)
    if pad:
        set_cell_margins(cell, *pad)


def add_field(paragraph, field_name):
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(8.5)
    run.font.color.rgb = RGB_MUTED
    for tag in (
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>',
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_name} </w:instrText>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>',
    ):
        run._r.append(parse_xml(tag))


def add_section_heading(doc, number_str, title_text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, HEX_ACCENT)
    set_cell_margins(cell, top=80, bottom=80, left=140, right=140)
    set_cell_borders(
        cell,
        top=("none", 0, "FFFFFF"),
        bottom=("single", 12, HEX_NAVY),
        left=("single", 24, HEX_NAVY),
        right=("none", 0, "FFFFFF"),
    )
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    r1 = p.add_run(f"{number_str}  ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(12.5)
    r1.bold = True
    r1.font.color.rgb = RGB_BLUE
    r2 = p.add_run(title_text)
    r2.font.name = "Calibri"
    r2.font.size = Pt(12.5)
    r2.bold = True
    r2.font.color.rgb = RGB_NAVY
    set_col_widths(tbl, [6.97])

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.keep_with_next = True


def add_subheading(doc, title_text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title_text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.0)
    r.bold = True
    r.font.color.rgb = RGB_BLUE
    return p


def add_body_para(doc, text, bold_prefix=None, space_after=6, size=9.8, italic=False, color=RGB_DARK, keep_with_next=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.18
    p.paragraph_format.keep_with_next = keep_with_next
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.bold = True
        rb.font.color.rgb = RGB_NAVY
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.italic = italic
    r.font.color.rgb = color
    return p


def add_bullet(doc, bold_prefix, text, space_after=3.5):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(9.5)
        rb.bold = True
        rb.font.color.rgb = RGB_NAVY
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGB_DARK
    return p


def add_interpretation_box(doc, title, bullets):
    """Add a clean left-accented callout box for chart/table interpretations."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_row_cant_split(tbl.rows[0])
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, "F8FAFC")
    set_cell_margins(cell, top=80, bottom=80, left=140, right=120)
    set_cell_borders(
        cell,
        top=("single", 4, HEX_BORDER),
        bottom=("single", 4, HEX_BORDER),
        left=("single", 18, HEX_BLUE),
        right=("single", 4, HEX_BORDER),
    )
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    rt = p.add_run(title)
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.8)
    rt.bold = True
    rt.font.color.rgb = RGB_NAVY

    for b_prefix, b_text in bullets:
        bp = cell.add_paragraph()
        bp.paragraph_format.space_before = Pt(1)
        bp.paragraph_format.space_after = Pt(2)
        bp.paragraph_format.left_indent = Inches(0.15)
        bp.paragraph_format.line_spacing = 1.14
        r0 = bp.add_run("•  ")
        r0.font.name = "Calibri"
        r0.font.size = Pt(9.3)
        r0.bold = True
        r0.font.color.rgb = RGB_BLUE
        if b_prefix:
            r1 = bp.add_run(b_prefix)
            r1.font.name = "Calibri"
            r1.font.size = Pt(9.3)
            r1.bold = True
            r1.font.color.rgb = RGB_NAVY
        r2 = bp.add_run(b_text)
        r2.font.name = "Calibri"
        r2.font.size = Pt(9.3)
        r2.font.color.rgb = RGB_DARK

    set_col_widths(tbl, [6.97])
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)


def add_figure_image(doc, img_path, width_in=6.85):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(img_path, width=Inches(width_in))


def add_caption(doc, label, text, space_before=2, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    r1 = p.add_run(label + " ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.8)
    r1.bold = True
    r1.font.color.rgb = RGB_NAVY
    r2 = p.add_run(text)
    r2.font.name = "Calibri"
    r2.font.size = Pt(8.8)
    r2.italic = True
    r2.font.color.rgb = RGB_MUTED
    return p


# ---------------------------------------------------------------------------
# 4. Assemble Full Assignment Report
# ---------------------------------------------------------------------------
def build_document(data, charts):
    doc = Document()

    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hp.paragraph_format.space_after = Pt(4)
        hr = hp.add_run("STA102 Assignment  |  Dengue Data Analysis (Nov 1–25, 2026)  |  Group: Standard Deviants")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.3)
        hr.italic = True
        hr.font.color.rgb = RGB_MUTED
        hp._p.get_or_add_pPr().append(
            parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="3" w:color="CBD5E1"/></w:pBdr>')
        )

        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(4)
        fp._p.get_or_add_pPr().append(
            parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="3" w:color="CBD5E1"/></w:pBdr>')
        )
        fr1 = fp.add_run("Source: DGHS Daily Dengue Surveillance Bulletins (Nov 1–25, 2026)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.3)
        fr1.font.color.rgb = RGB_MUTED
        add_field(fp, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.3)
        fr2.font.color.rgb = RGB_MUTED
        add_field(fp, "NUMPAGES")

    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    # --- Title Banner ---
    banner = doc.add_table(rows=2, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = banner.cell(0, 0)
    set_cell_shading(c0, HEX_NAVY)
    set_cell_margins(c0, top=140, bottom=90, left=180, right=180)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(3)
    r_course = p0.add_run("STA102: BIOSTATISTICS & STATISTICAL DATA ANALYSIS  |  ASSIGNMENT REPORT")
    r_course.font.name = "Calibri"
    r_course.font.size = Pt(9.0)
    r_course.bold = True
    r_course.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)

    p1 = c0.add_paragraph()
    p1.paragraph_format.space_after = Pt(2)
    r_title = p1.add_run("Dengue Data Analysis by Using Statistical Tools")
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(17.5)
    r_title.bold = True
    r_title.font.color.rgb = RGB_WHITE

    p2 = c0.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    r_sub = p2.add_run("Bangladesh Dengue Mortality Surveillance Dataset (November 1–25, 2026)")
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(10.0)
    r_sub.italic = True
    r_sub.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    c1 = banner.cell(1, 0)
    set_cell_shading(c1, HEX_SUBHDR)
    set_cell_margins(c1, top=70, bottom=70, left=180, right=180)
    set_cell_borders(c1, bottom=("single", 12, HEX_NAVY))
    pm = c1.paragraphs[0]
    pm.paragraph_format.space_after = Pt(0)
    rm = pm.add_run(
        "Group: Standard Deviants   |   Bangladesh Dengue Mortality Surveillance Analysis (Nov 1–25, 2026)"
    )
    rm.font.name = "Calibri"
    rm.font.size = Pt(8.6)
    rm.bold = True
    rm.font.color.rgb = RGB_NAVY
    set_col_widths(banner, [6.97])

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_after = Pt(6)

    # =========================================================================
    # SECTION 1: DATA DESCRIPTION
    # =========================================================================
    add_section_heading(doc, "1.", "Data Description")

    add_body_para(
        doc,
        "This analysis examines national dengue mortality surveillance records extracted from "
        "Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx, compiled from daily press releases "
        "published by the Directorate General of Health Services (DGHS), Ministry of Health and Family Welfare, Bangladesh. "
        "While the assignment outline uses the generic label 'Dengue Cases', this dataset specifically records confirmed "
        "dengue-attributed deaths; all tables and charts therefore report Dengue Deaths transparently under the outline's structure.",
    )

    # Summary metadata table for Section 1
    meta_rows = [
        ("Data Source", "Directorate General of Health Services (DGHS) Daily Dengue Surveillance Press Releases (Bangladesh)."),
        ("Study Period", "November 1, 2026 to November 25, 2026 (25 consecutive active observation days; columns for Nov 26–30 contain no reported entries)."),
        ("Qualitative Variables", "1. Administrative Division (8 nominal categories: Dhaka, Chattogram, Mymensingh, Khulna, Rajshahi, Rangpur, Barishal, Sylhet).\n"
                                    "2. District / Zilla (64 administrative districts across Bangladesh).\n"
                                    "3. Facility / Area Name (76 named Dhaka Metropolitan hospitals + 1 'Except Dhaka Mohanagar' district entry).\n"
                                    "4. Group B Sector/Area Category (Government Hospitals, Private Hospitals, Dhaka District excluding Dhaka Metropolitan Area)."),
        ("Quantitative Variables", "1. Daily Dengue Deaths (discrete count per facility/district per day).\n"
                                     "2. Total 25-Day Dengue Deaths (discrete count per facility/district; district range: 0 to 60 deaths; national total n = 107).\n"
                                     "3. Derived Proportions & Grouping Metrics (Relative Frequency f/n, % Relative Frequency, and Cumulative Frequency)."),
        ("Number of Observations", "• 140 spatial surveillance rows in the master worksheet (77 Dhaka District entries + 63 other districts) across 25 active days (3,500 daily facility/district cells).\n"
                                     "• Group A (District-wise): 64 Zilla observations totaling n = 107 deaths (19 active districts, 45 zero-death districts).\n"
                                     "• Group B (Dhaka Hospitals & Area): 77 Dhaka observations (18 Government/Autonomous hospitals, 58 Private hospitals, 1 Outside-Metro entry) totaling n = 60 deaths."),
    ]

    t_meta = doc.add_table(rows=len(meta_rows) + 1, cols=2)
    t_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_meta)
    set_row_repeat_header(t_meta.rows[0])
    set_row_cant_split(t_meta.rows[0])
    write_cell(t_meta.cell(0, 0), "Dataset Attribute", size=9.0, bold=True, color=RGB_WHITE, fill=HEX_NAVY)
    write_cell(t_meta.cell(0, 1), "Description & Specification", size=9.0, bold=True, color=RGB_WHITE, fill=HEX_NAVY)
    for idx, (attr, desc) in enumerate(meta_rows, start=1):
        row = t_meta.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        write_cell(row.cells[0], attr, size=8.8, bold=True, color=RGB_NAVY, fill=bg)
        write_cell(row.cells[1], desc, size=8.8, color=RGB_DARK, fill=bg)
    set_col_widths(t_meta, [1.85, 5.12])

    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_after = Pt(6)

    # =========================================================================
    # SECTION 2: QUALITATIVE DATA ANALYSIS
    # =========================================================================
    add_section_heading(doc, "2.", "Qualitative Data Analysis")

    add_body_para(
        doc,
        "Qualitative (categorical) dengue mortality data are summarized using frequency, relative frequency (rf = f / n), "
        "and percentage relative frequency (%rf = [f / n] × 100%) tables, accompanied by bar charts and pie charts across two groups: "
        "Group A (District-wise and Division-wise) and Group B (Dhaka Hospital Sector & Outside-Metropolitan Area).",
    )

    # --- Group A ---
    add_subheading(doc, "Group A: District-Wise Dengue Data (All 64 Zillas & 8 Divisions)")

    add_body_para(
        doc,
        "Table 1 presents the complete district-wise frequency distribution across all 64 Zillas of Bangladesh (n = 107 total deaths). "
        "Figure 1 displays the Division-only pie chart across all 8 administrative divisions, and Figure 2 displays the District-wise bar chart.",
    )

    # Group A Table: District (Zilla) | Dengue Deaths | Relative Frequency | % Relative Frequency (with Sl & Division for clarity)
    add_caption(doc, "Table 1:", "Group A — District-Wise Frequency Distribution of Dengue Deaths (All 64 Districts, Nov 1–25, 2026).", space_before=2, space_after=4)
    districts_sorted = sorted(data["districts"], key=lambda d: (-d["deaths"], d["sl"]))
    gt = data["grand_total"]

    t_ga = doc.add_table(rows=len(districts_sorted) + 2, cols=6)
    t_ga.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_ga)
    set_row_repeat_header(t_ga.rows[0])
    set_row_cant_split(t_ga.rows[0])

    ga_headers = ["Sl.", "Division", "District (Zilla)", "Dengue Deaths (f)", "Relative Frequency", "% Relative Frequency"]
    ga_aligns = [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]
    for ci, h in enumerate(ga_headers):
        write_cell(t_ga.cell(0, ci), h, size=8.4, bold=True, color=RGB_WHITE, align=ga_aligns[ci], fill=HEX_NAVY)

    for idx, d in enumerate(districts_sorted, start=1):
        row = t_ga.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        rf = d["deaths"] / gt
        pct = rf * 100.0
        bold_row = d["deaths"] > 0
        vals = [str(idx), d["division"], d["district"], str(d["deaths"]), f"{rf:.4f}", f"{pct:.2f}%"]
        for ci, v in enumerate(vals):
            write_cell(row.cells[ci], v, size=8.1, bold=bold_row, color=RGB_DARK if bold_row else RGB_MUTED, align=ga_aligns[ci], fill=bg, pad=(28, 28, 55, 55))

    tot_row_ga = t_ga.rows[-1]
    set_row_cant_split(tot_row_ga)
    ga_tot_vals = ["", "All 8 Divisions", "Grand Total (64 Districts)", str(gt), "1.0000", "100.00%"]
    for ci, v in enumerate(ga_tot_vals):
        write_cell(tot_row_ga.cells[ci], v, size=8.4, bold=True, color=RGB_NAVY, align=ga_aligns[ci], fill=HEX_TOTAL)
    set_col_widths(t_ga, [0.42, 1.05, 2.05, 1.15, 1.15, 1.15])

    sp_ga = doc.add_paragraph()
    sp_ga.paragraph_format.space_after = Pt(4)

    # Compact 8-Division Summary Table right above Figure 1
    add_caption(doc, "Table 1B:", "Division-Wise Frequency Distribution Summary (All 8 Administrative Divisions, n = 107).", space_before=2, space_after=4)
    t_div = doc.add_table(rows=len(data["division_summary"]) + 2, cols=5)
    t_div.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_div)
    set_row_repeat_header(t_div.rows[0])
    set_row_cant_split(t_div.rows[0])
    div_headers = ["Division", "Districts (Active)", "Dengue Deaths (f)", "Relative Frequency", "% Relative Frequency"]
    div_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]
    for ci, h in enumerate(div_headers):
        write_cell(t_div.cell(0, ci), h, size=8.4, bold=True, color=RGB_WHITE, align=div_aligns[ci], fill=HEX_NAVY)
    for idx, dv in enumerate(data["division_summary"], start=1):
        row = t_div.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        vals = [f"{dv['division']} Division", f"{dv['num_districts']} ({dv['active_districts']})", str(dv["deaths"]), f"{dv['rf']:.4f}", f"{dv['pct_rf']:.2f}%"]
        for ci, v in enumerate(vals):
            write_cell(row.cells[ci], v, size=8.3, bold=(ci == 0), color=RGB_DARK, align=div_aligns[ci], fill=bg)
    tot_row_div = t_div.rows[-1]
    set_row_cant_split(tot_row_div)
    for ci, v in enumerate(["Total (All 8 Divisions)", "64 (19)", str(gt), "1.0000", "100.00%"]):
        write_cell(tot_row_div.cells[ci], v, size=8.5, bold=True, color=RGB_NAVY, align=div_aligns[ci], fill=HEX_TOTAL)
    set_col_widths(t_div, [1.85, 1.32, 1.25, 1.25, 1.30])

    sp_div = doc.add_paragraph()
    sp_div.paragraph_format.space_after = Pt(4)

    # Division-only Pie Chart (Figure 1)
    add_figure_image(doc, charts["div_pie"], width_in=6.75)
    add_caption(doc, "Figure 1:", "Division-only pie chart showing the share of national dengue deaths across all 8 divisions (n = 107).")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 1 (Division-Only Pie Chart):",
        [
            ("Extreme Dhaka Concentration: ", "Dhaka Division dominates national dengue mortality with 69 deaths (64.49%), nearly two-thirds of all deaths recorded nationwide."),
            ("Secondary Regional Clusters: ", "Chattogram (11 deaths; 10.28%), Mymensingh (9 deaths; 8.41%), and Khulna (9 deaths; 8.41%) together contribute another 27.10% (29 deaths)."),
            ("Minimal Burden in Remaining Divisions: ", "Barishal (4 deaths; 3.74%), Rajshahi (3 deaths; 2.80%), Rangpur (1 death; 0.93%), and Sylhet (1 death; 0.93%) collectively account for only 8.41% of total mortality."),
        ],
    )

    # District-wise Bar Chart (Figure 2)
    add_figure_image(doc, charts["dist_bar"], width_in=6.88)
    add_caption(doc, "Figure 2:", "District-wise bar chart of percentage relative frequency (%rf) across the 19 affected districts (remaining 45 districts = 0.00%).")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 2 (District-Wise Bar Chart):",
        [
            ("Primary National Epicenter: ", "Dhaka District alone accounts for 60 of 107 deaths (56.07%), six times higher than the second-highest district, Chattogram (10 deaths; 9.35%)."),
            ("Top Four Districts: ", "Dhaka (56.07%), Chattogram (9.35%), Mymensingh (8.41%), and Tangail (5.61%) together account for 79.44% (85/107) of national mortality."),
            ("Heavy Right-Skewed Tail: ", "Only 19 of 64 districts (29.69%) reported any deaths during November 1–25, 2026, while 45 districts (70.31%) recorded zero fatalities."),
        ],
    )

    # --- Group B ---
    add_subheading(doc, "Group B: Hospital and Dhaka Area Dengue Data")

    add_body_para(
        doc,
        "Table 2 summarizes the 77 Dhaka District surveillance entries grouped into the three required categories: "
        "Government Hospitals (18 public and autonomous facilities, rows 3–20), Private Hospitals (58 private/non-government facilities, rows 21–78), "
        "and Dhaka District excluding Dhaka Metropolitan Area ('Except Dhaka Mohanagar', row 79). "
        "Figures 3 and 4 visualize these sector/area proportions via a category-wise bar chart and pie chart, "
        "while Figure 5 presents an additional pie chart comparing Dhaka South (DSCC) versus Dhaka North (DNCC).",
    )

    add_caption(doc, "Table 2:", "Group B — Category-Wise Frequency Distribution for Dhaka Hospitals and Outside-Metro Area (n = 60).", space_before=2, space_after=4)
    t_gb = doc.add_table(rows=len(data["group_b"]) + 2, cols=5)
    t_gb.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_gb)
    set_row_repeat_header(t_gb.rows[0])
    set_row_cant_split(t_gb.rows[0])

    gb_headers = ["Category", "Count (Observations)", "Dengue Deaths", "Relative Frequency", "% Relative Frequency"]
    gb_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]
    for ci, h in enumerate(gb_headers):
        write_cell(t_gb.cell(0, ci), h, size=8.5, bold=True, color=RGB_WHITE, align=gb_aligns[ci], fill=HEX_NAVY)

    for idx, g in enumerate(data["group_b"], start=1):
        row = t_gb.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        vals = [g["category"], str(g["count_obs"]), str(g["deaths"]), f"{g['rf']:.4f}", f"{g['pct_rf']:.2f}%"]
        for ci, v in enumerate(vals):
            write_cell(row.cells[ci], v, size=8.5, bold=(ci == 0), color=RGB_DARK, align=gb_aligns[ci], fill=bg)

    tot_row_gb = t_gb.rows[-1]
    set_row_cant_split(tot_row_gb)
    gb_tot_vals = ["Total (Dhaka District Entries)", "77", str(data["dhaka_total"]), "1.0000", "100.00%"]
    for ci, v in enumerate(gb_tot_vals):
        write_cell(tot_row_gb.cells[ci], v, size=8.6, bold=True, color=RGB_NAVY, align=gb_aligns[ci], fill=HEX_TOTAL)
    set_col_widths(t_gb, [2.77, 1.15, 1.00, 1.02, 1.03])

    sp_gb = doc.add_paragraph()
    sp_gb.paragraph_format.space_after = Pt(4)

    add_figure_image(doc, charts["gb_bar"], width_in=6.55)
    add_caption(doc, "Figure 3:", "Category-wise bar chart comparing dengue deaths across Government Hospitals, Private Hospitals, and Dhaka District (excluding DMA).")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 3 (Group B Category-Wise Bar Chart):",
        [
            ("Public-Sector Burden: ", "Although Government Hospitals represent only 18 of 77 entries (23.38% of facilities), they recorded 57 of 60 Dhaka deaths (95.00%), led by DMCH (21), Kurmitola General (13), Mugda MCH (10), and SSMC Mitford (9)."),
            ("Low Private-Sector Mortality Share: ", "Private Hospitals comprise 58 entries (75.32% of listed facilities) yet accounted for only 3 deaths (5.00%): Asgar Ali Hospital (2) and Popular Medical College Hospital (1)."),
            ("Outside Metropolitan Area: ", "Dhaka District outside Dhaka Metropolitan Area ('Except Dhaka Mohanagar') recorded 0 deaths (0.00%), confirming that fatal cases were managed within central urban tertiary hospitals."),
        ],
    )

    add_figure_image(doc, charts["gb_pie"], width_in=6.55)
    add_caption(doc, "Figure 4:", "Category-wise pie chart showing proportional share of Dhaka mortality by hospital sector and area (n = 60).")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 4 (Group B Category-Wise Pie Chart):",
        [
            ("Overwhelming Government Dominance: ", "Government Hospitals occupy 95.00% of the pie chart, highlighting heavy referral of severe/critical dengue patients to public tertiary medical colleges."),
            ("Minimal Non-Public Share: ", "Private Hospitals contribute just 5.00%, and Dhaka District outside the Metropolitan Area contributes 0.00% (shown in the legend for completeness)."),
        ],
    )

    add_figure_image(doc, charts["dhaka_ns_pie"], width_in=6.55)
    add_caption(doc, "Figure 5:", "Pie chart comparing dengue deaths between Dhaka South City Corporation (DSCC) and Dhaka North City Corporation (DNCC) (n = 60).")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 5 (Dhaka South vs. Dhaka North Pie Chart):",
        [
            ("Dhaka South (DSCC) Majority: ", "Hospitals located in Dhaka South City Corporation recorded 44 of 60 Dhaka deaths (73.33%), driven primarily by Dhaka Medical College Hospital (21), Mugda Medical College Hospital (10), SSMC & Mitford Hospital (9), Asgar Ali Hospital (2), BSMMU (1), and Popular Medical College Hospital (1)."),
            ("Dhaka North (DNCC) Share: ", "Hospitals in Dhaka North City Corporation recorded 16 of 60 Dhaka deaths (26.67%), led by Kurmitola General Hospital (13), Shaheed Suhrawardy Medical College Hospital (2), and Bangladesh Shishu Hospital (1)."),
            ("Outside City Corporations: ", "Facilities outside DSCC/DNCC (Savar, Keraniganj, and Except Dhaka Mohanagar) recorded 0 deaths (0.00%, shown in the legend for completeness)."),
        ],
    )

    # =========================================================================
    # SECTION 3: QUANTITATIVE DATA ANALYSIS
    # =========================================================================
    add_section_heading(doc, "3.", "Quantitative Data Analysis")

    add_body_para(
        doc,
        "To analyze the numerical distribution of dengue deaths across the 64 districts (Zillas), district death counts "
        "(Min = 0, Max = 60) are grouped into 5 equal non-overlapping integer class intervals. Using class width "
        "w = ceil((60 − 0 + 1) / 5) = ceil(12.2) = 13, the five equal intervals are 0–12, 13–25, 26–38, 39–51, and 52–64 "
        "(with true continuous class boundaries [-0.5, 12.5], [12.5, 25.5], [25.5, 38.5], [38.5, 51.5], and [51.5, 64.5]). "
        "Table 3 reports both Count Zilla (number of districts per interval, summing to 64) and Frequency (total dengue deaths per interval, summing to 107), "
        "along with Relative Frequency, % Relative Frequency, and Cumulative Frequency.",
    )

    add_caption(doc, "Table 3:", "Quantitative Frequency Distribution of Dengue Deaths Grouped into 5 Equal Class Intervals (64 Zillas; n = 107 Deaths).", space_before=2, space_after=4)
    t_q = doc.add_table(rows=len(data["quant_rows"]) + 2, cols=6)
    t_q.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_q)
    set_row_repeat_header(t_q.rows[0])
    set_row_cant_split(t_q.rows[0])

    q_headers = ["Deaths Interval", "Count Zilla", "Frequency (Deaths)", "Relative Frequency", "% Relative Frequency", "Cumulative"]
    q_aligns = [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]
    for ci, h in enumerate(q_headers):
        write_cell(t_q.cell(0, ci), h, size=8.5, bold=True, color=RGB_WHITE, align=q_aligns[ci], fill=HEX_NAVY)

    for idx, q in enumerate(data["quant_rows"], start=1):
        row = t_q.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        vals = [
            q["label"],
            str(q["count_zilla"]),
            str(q["freq"]),
            f"{q['rf']:.4f}",
            f"{q['pct_rf']:.2f}%",
            f"{q['cum_freq']} ({q['cum_pct']:.2f}%)",
        ]
        for ci, v in enumerate(vals):
            write_cell(row.cells[ci], v, size=8.5, bold=(q["freq"] > 0), color=RGB_DARK if q["freq"] > 0 else RGB_MUTED, align=q_aligns[ci], fill=bg)

    tot_row_q = t_q.rows[-1]
    set_row_cant_split(tot_row_q)
    q_tot_vals = ["Total (5 Classes)", "64", str(gt), "1.0000", "100.00%", "107 (100.00%)"]
    for ci, v in enumerate(q_tot_vals):
        write_cell(tot_row_q.cells[ci], v, size=8.6, bold=True, color=RGB_NAVY, align=q_aligns[ci], fill=HEX_TOTAL)
    set_col_widths(t_q, [1.18, 0.92, 1.15, 1.18, 1.24, 1.30])

    sp_q = doc.add_paragraph()
    sp_q.paragraph_format.space_after = Pt(4)

    # Histogram (Figure 6)
    add_figure_image(doc, charts["hist"], width_in=6.75)
    add_caption(doc, "Figure 6:", "Histogram of grouped dengue deaths across 5 equal class intervals (touching continuous class boundaries).")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 6 (Histogram):",
        [
            ("Bimodal Split with Empty Middle Classes: ", "All 107 deaths fall exclusively into the lowest class (0–12: 47 deaths across 63 Zillas, 43.93%) and the highest class (52–64: 60 deaths in 1 Zilla — Dhaka, 56.07%)."),
            ("Zero-Frequency Gap (13–51): ", "The three middle intervals (13–25, 26–38, and 39–51) contain 0 districts and 0 deaths, proving a stark structural gap between Dhaka (60 deaths) and the next-highest district (Chattogram, 10 deaths)."),
        ],
    )

    # Frequency Polygon (Figure 7)
    add_figure_image(doc, charts["poly"], width_in=6.75)
    add_caption(doc, "Figure 7:", "Frequency polygon plotted at class midpoints (6, 19, 32, 45, 58) with zero-anchored tails.")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 7 (Frequency Polygon):",
        [
            ("Sharp U-Shaped Trajectory: ", "The polygon starts at 47 deaths at midpoint 6 (0–12 class), drops to 0 across midpoints 19, 32, and 45, and rises steeply to its peak of 60 deaths at midpoint 58 (52–64 class)."),
            ("Statistical Implication: ", "This sharp polarization shows that national dengue mortality is not gradually distributed across districts; rather, one extreme outlier (Dhaka) drives more than half of all deaths."),
        ],
    )

    # Ogive (Figure 8)
    add_figure_image(doc, charts["ogive"], width_in=6.75)
    add_caption(doc, "Figure 8:", "Ogive (less-than cumulative frequency curve) across upper class boundaries (-0.5 to 64.5).")
    add_interpretation_box(
        doc,
        "Interpretation of Figure 8 (Ogive / Cumulative Frequency Curve):",
        [
            ("Initial Jump at 12.5: ", "The curve rises from 0 at -0.5 to 47 deaths (43.93%) at the first upper boundary (12.5), encompassing 63 of 64 districts (98.44% of Zillas)."),
            ("Long Flat Plateau (12.5 to 51.5): ", "The ogive stays completely flat at 47 deaths across upper boundaries 25.5, 38.5, and 51.5 because no district recorded between 13 and 51 deaths."),
            ("Final Steep Ascent (51.5 to 64.5): ", "Adding the single top class (Dhaka = 60 deaths) pushes the cumulative curve steeply from 47 to 107 deaths (100.00%) at upper boundary 64.5."),
        ],
    )

    # =========================================================================
    # SECTION 4: DESCRIPTIVE STATISTICS & BOX PLOT
    # =========================================================================
    add_section_heading(doc, "4.", "Descriptive Statistics & Distribution Spread (Box Plot)")

    add_body_para(
        doc,
        "To quantify central tendency, dispersion, and relative position across both time and geography, Table 4 summarizes "
        "key descriptive statistics for Daily National Deaths (25 days), Daily Dhaka District Deaths (25 days), Daily Outside-Dhaka Deaths (25 days), "
        "and District-Wise Total Deaths across all 64 Zillas. Figure 9 visualizes the five-number summaries and statistical outliers via side-by-side box plots.",
    )

    ds = data["desc_stats"]
    add_caption(doc, "Table 4:", "Descriptive Statistics — Central Tendency, Dispersion & Position (Nov 1–25, 2026).", space_before=2, space_after=4)
    desc_rows = [
        ("Observations (n)", f"{ds['daily_national']['n']} days", f"{ds['daily_dhaka']['n']} days", f"{ds['daily_other']['n']} days", f"{ds['districts_64']['n']} Zillas"),
        ("Total Deaths (Σx)", str(ds["daily_national"]["sum"]), str(ds["daily_dhaka"]["sum"]), str(ds["daily_other"]["sum"]), str(ds["districts_64"]["sum"])),
        ("Mean (x̄)", f"{ds['daily_national']['mean']:.2f}", f"{ds['daily_dhaka']['mean']:.2f}", f"{ds['daily_other']['mean']:.2f}", f"{ds['districts_64']['mean']:.2f}"),
        ("Median (Q2)", f"{ds['daily_national']['median']:.2f}", f"{ds['daily_dhaka']['median']:.2f}", f"{ds['daily_other']['median']:.2f}", f"{ds['districts_64']['median']:.2f}"),
        ("Mode", ds["daily_national"]["mode_str"], ds["daily_dhaka"]["mode_str"], ds["daily_other"]["mode_str"], ds["districts_64"]["mode_str"]),
        ("First Quartile (Q1)", f"{ds['daily_national']['q1']:.2f}", f"{ds['daily_dhaka']['q1']:.2f}", f"{ds['daily_other']['q1']:.2f}", f"{ds['districts_64']['q1']:.2f}"),
        ("Third Quartile (Q3)", f"{ds['daily_national']['q3']:.2f}", f"{ds['daily_dhaka']['q3']:.2f}", f"{ds['daily_other']['q3']:.2f}", f"{ds['districts_64']['q3']:.2f}"),
        ("Interquartile Range (IQR)", f"{ds['daily_national']['iqr']:.2f}", f"{ds['daily_dhaka']['iqr']:.2f}", f"{ds['daily_other']['iqr']:.2f}", f"{ds['districts_64']['iqr']:.2f}"),
        ("Min – Max (Range)", f"{ds['daily_national']['min']} – {ds['daily_national']['max']} ({ds['daily_national']['range']})", f"{ds['daily_dhaka']['min']} – {ds['daily_dhaka']['max']} ({ds['daily_dhaka']['range']})", f"{ds['daily_other']['min']} – {ds['daily_other']['max']} ({ds['daily_other']['range']})", f"{ds['districts_64']['min']} – {ds['districts_64']['max']} ({ds['districts_64']['range']})"),
        ("Sample Variance (s²)", f"{ds['daily_national']['var']:.2f}", f"{ds['daily_dhaka']['var']:.2f}", f"{ds['daily_other']['var']:.2f}", f"{ds['districts_64']['var']:.2f}"),
        ("Sample Std. Dev. (s)", f"{ds['daily_national']['sd']:.2f}", f"{ds['daily_dhaka']['sd']:.2f}", f"{ds['daily_other']['sd']:.2f}", f"{ds['districts_64']['sd']:.2f}"),
        ("Coeff. of Variation (CV)", f"{ds['daily_national']['cv']:.1f}%", f"{ds['daily_dhaka']['cv']:.1f}%", f"{ds['daily_other']['cv']:.1f}%", f"{ds['districts_64']['cv']:.1f}%"),
        ("Skewness", f"{ds['daily_national']['skew']:.2f}", f"{ds['daily_dhaka']['skew']:.2f}", f"{ds['daily_other']['skew']:.2f}", f"{ds['districts_64']['skew']:.2f}"),
    ]
    t_ds = doc.add_table(rows=len(desc_rows) + 1, cols=5)
    t_ds.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_ds)
    set_row_repeat_header(t_ds.rows[0])
    set_row_cant_split(t_ds.rows[0])
    ds_hdrs = ["Statistic", "Daily National", "Daily Dhaka", "Daily Outside Dhaka", "64 Zillas Total"]
    ds_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]
    for ci, h in enumerate(ds_hdrs):
        write_cell(t_ds.cell(0, ci), h, size=8.4, bold=True, color=RGB_WHITE, align=ds_aligns[ci], fill=HEX_NAVY)
    for idx, rvals in enumerate(desc_rows, start=1):
        row = t_ds.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        for ci, v in enumerate(rvals):
            write_cell(row.cells[ci], v, size=8.3, bold=(ci == 0), color=RGB_NAVY if ci == 0 else RGB_DARK, align=ds_aligns[ci], fill=bg)
    set_col_widths(t_ds, [1.85, 1.25, 1.25, 1.32, 1.30])

    sp_ds = doc.add_paragraph()
    sp_ds.paragraph_format.space_after = Pt(4)

    add_figure_image(doc, charts["boxplot"], width_in=6.80)
    add_caption(doc, "Figure 9:", "Side-by-side box plots of (A) daily dengue deaths across 25 days and (B) 64-Zilla totals highlighting Dhaka as an extreme outlier.")
    add_interpretation_box(
        doc,
        "Interpretation of Table 4 & Figure 9 (Descriptive Statistics & Box Plots):",
        [
            ("Right-Skewed Daily Mortality: ", "National daily deaths average 4.28/day (s = 2.25) with Median = 3.00 and Mode = 3 (7 days). Because Mean > Median, the daily distribution is positively skewed, pulled upward by four peak days with 8 deaths."),
            ("Daily Outlier Spikes: ", "Dhaka daily deaths (Median = 2, IQR = 2, upper fence = 6.0) show one statistical outlier day (7 deaths on Nov 10), while Outside-Dhaka daily deaths (Median = 2, IQR = 1, upper fence = 3.5) show high-burden spikes up to 5 deaths."),
            ("Extreme Spatial Inequality Across 64 Zillas: ", "Across all 64 districts, Q1 = 0, Median = 0, Mode = 0 (45 zero-death Zillas), and Q3 = 1.00 (IQR = 1.00, upper fence = 2.50), whereas Mean = 1.67 and SD = 7.65 (CV = 457.5%, Skewness = 7.30) — proving Dhaka (60 deaths) is an extraordinary spatial outlier."),
        ],
    )

    # =========================================================================
    # SECTION 5: PROBABILITY DISTRIBUTION MODELING
    # =========================================================================
    add_section_heading(doc, "5.", "Probability Distribution Modeling (Poisson, Exponential & Binomial)")

    add_body_para(
        doc,
        "Because daily dengue deaths represent discrete, relatively rare events occurring over fixed daily intervals, "
        "three complementary probability distributions are fitted directly to the November 1–25, 2026 dataset: "
        "(1) the Poisson distribution for daily death counts, (2) the Exponential distribution for waiting times between consecutive deaths, "
        "and (3) the Binomial distribution for binary mortality risk scenarios.",
    )

    # --- 5.1 Poisson Distribution ---
    add_subheading(doc, "5.1 Poisson Distribution (Daily Death Count Model)")
    add_body_para(
        doc,
        "Under the Poisson model P(X = k) = (e⁻λ · λᵏ) / k!, the rate parameter λ equals the empirical mean deaths per day. "
        "Crucially, the observed variance-to-mean ratios (VMR = s² / λ) are 1.18 (National), 1.15 (Dhaka), and 0.90 (Outside Dhaka) — "
        "all close to 1.0, confirming that the Poisson distribution is an appropriate statistical model for daily mortality counts.",
    )

    add_caption(doc, "Table 5:", "Poisson Distribution Results for Daily Dengue Deaths (Nov 1–25, 2026; 25 Active Days).", space_before=2, space_after=4)
    t_po = doc.add_table(rows=len(data["poisson_models"]) + 1, cols=7)
    t_po.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_po)
    set_row_repeat_header(t_po.rows[0])
    set_row_cant_split(t_po.rows[0])
    po_hdrs = ["Series", "Rate (λ/day)", "VMR (s²/λ)", "P(X = 0)", "P(X ≥ 1)", "P(X ≥ 5)", "P(X ≥ 8)"]
    po_aligns = [WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 6
    for ci, h in enumerate(po_hdrs):
        write_cell(t_po.cell(0, ci), h, size=8.2, bold=True, color=RGB_WHITE, align=po_aligns[ci], fill=HEX_NAVY)
    for idx, pm in enumerate(data["poisson_models"], start=1):
        row = t_po.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        vals = [pm["label"], f"{pm['lam']:.2f}", f"{pm['vmr']:.2f}", f"{pm['p0']:.4f}", f"{pm['p_ge1']:.4f}", f"{pm['p_ge5']:.4f}", f"{pm['p_ge8']:.4f}"]
        for ci, v in enumerate(vals):
            write_cell(row.cells[ci], v, size=8.2, bold=(ci == 0), color=RGB_DARK, align=po_aligns[ci], fill=bg)
    set_col_widths(t_po, [1.85, 0.85, 0.85, 0.85, 0.85, 0.86, 0.86])

    sp_po = doc.add_paragraph()
    sp_po.paragraph_format.space_after = Pt(4)

    add_figure_image(doc, charts["poisson"], width_in=6.70)
    add_caption(doc, "Figure 10:", "Observed relative frequency of national daily dengue deaths (25 days) overlaid with the theoretical Poisson(λ = 4.28) PMF.")
    add_interpretation_box(
        doc,
        "Interpretation of Table 5 & Figure 10 (Poisson Distribution):",
        [
            ("Near-Certain Daily Mortality Nationwide: ", "At λ = 4.28 deaths/day, the probability of a zero-death day nationwide is only P(X = 0) = 0.0138 (1.38%), meaning P(X ≥ 1) = 98.62% — matching the data where all 25 days recorded at least 1 death."),
            ("High Surge-Day Risk: ", "The Poisson model predicts a 42.57% probability of a surge day with 5 or more national deaths (P(X ≥ 5) = 0.4257), closely matching the observed 10 of 25 days (40.00%)."),
            ("Dhaka vs. Outside Dhaka: ", "Dhaka alone has a 90.93% daily probability of ≥1 death (λ = 2.40) vs. 84.74% outside Dhaka (λ = 1.88), reflecting Dhaka's higher daily mortality intensity."),
        ],
    )

    # --- 5.2 Exponential Distribution ---
    add_subheading(doc, "5.2 Exponential Distribution (Inter-Arrival Time Between Deaths)")
    add_body_para(
        doc,
        "As the continuous counterpart to the Poisson process, the waiting time T between consecutive dengue deaths follows an "
        "Exponential distribution with CDF P(T ≤ t) = 1 − e⁻λt and mean inter-arrival time μ = 1 / λ. Table 6 and Figure 11 compare "
        "inter-arrival probabilities nationwide, in Dhaka District, and across Dhaka South (DSCC) vs. Dhaka North (DNCC).",
    )

    add_caption(doc, "Table 6:", "Exponential Distribution Results for Inter-Arrival Time Between Consecutive Dengue Deaths.", space_before=2, space_after=4)
    t_ex = doc.add_table(rows=len(data["exp_models"]) + 1, cols=7)
    t_ex.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_ex)
    set_row_repeat_header(t_ex.rows[0])
    set_row_cant_split(t_ex.rows[0])
    ex_hdrs = ["Region / Zone", "Rate λ (/day)", "Mean μ (hrs)", "P(T < 1 hr)", "P(T < 6 hrs)", "P(T < 12 hrs)", "P(T < 1 day)"]
    ex_aligns = [WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 6
    for ci, h in enumerate(ex_hdrs):
        write_cell(t_ex.cell(0, ci), h, size=8.2, bold=True, color=RGB_WHITE, align=ex_aligns[ci], fill=HEX_NAVY)
    for idx, em in enumerate(data["exp_models"], start=1):
        row = t_ex.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        vals = [em["label"], f"{em['lam']:.2f}", f"{em['mu_hours']:.2f} h", f"{em['p_1h']:.4f}", f"{em['p_6h']:.4f}", f"{em['p_12h']:.4f}", f"{em['p_1d']:.4f}"]
        for ci, v in enumerate(vals):
            write_cell(row.cells[ci], v, size=8.2, bold=(ci == 0), color=RGB_DARK, align=ex_aligns[ci], fill=bg)
    set_col_widths(t_ex, [1.75, 0.88, 0.90, 0.86, 0.86, 0.86, 0.86])

    sp_ex = doc.add_paragraph()
    sp_ex.paragraph_format.space_after = Pt(4)

    add_figure_image(doc, charts["exponential"], width_in=6.70)
    add_caption(doc, "Figure 11:", "Exponential cumulative distribution curves P(T ≤ t) showing the probability of the next dengue death occurring within t hours.")
    add_interpretation_box(
        doc,
        "Interpretation of Table 6 & Figure 11 (Exponential Distribution):",
        [
            ("National Inter-Arrival Pace: ", "Nationwide (λ = 4.28/day), a dengue death occurs on average every 5.61 hours (μ = 0.234 days). There is a 65.70% chance of another death within 6 hours and a 98.62% chance within 24 hours."),
            ("Dhaka South vs. Dhaka North Contrast: ", "In Dhaka South (DSCC, λ = 1.76/day), the mean gap between deaths is 13.64 hours (82.80% chance within 1 day), nearly 2.75× faster than Dhaka North (DNCC, λ = 0.64/day, mean gap = 37.50 hours, 47.27% chance within 1 day)."),
        ],
    )

    # --- 5.3 Binomial Distribution ---
    add_subheading(doc, "5.3 Binomial Distribution (Binary Risk Scenarios)")
    add_body_para(
        doc,
        "Using empirical proportions from the November 2026 dataset as success probabilities p, the Binomial model "
        "P(X = k) = C(n, k) · pᵏ · (1 − p)ⁿ⁻ᵏ evaluates three practical epidemiological risk questions: "
        "(1) how many of 10 random dengue deaths occur in Dhaka (p = 60/107 = 0.5607), "
        "(2) how many of 10 randomly sampled districts report ≥1 death (p = 19/64 = 0.2969), and "
        "(3) how many days in a 7-day week experience ≥5 national deaths (p = 10/25 = 0.4000).",
    )

    add_caption(doc, "Table 7:", "Binomial Distribution Results Across Three Dengue Mortality Risk Scenarios.", space_before=2, space_after=4)
    t_bi = doc.add_table(rows=len(data["binom_models"]) + 1, cols=7)
    t_bi.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_bi)
    set_row_repeat_header(t_bi.rows[0])
    set_row_cant_split(t_bi.rows[0])
    bi_hdrs = ["Scenario (Event)", "Trials (n)", "Prob (p)", "E(X) = np", "Std Dev", "P(X ≥ 1)", "Tail P(X ≥ k)"]
    bi_aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER] + [WD_ALIGN_PARAGRAPH.RIGHT] * 5
    for ci, h in enumerate(bi_hdrs):
        write_cell(t_bi.cell(0, ci), h, size=8.2, bold=True, color=RGB_WHITE, align=bi_aligns[ci], fill=HEX_NAVY)
    for idx, bm in enumerate(data["binom_models"], start=1):
        row = t_bi.rows[idx]
        set_row_cant_split(row)
        bg = HEX_ZEBRA if idx % 2 == 0 else None
        vals = [
            f"{bm['title']}\n({bm['event_desc']})",
            str(bm["n"]),
            f"{bm['p']:.4f}",
            f"{bm['mean']:.2f}",
            f"{bm['sd']:.2f}",
            f"{bm['p_ge1']:.4f}",
            f"P(X≥{bm['k_thr']}) = {bm['p_ge_k']:.4f}",
        ]
        for ci, v in enumerate(vals):
            write_cell(row.cells[ci], v, size=8.0, bold=(ci == 0), color=RGB_DARK, align=bi_aligns[ci], fill=bg)
    set_col_widths(t_bi, [2.15, 0.65, 0.72, 0.78, 0.72, 0.80, 1.15])

    sp_bi = doc.add_paragraph()
    sp_bi.paragraph_format.space_after = Pt(4)

    add_figure_image(doc, charts["binomial"], width_in=6.85)
    add_caption(doc, "Figure 12:", "Binomial probability mass functions (PMFs) for Dhaka death concentration, district mortality spread, and weekly surge days.")
    add_interpretation_box(
        doc,
        "Interpretation of Table 7 & Figure 12 (Binomial Distribution):",
        [
            ("Dhaka Concentration Risk: ", "Among any n = 10 national dengue deaths (p = 0.5607), the expected count in Dhaka is 5.61 (SD = 1.57), with a 76.08% probability that at least 5 of the 10 deaths occur in Dhaka."),
            ("District-Level Spread: ", "Sampling n = 10 districts at random (p = 0.2969), on average 2.97 districts report fatalities, with a 97.05% chance that at least 1 sampled district has deaths and a 60.88% chance that 3 or more do."),
            ("Weekly Surge Planning: ", "Across a 7-day week (p = 0.4000 for ≥5 deaths/day), hospitals should expect 2.80 high-mortality surge days per week, with a 58.01% probability of facing 3 or more surge days."),
        ],
    )

    # =========================================================================
    # SECTION 6: SUMMARY & KEY FINDINGS
    # =========================================================================
    add_section_heading(doc, "6.", "Summary & Key Findings")
    add_interpretation_box(
        doc,
        "Overall Conclusions (November 1–25, 2026 Dengue Mortality Analysis):",
        [
            ("Severe Geographic Concentration: ", "Dhaka Division (64.49%) and Dhaka District alone (56.07%, 60/107 deaths) dominate national mortality, confirmed both visually (Figures 1–2, 6–9) and quantitatively as an extreme spatial outlier (Skewness = 7.30)."),
            ("Public Tertiary & South Dhaka Burden: ", "Within Dhaka, 95.00% of deaths occurred in Government Hospitals (57/60) and 73.33% occurred inside Dhaka South City Corporation (44/60, led by DMCH, Mugda MCH, and SSMC Mitford), underscoring urgent ICU/referral load on public South Dhaka hospitals."),
            ("Consistent Poisson–Exponential Dynamics: ", "National daily deaths average 4.28/day (VMR = 1.18), fitting a Poisson process with a 98.62% daily chance of ≥1 death and a mean Exponential inter-arrival time of 5.61 hours between fatalities."),
            ("Actionable Resource Planning: ", "Binomial surge modeling indicates an expected 2.80 high-mortality days (≥5 deaths) per week, supporting targeted surge staffing, platelet/fluid reserves, and referral triage at major DSCC public medical colleges."),
        ],
    )

    try:
        doc.save(OUT_DOCX)
        return OUT_DOCX
    except PermissionError:
        alt_docx = OUT_DOCX.replace(".docx", "_Updated.docx")
        doc.save(alt_docx)
        return alt_docx


def main():
    data = load_dataset()
    div_pie = make_division_only_pie(data["division_summary"], data["grand_total"])
    dist_bar = make_district_bar_chart(data["districts"], data["grand_total"])
    gb_bar, gb_pie = make_group_b_charts(data["group_b"], data["dhaka_total"])
    dhaka_ns_pie = make_dhaka_north_south_pie(data["dhaka_zones"], data["dhaka_total"])
    hist, poly, ogive = make_quantitative_charts(data["quant_rows"], data["grand_total"])
    boxplot = make_boxplot_chart(data)
    poisson_ch = make_poisson_chart(data)
    exp_ch = make_exponential_chart(data)
    binom_ch = make_binomial_chart(data)

    charts = {
        "div_pie": div_pie,
        "dist_bar": dist_bar,
        "gb_bar": gb_bar,
        "gb_pie": gb_pie,
        "dhaka_ns_pie": dhaka_ns_pie,
        "hist": hist,
        "poly": poly,
        "ogive": ogive,
        "boxplot": boxplot,
        "poisson": poisson_ch,
        "exponential": exp_ch,
        "binomial": binom_ch,
    }
    out_docx = build_document(data, charts)
    print("Generated report:", out_docx)
    print("Charts saved in :", CHART_DIR)
    print("Group B summary :", data["group_b"])
    print("Quant rows      :", [(q["label"], q["count_zilla"], q["freq"], round(q["pct_rf"], 2), q["cum_freq"]) for q in data["quant_rows"]])


if __name__ == "__main__":
    main()
