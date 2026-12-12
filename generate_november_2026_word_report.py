"""
Generate STA102 Word Report for November 2026 Dengue Mortality Data ONLY.
Creates:
  1. Frequency Table 1: Dhaka District Hospitals (all 77 entries exactly as in Excel)
  2. Frequency Table 2: All 64 Districts of Bangladesh (grouped by 8 divisions)
  3. 8 Division-Wise Pie Charts (with Dhaka explicitly broken down into Dhaka South & Dhaka North)
  4. District-Wise Bar Charts (Ranked Affected Districts + Complete 64-District Overview)

Input : Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx (Nov 1-25, 2026)
Output: Dengue_November_2026_Frequency_Tables_and_Charts.docx
"""

import os
import math
import textwrap
import openpyxl
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.lines import Line2D

from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = r"d:\STA102 PROJECT_S"
EXCEL_PATH = os.path.join(BASE_DIR, "Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx")
CHART_DIR = r"C:\Users\User\.gemini\antigravity\brain\9a4f1749-b4a5-4d42-9288-8f6662262652\scratch\charts"
OUT_DOCX = os.path.join(BASE_DIR, "Dengue_November_2026_Frequency_Tables_and_Charts.docx")

os.makedirs(CHART_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# Verified Dhaka City Corporation Zone Mapping (DSCC / DNCC / Outside CC)
# Matches exact Excel Hospital Name strings in rows 3..79
# ---------------------------------------------------------------------------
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
    "Combined Military Hospital (CMH), Savar": "Outside CC (Savar)",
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
    "Enam Medical College Hospital": "Outside CC (Savar)",
    "AMZ Hospital": "Dhaka North (DNCC)",
    "Life and Care Hospital": "Dhaka South (DSCC)",
    "Farabi General Hospital": "Dhaka South (DSCC)",
    "Japan Bangladesh Friendship Hospital": "Dhaka South (DSCC)",
    "EXIM Bank Hospital": "Dhaka North (DNCC)",
    "Al-Manar Hospital": "Dhaka North (DNCC)",
    "Dhaka Healthcare Hospital": "Dhaka North (DNCC)",
    "Metropolitan Medical Center Limited": "Dhaka North (DNCC)",
    "Bashundhara Ad-din Medical College": "Outside CC (Keraniganj)",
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
    "Except Dhaka Mohanagar": "Outside CC (Dhaka Dist.)",
}


# ---------------------------------------------------------------------------
# 1. Load and Validate November 2026 Data Directly from Excel
# ---------------------------------------------------------------------------
def load_november_data():
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    ws = wb.active

    # Columns 5..29 correspond to 2026-11-01 .. 2026-11-25
    day_cols = list(range(5, 30))

    # Dhaka Hospitals (Rows 3..79 -> 76 named hospitals + Except Dhaka Mohanagar)
    dhaka_rows = []
    for idx, r in enumerate(range(3, 80), start=1):
        hosp_name = str(ws.cell(r, 4).value or "").strip()
        deaths = sum(int(ws.cell(r, c).value or 0) for c in day_cols)
        sector = "Govt / Auto." if r <= 20 else ("Private" if r <= 78 else "Outside City")
        zone = DHAKA_HOSPITAL_ZONE[hosp_name]
        dhaka_rows.append({
            "sl": idx,
            "excel_row": r,
            "hospital": hosp_name,
            "sector": sector,
            "zone": zone,
            "deaths": deaths,
        })

    # Verify Dhaka subtotals
    dhaka_total = sum(x["deaths"] for x in dhaka_rows)
    dscc_total = sum(x["deaths"] for x in dhaka_rows if x["zone"] == "Dhaka South (DSCC)")
    dncc_total = sum(x["deaths"] for x in dhaka_rows if x["zone"] == "Dhaka North (DNCC)")
    outside_cc_dhaka = sum(x["deaths"] for x in dhaka_rows if x["zone"].startswith("Outside CC"))
    assert dhaka_total == 60, f"Expected 60 Dhaka deaths, got {dhaka_total}"
    assert dscc_total == 44, f"Expected 44 DSCC deaths, got {dscc_total}"
    assert dncc_total == 16, f"Expected 16 DNCC deaths, got {dncc_total}"
    assert outside_cc_dhaka == 0, f"Expected 0 outside-CC Dhaka district deaths, got {outside_cc_dhaka}"

    # All 64 Districts grouped by 8 Divisions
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
            # Sl 1 = Dhaka (aggregated across rows 3..79)
            rec_dhaka = {
                "sl": 1,
                "division": "Dhaka",
                "district": "Dhaka",
                "note": "76 Metropolitan Hospitals + Except Dhaka Mohanagar",
                "deaths": dhaka_total,
                "dscc": dscc_total,
                "dncc": dncc_total,
            }
            districts.append(rec_dhaka)
            div_districts.append(rec_dhaka)
            # Remaining 12 districts in Dhaka Division (rows 80..91)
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
    assert len(districts) == 64, f"Expected 64 districts, got {len(districts)}"
    assert grand_total == 107, f"Expected 107 grand total deaths, got {grand_total}"

    return dhaka_rows, districts, divisions, {
        "grand_total": grand_total,
        "dhaka_total": dhaka_total,
        "dscc_total": dscc_total,
        "dncc_total": dncc_total,
        "dhaka_div_total": sum(d["deaths"] for d in divisions["Dhaka"]),
    }


# ---------------------------------------------------------------------------
# 2. Chart Generation (Matplotlib, 300 DPI, Publication Grade)
# ---------------------------------------------------------------------------
plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

NAVY = "#1B365D"
STEEL = "#2E75B6"
SLATE = "#4A5568"
MUTED = "#718096"

DIV_COLORS = {
    "Dhaka": "#1B365D",
    "Mymensingh": "#2E86AB",
    "Chattogram": "#D95F02",
    "Khulna": "#1B9E77",
    "Rajshahi": "#7570B3",
    "Rangpur": "#E7298A",
    "Barishal": "#66A61E",
    "Sylhet": "#B8860B",
}

PIE_PALETTES = {
    "Dhaka": ["#1B365D", "#3B82C4", "#E67E22", "#16A085", "#9B59B6"],
    "Mymensingh": ["#2E86AB"],
    "Chattogram": ["#D95F02", "#F4A261"],
    "Khulna": ["#1B9E77", "#2E75B6", "#E67E22", "#8E44AD", "#C0392B", "#D4AC0D"],
    "Rajshahi": ["#5C549B", "#2E86AB", "#E67E22"],
    "Rangpur": ["#C2185B"],
    "Barishal": ["#2E7D32"],
    "Sylhet": ["#B8860B"],
}


def make_division_pie_charts(divisions, dhaka_rows, totals):
    """Create 8 crisp, publication-grade pie charts (one per division)."""
    chart_paths = []
    div_order = ["Dhaka", "Mymensingh", "Chattogram", "Khulna", "Rajshahi", "Rangpur", "Barishal", "Sylhet"]
    grand_total = totals["grand_total"]

    for idx, div_name in enumerate(div_order, start=1):
        div_dists = divisions[div_name]
        div_total = sum(d["deaths"] for d in div_dists)
        nat_share = (div_total / grand_total) * 100.0

        # Prepare slices & zero-death list
        if div_name == "Dhaka":
            entries = [
                ("Dhaka South (DSCC)", totals["dscc_total"]),
                ("Dhaka North (DNCC)", totals["dncc_total"]),
            ]
            for d in div_dists[1:]:  # skip Sl. 1 Dhaka (already split into DSCC & DNCC)
                entries.append((d["district"], d["deaths"]))
        else:
            entries = [(d["district"], d["deaths"]) for d in div_dists]

        nonzero = [(lbl, cnt) for lbl, cnt in entries if cnt > 0]
        zeros = [lbl for lbl, cnt in entries if cnt == 0]
        # Sort nonzero descending for clean clockwise presentation
        nonzero.sort(key=lambda x: (-x[1], x[0]))

        labels = [x[0] for x in nonzero]
        values = [x[1] for x in nonzero]
        colors = PIE_PALETTES[div_name][:len(values)]

        is_dhaka = (div_name == "Dhaka")
        fig_w = 8.4 if is_dhaka else 7.8
        fig_h = 4.65 if is_dhaka else 3.75
        fig = plt.figure(figsize=(fig_w, fig_h), dpi=300, facecolor="white")

        # Title block
        fig.text(
            0.03, 0.94 if is_dhaka else 0.93,
            f"Pie Chart {idx} of 8: {div_name} Division — Dengue Deaths (n = {div_total})",
            fontsize=12.5 if is_dhaka else 11.5, fontweight="bold", color=NAVY, ha="left", va="top"
        )
        subtitle_txt = (
            f"National Share: {nat_share:.2f}% ({div_total}/{grand_total})  |  "
            f"Dhaka City Split into Dhaka South (DSCC) & Dhaka North (DNCC)  |  Nov 1–25, 2026"
            if is_dhaka else
            f"National Share: {nat_share:.2f}% ({div_total}/{grand_total})  |  "
            f"Affected Districts: {len(nonzero)} of {len(entries)}  |  Nov 1–25, 2026"
        )
        fig.text(
            0.03, 0.875 if is_dhaka else 0.855,
            subtitle_txt,
            fontsize=8.6, color=MUTED, ha="left", va="top"
        )
        # Subtle top accent divider line
        fig.add_artist(Line2D([0.03, 0.97], [0.835 if is_dhaka else 0.805, 0.835 if is_dhaka else 0.805],
                              color="#D9E1F2", linewidth=1.2, transform=fig.transFigure))

        # Pie Axes (left side) and Legend Panel (right side)
        ax_pie = fig.add_axes([0.02, 0.14 if is_dhaka else 0.08, 0.50, 0.67 if is_dhaka else 0.70])
        ax_pie.set_aspect("equal")

        if len(values) == 1:
            # Single-district 100% division pie chart
            wedges, _ = ax_pie.pie(
                [1],
                colors=[colors[0]],
                startangle=90,
                radius=0.88,
                wedgeprops=dict(edgecolor="white", linewidth=2.5),
            )
            ax_pie.text(
                0, 0,
                f"{labels[0]}\n{values[0]} {'death' if values[0] == 1 else 'deaths'}\n(100.0%)",
                ha="center", va="center", fontsize=11.0, fontweight="bold", color="white",
                linespacing=1.35
            )
            ax_pie.set_xlim(-1.20, 1.20)
            ax_pie.set_ylim(-1.15, 1.15)
        else:
            start_angle = 135 if div_name == "Dhaka" else (112 if div_name == "Chattogram" else 90)
            pie_radius = 0.80 if div_name in ("Dhaka", "Chattogram") else 0.86
            wedges, _ = ax_pie.pie(
                values,
                colors=colors,
                startangle=start_angle,
                counterclock=False,
                radius=pie_radius,
                wedgeprops=dict(edgecolor="white", linewidth=1.8),
            )
            if div_name in ("Dhaka", "Chattogram"):
                # Extra room on left side so outside callouts never clip
                ax_pie.set_xlim(-1.82, 1.12)
                ax_pie.set_ylim(-1.05, 1.15)
            else:
                ax_pie.set_xlim(-1.25, 1.25)
                ax_pie.set_ylim(-1.12, 1.12)

            # Place large slice labels inside; small slices (< 10.5%) outside with non-overlapping callouts
            outside_items = []
            for w, lbl, val in zip(wedges, labels, values):
                pct = (val / div_total) * 100.0
                ang_deg = 0.5 * (w.theta1 + w.theta2)
                ang_rad = math.radians(ang_deg)
                x = math.cos(ang_rad)
                y = math.sin(ang_rad)
                if pct >= 10.5:
                    if div_name == "Khulna" and pct < 20:
                        r_text = 0.62 * pie_radius / 0.86
                        txt = f"{val}\n{pct:.1f}%"
                        fsize = 7.6
                    else:
                        r_text = (0.54 if pct < 50 else 0.42) * pie_radius / 0.86
                        short_lbl = lbl.replace(" (DSCC)", "\n(DSCC)").replace(" (DNCC)", "\n(DNCC)")
                        txt = f"{short_lbl}\n{val} ({pct:.1f}%)" if (div_name == "Dhaka" or len(values) <= 3) else f"{lbl}\n{val} ({pct:.1f}%)"
                        fsize = 8.4 if div_name == "Dhaka" else (8.6 if len(values) <= 3 else 7.8)
                    ax_pie.text(
                        r_text * x, r_text * y, txt,
                        ha="center", va="center", fontsize=fsize, fontweight="bold",
                        color="white", linespacing=1.18
                    )
                else:
                    outside_items.append((w, lbl, val, pct, ang_rad, x, y))

            # Anti-collision vertical spacing for outside callouts on same side
            if outside_items:
                for side in (-1, 1):
                    side_items = [it for it in outside_items if (1 if it[5] >= 0 else -1) == side]
                    side_items.sort(key=lambda it: it[6])  # sort by y ascending
                    placed_y = []
                    for (w, lbl, val, pct, ang_rad, x, y) in side_items:
                        tx = 0.96 * side
                        ty = 0.96 * y
                        for py in placed_y:
                            if abs(ty - py) < 0.25:
                                ty = py + 0.25
                        placed_y.append(ty)
                        ha = "left" if side > 0 else "right"
                        ax_pie.annotate(
                            f"{lbl}: {val} ({pct:.1f}%)",
                            xy=(pie_radius * 0.98 * x, pie_radius * 0.98 * y),
                            xytext=(tx, ty),
                            ha=ha, va="center",
                            fontsize=8.0, fontweight="bold", color=NAVY,
                            arrowprops=dict(arrowstyle="-", color="#64748B", lw=1.0,
                                            connectionstyle=f"angle,angleA=0,angleB={math.degrees(ang_rad):.1f}")
                        )

        ax_pie.axis("off")

        # Right-side Structured Legend & District Breakdown Card
        ax_leg = fig.add_axes([0.53, 0.14 if is_dhaka else 0.08, 0.44, 0.67 if is_dhaka else 0.70])
        ax_leg.set_xlim(0, 1)
        ax_leg.set_ylim(0, 1)
        ax_leg.axis("off")

        # Header of breakdown table inside chart (explicitly in transAxes!)
        y_pos = 0.97
        ax_leg.text(0.02, y_pos, "District / Zone Breakdown", fontsize=9.0, fontweight="bold", color=NAVY, va="top", transform=ax_leg.transAxes)
        ax_leg.text(0.75, y_pos, "Deaths", fontsize=8.5, fontweight="bold", color=NAVY, va="top", ha="right", transform=ax_leg.transAxes)
        ax_leg.text(0.98, y_pos, "Share", fontsize=8.5, fontweight="bold", color=NAVY, va="top", ha="right", transform=ax_leg.transAxes)
        y_pos -= 0.072
        ax_leg.plot([0.01, 0.99], [y_pos, y_pos], color=NAVY, lw=1.1, transform=ax_leg.transAxes)
        y_pos -= 0.052

        row_step = 0.098 if len(nonzero) <= 5 else 0.085
        for (lbl, val), col in zip(zip(labels, values), colors):
            pct = (val / div_total) * 100.0
            rect = mpatches.FancyBboxPatch(
                (0.02, y_pos - 0.028), 0.040, 0.050,
                boxstyle="round,pad=0.004", facecolor=col, edgecolor="none",
                transform=ax_leg.transAxes
            )
            ax_leg.add_patch(rect)
            ax_leg.text(0.088, y_pos - 0.003, lbl, fontsize=8.5, fontweight="bold", color="#1A202C", va="center", transform=ax_leg.transAxes)
            ax_leg.text(0.75, y_pos - 0.003, f"{val}", fontsize=8.5, fontweight="bold", color="#1A202C", va="center", ha="right", transform=ax_leg.transAxes)
            ax_leg.text(0.98, y_pos - 0.003, f"{pct:.2f}%", fontsize=8.4, color=SLATE, va="center", ha="right", transform=ax_leg.transAxes)
            y_pos -= row_step

        # Total line in legend
        ax_leg.plot([0.01, 0.99], [y_pos + 0.025, y_pos + 0.025], color="#CBD5E0", lw=1.0, transform=ax_leg.transAxes)
        ax_leg.text(0.02, y_pos - 0.020, f"{div_name} Division Total", fontsize=8.7, fontweight="bold", color=NAVY, va="center", transform=ax_leg.transAxes)
        ax_leg.text(0.75, y_pos - 0.020, f"{div_total}", fontsize=8.7, fontweight="bold", color=NAVY, va="center", ha="right", transform=ax_leg.transAxes)
        ax_leg.text(0.98, y_pos - 0.020, "100.00%", fontsize=8.5, fontweight="bold", color=NAVY, va="center", ha="right", transform=ax_leg.transAxes)
        y_pos -= 0.095

        # Zero-death districts note neatly wrapped inside right panel
        if zeros:
            zero_wrapped = textwrap.fill(", ".join(zeros), width=46)
            ax_leg.text(
                0.02, y_pos,
                f"Zero-mortality districts ({len(zeros)}, 0 deaths / 0.0%):",
                fontsize=7.8, fontweight="bold", color=MUTED, va="top", transform=ax_leg.transAxes
            )
            ax_leg.text(
                0.02, y_pos - 0.072,
                zero_wrapped,
                fontsize=7.5, color="#475569", va="top", linespacing=1.35,
                transform=ax_leg.transAxes,
                bbox=dict(boxstyle="round,pad=0.4", facecolor="#F8FAFC", edgecolor="#CBD5E1", lw=0.7)
            )

        # Extra Dhaka South vs North Hospital Detail Strip at bottom of Pie Chart 1
        if is_dhaka:
            dscc_hosp_str = "Dhaka South (DSCC = 44): DMCH (21), Mugda MCH (10), SSMC Mitford (9), Asgar Ali (2), BSMMU (1), Popular MCH (1)"
            dncc_hosp_str = "Dhaka North (DNCC = 16): Kurmitola General (13), Shaheed Suhrawardy MCH (2), Bangladesh Shishu Hospital (1)"
            fig.text(
                0.03, 0.085,
                dscc_hosp_str + "\n" + dncc_hosp_str,
                fontsize=7.7, color=SLATE, ha="left", va="top", linespacing=1.45,
                bbox=dict(boxstyle="round,pad=0.4", facecolor="#F2F6FC", edgecolor="#BDD7EE", lw=0.8)
            )

        out_path = os.path.join(CHART_DIR, f"pie_{idx:02d}_{div_name.lower()}.png")
        fig.savefig(out_path, dpi=300, facecolor="white")
        plt.close(fig)
        chart_paths.append((idx, div_name, div_total, nat_share, out_path))

    return chart_paths


def make_district_bar_charts(districts, totals):
    """Create:
    1) Primary ranked vertical bar chart of the 19 mortality-reporting districts
       using Percentage Relative Frequency (%rf = (f / n) * 100, n = 107),
       with Dhaka stacked into DSCC (41.12%) + DNCC (14.95%) = 56.07%,
       compact y-scale (0%-60%), and a clean zoomed inset for the 18 outside-Dhaka districts.
    2) Complete 64-district 2-panel horizontal bar chart using %rf.
    """
    grand_total = totals["grand_total"]

    # --- Chart A: Primary Ranked Bar Chart (19 Affected Districts, %rf) ---
    active = [d for d in districts if d["deaths"] > 0]
    zeros = [d["district"] for d in districts if d["deaths"] == 0]
    active.sort(key=lambda d: (-d["deaths"], d["sl"]))

    fig, ax = plt.subplots(figsize=(10.2, 5.15), dpi=300, facecolor="white")
    fig.subplots_adjust(left=0.078, right=0.980, top=0.835, bottom=0.31)

    x_pos = np.arange(len(active))
    names = [d["district"] for d in active]

    # Plot bars using Percentage Relative Frequency (%rf)
    for i, d in enumerate(active):
        if d["district"] == "Dhaka":
            p_dscc = (d["dscc"] / grand_total) * 100.0
            p_dncc = (d["dncc"] / grand_total) * 100.0
            p_tot = (d["deaths"] / grand_total) * 100.0
            ax.bar(i, p_dscc, width=0.76, color="#1B365D", edgecolor="white", linewidth=0.8, zorder=3)
            ax.bar(i, p_dncc, bottom=p_dscc, width=0.76, color="#4A90D9", edgecolor="white", linewidth=0.8, zorder=3)
            ax.text(i, p_dscc / 2.0, f"DSCC\n{p_dscc:.2f}%", ha="center", va="center",
                    fontsize=5.3, fontweight="bold", color="white", zorder=4)
            ax.text(i, p_dscc + p_dncc / 2.0, f"DNCC\n{p_dncc:.2f}%", ha="center", va="center",
                    fontsize=5.2, fontweight="bold", color="white", zorder=4)
            ax.text(i, p_tot + 1.0, f"{p_tot:.2f}%", ha="center", va="bottom",
                    fontsize=7.6, fontweight="bold", color=NAVY)
        else:
            p_val = (d["deaths"] / grand_total) * 100.0
            col = DIV_COLORS[d["division"]]
            ax.bar(i, p_val, width=0.70, color=col, edgecolor="white", linewidth=0.7, zorder=3)
            ax.text(i, p_val + 0.85, f"{p_val:.2f}%", ha="center", va="bottom",
                    fontsize=6.1, fontweight="bold", color="#1A202C")

    ax.set_xticks(x_pos)
    ax.set_xticklabels(names, rotation=42, ha="right", fontsize=8.4, fontweight="bold", color="#1A202C")
    ax.set_ylabel("Percentage Relative Frequency (%rf)", fontsize=9.2, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 62)
    ax.set_yticks([0, 10, 20, 30, 40, 50, 60])
    ax.set_yticklabels(["0%", "10%", "20%", "30%", "40%", "50%", "60%"], fontsize=8.4, color=SLATE)
    ax.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#94A3B8")
    ax.spines["bottom"].set_color("#94A3B8")

    # Compact 3-column Division legend along top right
    legend_handles = [
        mpatches.Patch(color="#1B365D", label="Dhaka South / Dhaka Div."),
        mpatches.Patch(color="#4A90D9", label="Dhaka North (DNCC)"),
        mpatches.Patch(color=DIV_COLORS["Chattogram"], label="Chattogram"),
        mpatches.Patch(color=DIV_COLORS["Mymensingh"], label="Mymensingh"),
        mpatches.Patch(color=DIV_COLORS["Khulna"], label="Khulna"),
        mpatches.Patch(color=DIV_COLORS["Barishal"], label="Barishal"),
        mpatches.Patch(color=DIV_COLORS["Rajshahi"], label="Rajshahi"),
        mpatches.Patch(color=DIV_COLORS["Rangpur"], label="Rangpur"),
        mpatches.Patch(color=DIV_COLORS["Sylhet"], label="Sylhet"),
    ]
    ax.legend(
        handles=legend_handles, loc="upper right", bbox_to_anchor=(1.0, 1.03),
        ncol=3, frameon=True, facecolor="#F8FAFC", edgecolor="#CBD5E0",
        fontsize=6.8, handlelength=1.2, columnspacing=1.0
    )

    # Clean Zoomed Inset for Outside-Dhaka Districts (0% to 11.5%) clearly above all main bars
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
    ax_in.set_title("Zoomed View: Outside-Dhaka Districts (18 Districts, 0%–11%)",
                    fontsize=7.0, fontweight="bold", color=NAVY, pad=3, loc="left")
    for sp in ("top", "right"):
        ax_in.spines[sp].set_color("#E2E8F0")
        ax_in.spines[sp].set_linewidth(0.6)
    for sp in ("left", "bottom"):
        ax_in.spines[sp].set_color("#94A3B8")
        ax_in.spines[sp].set_linewidth(0.75)

    # Title & subtitle
    fig.text(
        0.03, 0.96,
        "Bar Chart: District-Wise Percentage Relative Frequency (%rf) of Dengue Deaths (Nov 2026)",
        fontsize=12.0, fontweight="bold", color=NAVY, ha="left", va="top"
    )
    fig.text(
        0.03, 0.902,
        f"19 Mortality-Reporting Districts Ranked by %rf = (f / n) × 100%  (n = {grand_total} Total Deaths, Nov 1–25, 2026; Remaining 45 Districts: 0.00%)",
        fontsize=8.1, color=MUTED, ha="left", va="top"
    )

    # Footnote listing the 45 zero-death districts cleanly wrapped
    zero_note = textwrap.fill(
        "Note: Sum of all 64 district %rf = 100.00% (n = 107). The remaining 45 districts recorded 0.00% (0 deaths): "
        + ", ".join(zeros) + ".",
        width=150
    )
    fig.text(
        0.03, 0.125,
        zero_note,
        fontsize=6.7, color="#475569", ha="left", va="top", linespacing=1.35
    )

    bar_ranked_path = os.path.join(CHART_DIR, "bar_districts_ranked.png")
    fig.savefig(bar_ranked_path, dpi=300, facecolor="white")
    plt.close(fig)

    # --- Chart B: Complete 64-District Horizontal Bar Chart (2-Panel, %rf) ---
    fig2, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 8.6), dpi=300, facecolor="white")
    fig2.subplots_adjust(left=0.165, right=0.968, top=0.895, bottom=0.06, wspace=0.50)

    fig2.text(
        0.025, 0.968,
        "Complete 64-District Percentage Relative Frequency (%rf) Overview (by Division)",
        fontsize=11.8, fontweight="bold", color=NAVY, ha="left", va="top"
    )
    fig2.text(
        0.025, 0.935,
        "All 64 Administrative Districts of Bangladesh (Nov 1–25, 2026; n = 107; Dhaka Split: DSCC = 41.12% + DNCC = 14.95% = 56.07%)",
        fontsize=8.0, color=MUTED, ha="left", va="top"
    )

    halves = [
        (ax1, districts[:32], "Districts 01–32 (Dhaka to Khulna*)"),
        (ax2, districts[32:], "Districts 33–64 (Khulna* to Sylhet)"),
    ]

    for ax_p, subset, sub_title in halves:
        y_pos = np.arange(len(subset))
        for i, d in enumerate(subset):
            val = d["deaths"]
            p_val = (val / grand_total) * 100.0
            col = DIV_COLORS[d["division"]]
            if d["district"] == "Dhaka":
                p_s = (d["dscc"] / grand_total) * 100.0
                p_n = (d["dncc"] / grand_total) * 100.0
                ax_p.barh(i, p_s, height=0.72, color="#1B365D", edgecolor="white", lw=0.5, zorder=3)
                ax_p.barh(i, p_n, left=p_s, height=0.72, color="#4A90D9", edgecolor="white", lw=0.5, zorder=3)
                ax_p.text(p_val + 1.2, i, f"{p_val:.2f}% (S:{p_s:.1f}%, N:{p_n:.1f}%)",
                          va="center", ha="left", fontsize=6.1, fontweight="bold", color=NAVY)
            elif val > 0:
                ax_p.barh(i, p_val, height=0.72, color=col, edgecolor="white", lw=0.5, zorder=3)
                pad_x = 0.9 if ax_p is ax1 else 0.18
                ax_p.text(p_val + pad_x, i, f"{p_val:.2f}%", va="center", ha="left",
                          fontsize=6.7, fontweight="bold", color="#1A202C")
            else:
                stub = 0.15 if ax_p is ax1 else 0.04
                pad_x = 0.8 if ax_p is ax1 else 0.18
                ax_p.barh(i, stub, height=0.45, color="#E2E8F0", edgecolor="none", zorder=2)
                ax_p.text(pad_x, i, "0.00%", va="center", ha="left", fontsize=6.0, color="#A0AEC0")

        for i in range(1, len(subset)):
            if subset[i]["division"] != subset[i - 1]["division"]:
                ax_p.axhline(i - 0.5, color="#CBD5E0", linestyle="-", lw=0.8, zorder=1)

        ylabels = [f"{d['sl']:02d}. {d['district']} ({d['division'][:3]})" for d in subset]
        ax_p.set_yticks(y_pos)
        ax_p.set_yticklabels(ylabels, fontsize=7.0, color="#1A202C")
        for tick_lbl, d in zip(ax_p.get_yticklabels(), subset):
            if d["deaths"] > 0:
                tick_lbl.set_fontweight("bold")
                tick_lbl.set_color(NAVY)

        ax_p.invert_yaxis()
        max_x = 96 if ax_p is ax1 else 7.2
        ax_p.set_xlim(0, max_x)
        ax_p.xaxis.grid(True, linestyle="--", alpha=0.4, color="#94A3B8", zorder=0)
        ax_p.set_axisbelow(True)
        ax_p.spines["top"].set_visible(False)
        ax_p.spines["right"].set_visible(False)
        ax_p.set_title(sub_title, fontsize=8.4, fontweight="bold", color=STEEL, pad=6, loc="left")
        ax_p.set_xlabel("Percentage Relative Frequency (%rf)", fontsize=8.0, fontweight="bold", color=SLATE)
        ax_p.tick_params(axis="x", labelsize=7.3, colors=SLATE)

    bar_all64_path = os.path.join(CHART_DIR, "bar_districts_all64.png")
    fig2.savefig(bar_all64_path, dpi=300, facecolor="white")
    plt.close(fig2)

    # --- Chart C: Log-Frequency Bar Chart (log10(f + 1)) for 19 Affected Districts ---
    fig3, ax3 = plt.subplots(figsize=(10.2, 5.15), dpi=300, facecolor="white")
    fig3.subplots_adjust(left=0.118, right=0.980, top=0.835, bottom=0.31)

    x_pos3 = np.arange(len(active))
    for i, d in enumerate(active):
        f_val = d["deaths"]
        log_val = math.log10(f_val + 1)
        col = "#1B365D" if d["district"] == "Dhaka" else DIV_COLORS[d["division"]]
        bar_w = 0.75 if d["district"] == "Dhaka" else 0.70
        ax3.bar(i, log_val, width=bar_w, color=col, edgecolor="white", linewidth=0.8, zorder=3)

        if d["district"] == "Dhaka":
            ax3.text(
                i, log_val * 0.50,
                "DSCC\n44\n───\nDNCC\n16",
                ha="center", va="center", fontsize=5.3, fontweight="bold", color="white",
                linespacing=1.18, zorder=4
            )
            ax3.text(
                i, log_val + 0.035,
                f"{log_val:.2f}\n(f=60)",
                ha="center", va="bottom", fontsize=7.0, fontweight="bold", color=NAVY, linespacing=1.12
            )
        else:
            ax3.text(
                i, log_val + 0.032,
                f"{log_val:.2f}\n(f={f_val})",
                ha="center", va="bottom", fontsize=6.1, fontweight="bold", color="#1A202C", linespacing=1.10
            )

    ax3.set_xticks(x_pos3)
    ax3.set_xticklabels(names, rotation=42, ha="right", fontsize=8.4, fontweight="bold", color="#1A202C")
    ax3.set_ylabel("Log Frequency  [ log₁₀(f + 1) ]", fontsize=9.2, fontweight="bold", color=NAVY)
    ax3.set_ylim(0, 2.15)
    ax3.set_yticks([0.0, 0.301, 0.602, 1.0, 1.301, 1.602, 2.0])
    ax3.set_yticklabels(["0.00 (f=0)", "0.30 (f=1)", "0.60 (f=3)", "1.00 (f=9)", "1.30 (f=19)", "1.60 (f=39)", "2.00 (f=99)"],
                        fontsize=7.3, color=SLATE)
    ax3.yaxis.grid(True, linestyle="--", alpha=0.45, color="#94A3B8", zorder=0)
    ax3.set_axisbelow(True)
    ax3.spines["top"].set_visible(False)
    ax3.spines["right"].set_visible(False)
    ax3.spines["left"].set_color("#94A3B8")
    ax3.spines["bottom"].set_color("#94A3B8")

    # Right-side legend (8 divisions — no separate DNCC stacked color on log scale)
    log_legend_handles = [
        mpatches.Patch(color="#1B365D", label="Dhaka Division (incl. DSCC & DNCC)"),
        mpatches.Patch(color=DIV_COLORS["Chattogram"], label="Chattogram Division"),
        mpatches.Patch(color=DIV_COLORS["Mymensingh"], label="Mymensingh Division"),
        mpatches.Patch(color=DIV_COLORS["Khulna"], label="Khulna Division"),
        mpatches.Patch(color=DIV_COLORS["Barishal"], label="Barishal Division"),
        mpatches.Patch(color=DIV_COLORS["Rajshahi"], label="Rajshahi Division"),
        mpatches.Patch(color=DIV_COLORS["Rangpur"], label="Rangpur Division"),
        mpatches.Patch(color=DIV_COLORS["Sylhet"], label="Sylhet Division"),
    ]
    ax3.legend(
        handles=log_legend_handles, loc="upper right", bbox_to_anchor=(1.0, 1.01),
        ncol=2, frameon=True, facecolor="#F8FAFC", edgecolor="#CBD5E0",
        fontsize=7.3, title="Administrative Division", title_fontsize=7.8
    )

    fig3.text(
        0.03, 0.96,
        "Bar Chart: District-Wise Log Frequency [log₁₀(f + 1)] of Dengue Deaths (Nov 2026)",
        fontsize=12.0, fontweight="bold", color=NAVY, ha="left", va="top"
    )
    fig3.text(
        0.03, 0.902,
        f"Log-Transformed Mortality Across 19 Affected Districts (n = {grand_total} Deaths, Nov 1–25, 2026; Remaining 45 Districts: f = 0, log₁₀(1) = 0.00)",
        fontsize=8.1, color=MUTED, ha="left", va="top"
    )

    log_note = textwrap.fill(
        "Note: log₁₀(f + 1) transformation is applied so extreme skewness (Dhaka f = 60 vs. 12 districts with f = 1) is compressed cleanly while preserving visibility of f = 1 bars (log₁₀(2) = 0.30) and mapping zero-death districts (45 districts) to 0.00.",
        width=148
    )
    fig3.text(
        0.03, 0.125,
        log_note,
        fontsize=6.8, color="#475569", ha="left", va="top", linespacing=1.35
    )

    bar_log_path = os.path.join(CHART_DIR, "bar_districts_log_freq.png")
    fig3.savefig(bar_log_path, dpi=300, facecolor="white")
    plt.close(fig3)

    return bar_ranked_path, bar_log_path, bar_all64_path


# ---------------------------------------------------------------------------
# 3. Word Document Styling Helpers (python-docx + OOXML)
# ---------------------------------------------------------------------------
HEX_NAVY = "1B365D"
HEX_BLUE = "2E75B6"
HEX_SUBHDR = "41719C"
HEX_ACCENT = "D9E1F2"
HEX_ZEBRA = "F5F8FC"
HEX_ACTIVE = "E8F2FC"
HEX_TOTAL = "BDD7EE"
HEX_CARD = "F8FAFC"
HEX_BORDER = "CBD5E1"
HEX_DARK_BORDER = "1B365D"

RGB_NAVY = RGBColor(0x1B, 0x36, 0x5D)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x64, 0x74, 0x8B)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag == qn("w:shd"):
            tcPr.remove(child)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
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
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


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
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls("w"), field_name))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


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


def add_caption(doc, label, text, space_before=3, space_after=8):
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
# 4. Assemble Full Word Document
# ---------------------------------------------------------------------------
def build_word_document(dhaka_rows, districts, divisions, totals, pie_charts, bar_ranked_path, bar_log_path, bar_all64_path):
    doc = Document()

    # Configure A4 Portrait with clean margins (usable width = 8.27 - 1.30 = 6.97 in)
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hp.paragraph_format.space_after = Pt(4)
        hr = hp.add_run("STA102 Biostatistics Project  |  November 2026 Dengue Mortality Analysis  |  Group: Standard Deviants")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.3)
        hr.italic = True
        hr.font.color.rgb = RGB_MUTED
        # Bottom border on header paragraph
        pPr = hp._p.get_or_add_pPr()
        pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="3" w:color="CBD5E1"/></w:pBdr>'))

        # Running Footer (Pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(4)
        pPr_f = fp._p.get_or_add_pPr()
        pPr_f.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="3" w:color="CBD5E1"/></w:pBdr>'))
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

    # Set default Normal font
    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(10)
    style_normal.font.color.rgb = RGB_DARK

    # =========================================================================
    # PAGE 1: COVER BANNER, METADATA, KPI STRIP & OVERVIEW
    # =========================================================================
    banner = doc.add_table(rows=2, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    b0 = banner.cell(0, 0)
    set_cell_shading(b0, HEX_NAVY)
    set_cell_margins(b0, top=180, bottom=60, left=180, right=180)
    set_cell_borders(b0, top=("none", 0, "FFFFFF"), bottom=("none", 0, "FFFFFF"), left=("none", 0, "FFFFFF"), right=("none", 0, "FFFFFF"))
    p_t = b0.paragraphs[0]
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_after = Pt(2)
    rt = p_t.add_run("STA102: BIOSTATISTICS & SURVEILLANCE DATA ANALYSIS")
    rt.font.name = "Calibri"
    rt.font.size = Pt(16.5)
    rt.bold = True
    rt.font.color.rgb = RGB_WHITE

    b1 = banner.cell(1, 0)
    set_cell_shading(b1, HEX_BLUE)
    set_cell_margins(b1, top=75, bottom=95, left=180, right=180)
    set_cell_borders(b1, top=("none", 0, "FFFFFF"), bottom=("single", 12, HEX_NAVY), left=("none", 0, "FFFFFF"), right=("none", 0, "FFFFFF"))
    p_sub = b1.paragraphs[0]
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(0)
    rsub = p_sub.add_run("Frequency Distribution Tables, Division-Wise Pie Charts & District-Wise Bar Chart\nBangladesh Dengue Mortality Surveillance — November 2026 Dataset Only (Nov 1–25, 2026)")
    rsub.font.name = "Calibri"
    rsub.font.size = Pt(10.5)
    rsub.italic = True
    rsub.font.color.rgb = RGB_WHITE
    set_col_widths(banner, [6.97])

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # Project Metadata Card
    meta = doc.add_table(rows=5, cols=2)
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(meta, color=HEX_BORDER, sz=4)
    meta_rows = [
        ("Group Name", "Standard Deviants"),
        ("Prepared By", "Group: Standard Deviants"),
        ("Dataset Scope", "November 2026 Daily Deaths Only — November 1 to November 25, 2026 (25 consecutive observation days; Nov 26–30 not yet reported)"),
        ("Primary Data File", "Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx (Official DGHS Daily Dengue Press Releases)"),
        ("Report Contents", "2 Frequency Distribution Tables (Dhaka Hospitals & 64 Districts), 8 Division-Wise Pie Charts (Dhaka split into South & North), and District-Wise Bar Charts"),
    ]
    for r_i, (k, v) in enumerate(meta_rows):
        set_row_cant_split(meta.rows[r_i])
        fill_bg = HEX_ZEBRA if r_i % 2 == 0 else "FFFFFF"
        write_cell(meta.cell(r_i, 0), k, size=9.2, bold=True, color=RGB_NAVY, fill=HEX_ACCENT, pad=(55, 55, 100, 100))
        write_cell(meta.cell(r_i, 1), v, size=9.2, bold=(r_i == 0), color=RGB_DARK, fill=fill_bg, pad=(55, 55, 100, 100))
    set_col_widths(meta, [1.55, 5.42])

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # 4-Column KPI Summary Strip
    kpi = doc.add_table(rows=3, cols=4)
    kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(kpi, color=HEX_BORDER, sz=4)
    kpi_specs = [
        ("TOTAL DEATHS (NOV 2026)", f"{totals['grand_total']}", "25 days (Nov 1–25, 2026)"),
        ("DHAKA DIVISION SHARE", f"{totals['dhaka_div_total']} (64.49%)", "South: 44 | North: 16 | Dist: 9"),
        ("DHAKA CITY HOSPITALS", f"{totals['dhaka_total']} (56.07%)", "9 active of 76 hospitals"),
        ("AFFECTED DISTRICTS", "19 / 64", "8 divisions (45 with 0 deaths)"),
    ]
    for c_i, (lbl, big, sub) in enumerate(kpi_specs):
        write_cell(kpi.cell(0, c_i), lbl, size=7.8, bold=True, color=RGB_WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_NAVY, pad=(50, 50, 50, 50))
        write_cell(kpi.cell(1, c_i), big, size=14.0, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_CARD, pad=(80, 40, 50, 50))
        write_cell(kpi.cell(2, c_i), sub, size=7.8, italic=True, color=RGB_MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_CARD, pad=(20, 65, 50, 50))
    for r_i in range(3):
        set_row_cant_split(kpi.rows[r_i])
    set_col_widths(kpi, [1.7425] * 4)

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # Executive Scope & Dhaka South / North Methodology Box
    add_section_heading(doc, "0.", "Executive Overview & Dhaka South / Dhaka North Classification")
    add_body_para(
        doc,
        "This report exclusively analyzes November 2026 dengue mortality surveillance records extracted from "
        "Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx (covering all 25 reported days from November 1 to "
        "November 25, 2026; Grand Total = 107 deaths nationwide). All frequency distributions, relative frequencies, "
        "cumulative frequencies, pie charts, and district bar charts are computed directly from this dataset.",
        bold_prefix="Dataset Scope: ", space_after=5
    )
    add_body_para(
        doc,
        "In accordance with Directorate General of Health Services (DGHS) city-corporation administration, all 76 Dhaka "
        "metropolitan hospitals listed in the Excel workbook are classified into Dhaka South City Corporation (DSCC), "
        "Dhaka North City Corporation (DNCC), or Outside City Corporation (Savar / Keraniganj / Except Dhaka Mohanagar). "
        "Of the 60 deaths recorded in Dhaka metropolitan hospitals during November 2026, 44 deaths (73.33% of Dhaka City; "
        "63.77% of Dhaka Division) occurred in Dhaka South (DSCC) hospitals — namely Dhaka Medical College Hospital (21), "
        "Mugda Medical College Hospital (10), SSMC and Mitford Hospital (9), Asgar Ali Hospital (2), BSMMU (1), and "
        "Popular Medical College Hospital (1) — while 16 deaths (26.67% of Dhaka City; 23.19% of Dhaka Division) occurred "
        "in Dhaka North (DNCC) hospitals — namely Kurmitola General Hospital (13), Shaheed Suhrawardy Medical College "
        "Hospital (2), and Bangladesh Shishu (Children's) Hospital and Institute (1).",
        bold_prefix="Dhaka South vs. Dhaka North Split: ", space_after=7
    )

    # Compact National Division Overview Table on Page 1
    ov_tbl = doc.add_table(rows=10, cols=6)
    ov_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(ov_tbl, color=HEX_BORDER, sz=4)
    ov_hdrs = ["Sl.", "Division", "Districts", "Active Districts", "Total Deaths (f)", "National Share (%)"]
    set_row_repeat_header(ov_tbl.rows[0])
    set_row_cant_split(ov_tbl.rows[0])
    for c_i, h in enumerate(ov_hdrs):
        write_cell(ov_tbl.cell(0, c_i), h, size=8.6, bold=True, color=RGB_WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_NAVY, pad=(55, 55, 60, 60))

    div_order = ["Dhaka", "Mymensingh", "Chattogram", "Khulna", "Rajshahi", "Rangpur", "Barishal", "Sylhet"]
    for idx, div_name in enumerate(div_order, start=1):
        dlist = divisions[div_name]
        f_div = sum(d["deaths"] for d in dlist)
        n_act = sum(1 for d in dlist if d["deaths"] > 0)
        pct = (f_div / totals["grand_total"]) * 100.0
        fill = HEX_ZEBRA if idx % 2 == 1 else "FFFFFF"
        lbl = f"{div_name} (South: 44, North: 16, Outside: 9)" if div_name == "Dhaka" else div_name
        set_row_cant_split(ov_tbl.rows[idx])
        write_cell(ov_tbl.cell(idx, 0), idx, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill)
        write_cell(ov_tbl.cell(idx, 1), lbl, size=8.5, bold=(div_name == "Dhaka"), align=WD_ALIGN_PARAGRAPH.LEFT, fill=fill)
        write_cell(ov_tbl.cell(idx, 2), len(dlist), size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill)
        write_cell(ov_tbl.cell(idx, 3), n_act, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill)
        write_cell(ov_tbl.cell(idx, 4), f_div, size=8.5, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill)
        write_cell(ov_tbl.cell(idx, 5), f"{pct:.2f}%", size=8.5, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill)

    set_row_cant_split(ov_tbl.rows[9])
    write_cell(ov_tbl.cell(9, 0), "", size=8.8, bold=True, fill=HEX_TOTAL)
    write_cell(ov_tbl.cell(9, 1), "National Grand Total (All 8 Divisions)", size=8.8, bold=True, color=RGB_NAVY, fill=HEX_TOTAL)
    write_cell(ov_tbl.cell(9, 2), "64", size=8.8, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_TOTAL)
    write_cell(ov_tbl.cell(9, 3), "19", size=8.8, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_TOTAL)
    write_cell(ov_tbl.cell(9, 4), f"{totals['grand_total']}", size=8.8, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL)
    write_cell(ov_tbl.cell(9, 5), "100.00%", size=8.8, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL)
    set_col_widths(ov_tbl, [0.42, 2.75, 0.85, 1.00, 0.95, 1.00])

    # =========================================================================
    # SECTION 1: FREQUENCY TABLE 1 — DHAKA HOSPITALS (ALL 77 EXCEL ROWS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1.", "Frequency Distribution Table 1 — Dhaka District Hospitals (As in Excel)")
    add_body_para(
        doc,
        "Table 1 presents the complete frequency distribution of dengue deaths across all 77 Dhaka entries exactly as "
        "listed in Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx (rows 3–79: 18 Government/Autonomous hospitals, "
        "58 Private hospitals/clinics, and 'Except Dhaka Mohanagar'). Out of 77 entries, 9 hospitals recorded fatal cases "
        "totaling 60 deaths, with strong Pareto concentration in the top four public facilities: DMCH (21; 35.00%), "
        "Kurmitola General Hospital (13; 21.67%), Mugda Medical College Hospital (10; 16.67%), and SSMC and Mitford "
        "Hospital (9; 15.00%), which together account for 53 of 60 deaths (88.33%). Shaded rows highlight facilities with "
        "one or more recorded deaths.",
        space_after=6, size=9.4, keep_with_next=True
    )

    t1 = doc.add_table(rows=len(dhaka_rows) + 2, cols=8)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t1, color=HEX_BORDER, sz=4)

    t1_hdrs = [
        "Sl.", "Hospital / Facility Name (Exact Excel Entry)", "City Corp. / Zone",
        "Freq. (f)", "Rel. Freq. (f/n)", "Percent (%)", "Cum. Freq. (cf)", "Cum. (%)"
    ]
    set_row_repeat_header(t1.rows[0])
    set_row_cant_split(t1.rows[0])
    for c_i, h in enumerate(t1_hdrs):
        write_cell(t1.cell(0, c_i), h, size=8.0, bold=True, color=RGB_WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_NAVY, pad=(50, 50, 45, 45))

    cum_f = 0
    dhaka_tot = totals["dhaka_total"]
    for idx, item in enumerate(dhaka_rows, start=1):
        f_val = item["deaths"]
        rel_f = f_val / dhaka_tot
        pct_f = rel_f * 100.0
        cum_f += f_val
        cum_pct = (cum_f / dhaka_tot) * 100.0

        is_active = f_val > 0
        fill = HEX_ACTIVE if is_active else (HEX_ZEBRA if idx % 2 == 0 else "FFFFFF")
        txt_col = RGB_NAVY if is_active else RGB_DARK

        set_row_cant_split(t1.rows[idx])
        write_cell(t1.cell(idx, 0), item["sl"], size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill, pad=(28, 28, 35, 35))
        write_cell(t1.cell(idx, 1), item["hospital"], size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.LEFT, fill=fill, pad=(28, 28, 55, 45))
        write_cell(t1.cell(idx, 2), item["zone"], size=7.4, bold=is_active, color=txt_col if is_active else RGB_MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill, pad=(28, 28, 35, 35))
        write_cell(t1.cell(idx, 3), f_val, size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(28, 28, 40, 45))
        write_cell(t1.cell(idx, 4), f"{rel_f:.4f}", size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(28, 28, 35, 45))
        write_cell(t1.cell(idx, 5), f"{pct_f:.2f}%", size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(28, 28, 35, 45))
        write_cell(t1.cell(idx, 6), cum_f, size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(28, 28, 35, 45))
        write_cell(t1.cell(idx, 7), f"{cum_pct:.2f}%", size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(28, 28, 35, 45))

    # Table 1 Total Row
    tot_r = len(dhaka_rows) + 1
    set_row_cant_split(t1.rows[tot_r])
    write_cell(t1.cell(tot_r, 0), "", size=8.2, bold=True, fill=HEX_TOTAL, pad=(50, 50, 35, 35))
    write_cell(t1.cell(tot_r, 1), "Total — Dhaka District (All 77 Excel Entries: 76 Hospitals + Except Mohanagar)", size=8.2, bold=True, color=RGB_NAVY, fill=HEX_TOTAL, pad=(50, 50, 55, 45))
    write_cell(t1.cell(tot_r, 2), "All Zones", size=7.8, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_TOTAL, pad=(50, 50, 35, 35))
    write_cell(t1.cell(tot_r, 3), dhaka_tot, size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 40, 45))
    write_cell(t1.cell(tot_r, 4), "1.0000", size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    write_cell(t1.cell(tot_r, 5), "100.00%", size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    write_cell(t1.cell(tot_r, 6), dhaka_tot, size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    write_cell(t1.cell(tot_r, 7), "100.00%", size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    set_col_widths(t1, [0.34, 2.74, 1.18, 0.50, 0.62, 0.57, 0.52, 0.50])

    add_caption(doc, "Table 1:", "Frequency distribution of dengue deaths across all 77 Dhaka facilities exactly as ordered in the November 2026 Excel dataset (n = 60 deaths; Nov 1–25, 2026).", space_before=4, space_after=6)

    # Compact City Corporation Subtotal Box right after Table 1
    cc_tbl = doc.add_table(rows=5, cols=6)
    cc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(cc_tbl, color=HEX_BORDER, sz=4)
    cc_hdrs = ["Dhaka Administrative Zone", "Hospitals Listed", "Active Hospitals", "Freq. (f)", "Share of Dhaka (%)", "Share of National (%)"]
    set_row_repeat_header(cc_tbl.rows[0])
    set_row_cant_split(cc_tbl.rows[0])
    for c_i, h in enumerate(cc_hdrs):
        write_cell(cc_tbl.cell(0, c_i), h, size=8.2, bold=True, color=RGB_WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_SUBHDR, pad=(45, 45, 50, 50))

    n_dscc_all = sum(1 for x in dhaka_rows if x["zone"] == "Dhaka South (DSCC)")
    n_dncc_all = sum(1 for x in dhaka_rows if x["zone"] == "Dhaka North (DNCC)")
    n_out_all = sum(1 for x in dhaka_rows if x["zone"].startswith("Outside CC"))
    cc_data = [
        ("Dhaka South City Corporation (DSCC)", n_dscc_all, 6, totals["dscc_total"], totals["dscc_total"] / 60 * 100, totals["dscc_total"] / 107 * 100),
        ("Dhaka North City Corporation (DNCC)", n_dncc_all, 3, totals["dncc_total"], totals["dncc_total"] / 60 * 100, totals["dncc_total"] / 107 * 100),
        ("Outside City Corp. (Savar, Keraniganj & Except Mohanagar)", n_out_all, 0, 0, 0.0, 0.0),
    ]
    for r_i, (z_lbl, n_all, n_act, f_z, pct_d, pct_n) in enumerate(cc_data, start=1):
        set_row_cant_split(cc_tbl.rows[r_i])
        fill = HEX_ZEBRA if r_i % 2 == 1 else "FFFFFF"
        write_cell(cc_tbl.cell(r_i, 0), z_lbl, size=8.2, bold=(f_z > 0), color=RGB_NAVY if f_z > 0 else RGB_DARK, fill=fill)
        write_cell(cc_tbl.cell(r_i, 1), n_all, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill)
        write_cell(cc_tbl.cell(r_i, 2), n_act, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill)
        write_cell(cc_tbl.cell(r_i, 3), f_z, size=8.2, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill)
        write_cell(cc_tbl.cell(r_i, 4), f"{pct_d:.2f}%", size=8.2, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill)
        write_cell(cc_tbl.cell(r_i, 5), f"{pct_n:.2f}%", size=8.2, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill)
    set_row_cant_split(cc_tbl.rows[4])
    write_cell(cc_tbl.cell(4, 0), "Total Dhaka District", size=8.3, bold=True, color=RGB_NAVY, fill=HEX_TOTAL)
    write_cell(cc_tbl.cell(4, 1), "77", size=8.3, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_TOTAL)
    write_cell(cc_tbl.cell(4, 2), "9", size=8.3, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_TOTAL)
    write_cell(cc_tbl.cell(4, 3), "60", size=8.3, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL)
    write_cell(cc_tbl.cell(4, 4), "100.00%", size=8.3, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL)
    write_cell(cc_tbl.cell(4, 5), "56.07%", size=8.3, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL)
    set_col_widths(cc_tbl, [2.72, 0.85, 0.85, 0.65, 0.95, 0.95])

    # =========================================================================
    # SECTION 2: FREQUENCY TABLE 2 — ALL 64 DISTRICTS OF BANGLADESH
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2.", "Frequency Distribution Table 2 — All 64 Districts of Bangladesh")
    add_body_para(
        doc,
        "Table 2 reports the district-level frequency distribution of November 2026 dengue deaths across all 64 districts "
        "of Bangladesh in exact Excel serial order (Sl. 1–64), grouped by their 8 administrative divisions. Nationwide, "
        "19 of 64 districts (29.69%) recorded mortality totaling 107 deaths, while 45 districts (70.31%) recorded zero "
        "deaths. The top four districts — Dhaka (60; 56.07%), Chattogram (10; 9.35%), Mymensingh (9; 8.41%), and Tangail "
        "(6; 5.61%) — accounted for 85 of 107 deaths (79.44%).",
        space_after=6, size=9.4, keep_with_next=True
    )

    t2 = doc.add_table(rows=len(districts) + 2, cols=8)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t2, color=HEX_BORDER, sz=4)

    t2_hdrs = [
        "Sl.", "Division", "District Name (as in Excel)",
        "Freq. (f)", "Rel. Freq. (f/n)", "Percent (%)", "Cum. Freq. (cf)", "Cum. (%)"
    ]
    set_row_repeat_header(t2.rows[0])
    set_row_cant_split(t2.rows[0])
    for c_i, h in enumerate(t2_hdrs):
        write_cell(t2.cell(0, c_i), h, size=8.0, bold=True, color=RGB_WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, fill=HEX_NAVY, pad=(50, 50, 45, 45))

    cum_d = 0
    grand_tot = totals["grand_total"]
    for idx, d in enumerate(districts, start=1):
        f_val = d["deaths"]
        rel_f = f_val / grand_tot
        pct_f = rel_f * 100.0
        cum_d += f_val
        cum_pct = (cum_d / grand_tot) * 100.0

        is_active = f_val > 0
        fill = HEX_ACTIVE if is_active else (HEX_ZEBRA if idx % 2 == 0 else "FFFFFF")
        txt_col = RGB_NAVY if is_active else RGB_DARK

        dist_label = d["district"]
        if d["district"] == "Dhaka":
            dist_label = "Dhaka (Dhaka South: 44, Dhaka North: 16)*"
        elif d["note"].startswith("Including "):
            dist_label = f"{d['district']} ({d['note']})"

        set_row_cant_split(t2.rows[idx])
        write_cell(t2.cell(idx, 0), d["sl"], size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.CENTER, fill=fill, pad=(30, 30, 35, 35))
        write_cell(t2.cell(idx, 1), d["division"], size=7.8, bold=is_active, color=txt_col if is_active else RGB_MUTED, align=WD_ALIGN_PARAGRAPH.LEFT, fill=fill, pad=(30, 30, 45, 35))
        write_cell(t2.cell(idx, 2), dist_label, size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.LEFT, fill=fill, pad=(30, 30, 50, 40))
        write_cell(t2.cell(idx, 3), f_val, size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(30, 30, 40, 45))
        write_cell(t2.cell(idx, 4), f"{rel_f:.4f}", size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(30, 30, 35, 45))
        write_cell(t2.cell(idx, 5), f"{pct_f:.2f}%", size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(30, 30, 35, 45))
        write_cell(t2.cell(idx, 6), cum_d, size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(30, 30, 35, 45))
        write_cell(t2.cell(idx, 7), f"{cum_pct:.2f}%", size=7.8, bold=is_active, color=txt_col, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=fill, pad=(30, 30, 35, 45))

    tot_r2 = len(districts) + 1
    set_row_cant_split(t2.rows[tot_r2])
    write_cell(t2.cell(tot_r2, 0), "", size=8.2, bold=True, fill=HEX_TOTAL, pad=(50, 50, 35, 35))
    write_cell(t2.cell(tot_r2, 1), "All 8 Divisions", size=8.0, bold=True, color=RGB_NAVY, fill=HEX_TOTAL, pad=(50, 50, 45, 35))
    write_cell(t2.cell(tot_r2, 2), "Grand Total — All 64 Districts of Bangladesh", size=8.2, bold=True, color=RGB_NAVY, fill=HEX_TOTAL, pad=(50, 50, 50, 40))
    write_cell(t2.cell(tot_r2, 3), grand_tot, size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 40, 45))
    write_cell(t2.cell(tot_r2, 4), "1.0000", size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    write_cell(t2.cell(tot_r2, 5), "100.00%", size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    write_cell(t2.cell(tot_r2, 6), grand_tot, size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    write_cell(t2.cell(tot_r2, 7), "100.00%", size=8.2, bold=True, color=RGB_NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT, fill=HEX_TOTAL, pad=(50, 50, 35, 45))
    set_col_widths(t2, [0.34, 0.90, 3.02, 0.50, 0.62, 0.57, 0.52, 0.50])

    add_caption(
        doc, "Table 2:",
        "District-wise frequency distribution of dengue deaths across all 64 districts of Bangladesh (November 1–25, 2026; Grand Total = 107). "
        "*Dhaka District (60 deaths; 56.07%) comprises Dhaka South (DSCC) = 44 deaths (41.12% of national) and Dhaka North (DNCC) = 16 deaths (14.95% of national); Except Dhaka Mohanagar = 0.",
        space_before=4, space_after=6
    )

    # =========================================================================
    # SECTION 3: 8 DIVISION-WISE PIE CHARTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3.", "Division-Wise Pie Charts (8 Administrative Divisions of Bangladesh)")
    add_body_para(
        doc,
        "Figures 1 through 8 display individual pie charts for each of the 8 administrative divisions of Bangladesh based "
        "on November 2026 dengue deaths (Nov 1–25, 2026). In Figure 1 (Dhaka Division), Dhaka metropolitan mortality is "
        "explicitly separated into Dhaka South (DSCC: 44 deaths, 63.77%) and Dhaka North (DNCC: 16 deaths, 23.19%) "
        "alongside outside-city districts (Tangail, Faridpur, Narsingdi). Each chart includes a complete district-level "
        "breakdown table and identifies zero-mortality districts.",
        space_after=8, size=9.4, keep_with_next=True
    )

    # Figure 1 (Dhaka Division) — Featured full-width chart + commentary on its page
    idx1, dname1, dtot1, nsh1, p1 = pie_charts[0]
    p_img1 = doc.add_paragraph()
    p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img1.paragraph_format.space_before = Pt(2)
    p_img1.paragraph_format.space_after = Pt(2)
    p_img1.paragraph_format.keep_with_next = True
    p_img1.add_run().add_picture(p1, width=Inches(6.85))
    add_caption(
        doc, "Figure 1 (Pie Chart 1 of 8):",
        f"Dhaka Division dengue mortality breakdown (n = {dtot1}; {nsh1:.2f}% of national deaths), explicitly showing Dhaka South (DSCC = 44; 63.77%), Dhaka North (DNCC = 16; 23.19%), Tangail (6; 8.70%), Faridpur (2; 2.90%), and Narsingdi (1; 1.45%).",
        space_before=2, space_after=8
    )

    # Put Figure 2 (Mymensingh) neatly below Figure 1 on the same page
    idx2, dname2, dtot2, nsh2, p2 = pie_charts[1]
    p_img2 = doc.add_paragraph()
    p_img2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img2.paragraph_format.space_before = Pt(6)
    p_img2.paragraph_format.space_after = Pt(2)
    p_img2.paragraph_format.keep_with_next = True
    p_img2.add_run().add_picture(p2, width=Inches(6.45))
    add_caption(
        doc, "Figure 2 (Pie Chart 2 of 8):",
        f"Mymensingh Division dengue mortality distribution (n = {dtot2}; {nsh2:.2f}% of national deaths). All 9 fatalities occurred in Mymensingh District (100.0%).",
        space_before=2, space_after=4
    )

    # Remaining 6 Pie Charts: 2 per page (3 clean pages -> Figs 3&4, Figs 5&6, Figs 7&8)
    pie_notes = {
        3: "Chattogram Division dengue mortality distribution (n = 11; 10.28% of national deaths). Chattogram District accounted for 90.91% (10 deaths) and Cox's Bazar for 9.09% (1 death).",
        4: "Khulna Division dengue mortality distribution (n = 9; 8.41% of national deaths). Khulna District led with 44.44% (4 deaths), with 1 death (11.11%) each in Bagerhat, Satkhira, Jashore, Chuadanga, and Meherpur.",
        5: "Rajshahi Division dengue mortality distribution (n = 3; 2.80% of national deaths). Mortality was distributed equally across Nawabganj, Bogra, and Pabna (1 death / 33.33% each).",
        6: "Rangpur Division dengue mortality distribution (n = 1; 0.93% of national deaths). The single recorded fatality occurred in Rangpur District (100.0%).",
        7: "Barishal Division dengue mortality distribution (n = 4; 3.74% of national deaths). All 4 recorded fatalities occurred in Barishal District (100.0%).",
        8: "Sylhet Division dengue mortality distribution (n = 1; 0.93% of national deaths). The single recorded fatality occurred in Sylhet District (100.0%).",
    }

    for pair_start in [2, 4, 6]:
        doc.add_page_break()
        for offset in (0, 1):
            idx_c, dname_c, dtot_c, nsh_c, path_c = pie_charts[pair_start + offset]
            p_im = doc.add_paragraph()
            p_im.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_im.paragraph_format.space_before = Pt(4 if offset == 0 else 14)
            p_im.paragraph_format.space_after = Pt(2)
            p_im.paragraph_format.keep_with_next = True
            p_im.add_run().add_picture(path_c, width=Inches(6.60))
            add_caption(
                doc, f"Figure {idx_c} (Pie Chart {idx_c} of 8):",
                pie_notes[idx_c],
                space_before=2, space_after=10
            )

    # =========================================================================
    # SECTION 4: DISTRICT-WISE BAR CHARTS (PERCENTAGE RELATIVE FREQUENCY %rf)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4.", "District-Wise Percentage Relative Frequency (%rf) Bar Chart (Nov 2026)")
    add_body_para(
        doc,
        "Figure 9 presents the primary district-wise percentage relative frequency bar chart (%rf = [f / n] × 100%, "
        "where n = 107) ranking all 19 districts of Bangladesh that recorded dengue mortality during November 1–25, 2026 "
        "(color-coded by administrative division). The leading Dhaka bar (%rf = 56.07%) is stacked to display the exact "
        "Dhaka South (DSCC: 41.12%) and Dhaka North (DNCC: 14.95%) shares, while an embedded zoomed inset expands the "
        "18 outside-Dhaka districts (0%–11% scale) for clear comparison: Chattogram (9.35%), Mymensingh (8.41%), Tangail "
        "(5.61%), Khulna (3.74%), Barishal (3.74%), Faridpur (1.87%), and 12 districts at 0.93% each.",
        space_after=8, size=9.4, keep_with_next=True
    )

    p_bar1 = doc.add_paragraph()
    p_bar1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bar1.paragraph_format.space_before = Pt(2)
    p_bar1.paragraph_format.space_after = Pt(2)
    p_bar1.paragraph_format.keep_with_next = True
    p_bar1.add_run().add_picture(bar_ranked_path, width=Inches(6.90))
    add_caption(
        doc, "Figure 9:",
        "Percentage relative frequency (%rf) bar chart of November 2026 dengue deaths across all 19 mortality-reporting districts of Bangladesh (n = 107; Dhaka stacked into DSCC = 41.12% and DNCC = 14.95%; zoomed inset for outside-Dhaka districts; remaining 45 districts: 0.00%).",
        space_before=3, space_after=10
    )

    # Analytical Takeaways Box right under Primary Bar Chart
    add_body_para(
        doc,
        "The %rf bar chart highlights a heavily right-skewed spatial distribution (Dhaka = 56.07% vs. median across all "
        "64 districts = 0.00%, mean = 1.56% per district). Dhaka's share (56.07%) exceeds the combined share of all 63 "
        "other districts nationwide (43.93%), and within Dhaka City itself, Dhaka South (41.12%) accounted for 2.75 times "
        "the mortality share of Dhaka North (14.95%). Secondary regional clusters align closely with tertiary medical "
        "college referral centers in Chattogram, Mymensingh, Khulna, Barishal, and Tangail.",
        bold_prefix="Key Statistical Findings: ", space_after=4, size=9.3
    )

    # Log-Frequency Bar Chart on Next Page (Figure 10)
    doc.add_page_break()
    add_section_heading(doc, "4.1", "District-Wise Log-Frequency Bar Chart [log₁₀(f + 1)] (Nov 2026)")
    add_body_para(
        doc,
        "Because Dhaka's mortality count (f = 60) is six times larger than the second-highest district (Chattogram, "
        "f = 10) and sixty times larger than the 12 single-death districts (f = 1), Figure 10 presents a log-transformed "
        "bar chart using log₁₀(f + 1). This standard biostatistical transformation compresses the extreme right skew so "
        "smaller regional counts remain clearly visible (f = 1 maps to 0.30, f = 2 to 0.48, f = 4 to 0.70, f = 6 to "
        "0.85, f = 9 to 1.00, f = 10 to 1.04, and f = 60 to 1.79), while the 45 zero-mortality districts map cleanly "
        "to log₁₀(0 + 1) = 0.00.",
        space_after=8, size=9.4, keep_with_next=True
    )

    p_bar_log = doc.add_paragraph()
    p_bar_log.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bar_log.paragraph_format.space_before = Pt(2)
    p_bar_log.paragraph_format.space_after = Pt(2)
    p_bar_log.paragraph_format.keep_with_next = True
    p_bar_log.add_run().add_picture(bar_log_path, width=Inches(6.90))
    add_caption(
        doc, "Figure 10:",
        "Log-frequency bar chart [log₁₀(f + 1)] of November 2026 dengue deaths across all 19 mortality-reporting districts of Bangladesh (n = 107; Dhaka f = 60 [DSCC: 44, DNCC: 16] → 1.79; remaining 45 districts: f = 0 → 0.00).",
        space_before=3, space_after=8
    )

    # Complete 64-District Bar Chart on Next Page (Full-Page Reference — Figure 11)
    doc.add_page_break()
    add_section_heading(doc, "4.2", "Complete 64-District Percentage Relative Frequency (%rf) Bar Chart")
    add_body_para(
        doc,
        "For complete visual correspondence with Frequency Table 2, Figure 11 plots the percentage relative frequency "
        "(%rf = [f / 107] × 100%) for all 64 districts of Bangladesh in their exact Excel serial order (Sl. 1–32 on the "
        "left panel; Sl. 33–64 on the right panel), explicitly displaying both the 19 mortality-reporting districts and "
        "the 45 zero-mortality districts (0.00%) grouped by division.",
        space_after=6, size=9.2, keep_with_next=True
    )

    p_bar2 = doc.add_paragraph()
    p_bar2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bar2.paragraph_format.space_before = Pt(2)
    p_bar2.paragraph_format.space_after = Pt(2)
    p_bar2.paragraph_format.keep_with_next = True
    p_bar2.add_run().add_picture(bar_all64_path, width=Inches(6.85))
    add_caption(
        doc, "Figure 11:",
        "Complete 64-district horizontal percentage relative frequency (%rf) bar chart of November 2026 dengue deaths grouped by division (Nov 1–25, 2026; n = 107; sum of %rf = 100.00%).",
        space_before=2, space_after=4
    )

    candidates = [
        OUT_DOCX,
        OUT_DOCX.replace(".docx", "_pctRF_and_Log.docx"),
        OUT_DOCX.replace(".docx", "_v2.docx"),
        OUT_DOCX.replace(".docx", "_v3.docx"),
    ]
    saved_path = None
    for cand in candidates:
        try:
            doc.save(cand)
            saved_path = cand
            break
        except PermissionError:
            continue
    if saved_path is None:
        raise PermissionError("All target DOCX paths are locked by Word.")
    print(f"SAVED WORD REPORT: {saved_path}")


def main():
    dhaka_rows, districts, divisions, totals = load_november_data()
    print("Loaded & verified November 2026 dataset:")
    print(f"  Dhaka rows: {len(dhaka_rows)}, Dhaka deaths: {totals['dhaka_total']} (DSCC={totals['dscc_total']}, DNCC={totals['dncc_total']})")
    print(f"  Dhaka Division total: {totals['dhaka_div_total']}")
    print(f"  Districts: {len(districts)}, National Grand Total: {totals['grand_total']}")

    pie_charts = make_division_pie_charts(divisions, dhaka_rows, totals)
    print(f"Generated {len(pie_charts)} division pie charts.")

    bar_ranked_path, bar_log_path, bar_all64_path = make_district_bar_charts(districts, totals)
    print("Generated %rf, log-frequency, and complete 64-district bar charts.")

    build_word_document(dhaka_rows, districts, divisions, totals, pie_charts, bar_ranked_path, bar_log_path, bar_all64_path)


if __name__ == "__main__":
    main()
