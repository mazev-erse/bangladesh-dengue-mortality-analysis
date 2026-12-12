"""
Generate a clean, publication-grade PDF study guide and viva explainer for the
STA102 Dengue Mortality Assignment Report (sta102 Assignment.docx).

Uses PyMuPDF (fitz.Story) for crisp HTML/CSS -> A4 PDF rendering with running
headers, footers, page numbers, styled callout boxes, formula blocks, and tables.

Output: D:\\STA102 PROJECT\\STA102_Assignment_Complete_Explainer_and_Viva_Guide.pdf
"""

import os
import subprocess
import pymupdf

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_PDF = os.path.join(BASE_DIR, "STA102_Assignment_Complete_Explainer_and_Viva_Guide.pdf")
EDGE_EXE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

CSS = """
@page {
    size: A4;
    margin: 18mm 14mm 17mm 14mm;
}
* {
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
    box-sizing: border-box;
}
body {
    font-family: "Segoe UI", Calibri, Arial, sans-serif;
    font-size: 9.2pt;
    line-height: 1.42;
    color: #1E293B;
    margin: 0;
    padding: 0;
}
.banner {
    background-color: #1B365D;
    color: #FFFFFF;
    padding: 16px 18px 14px 18px;
    border-radius: 5px;
    margin-bottom: 10px;
}
.banner-kicker {
    font-size: 8.2pt;
    font-weight: bold;
    color: #93C5FD;
    letter-spacing: 0.6px;
    margin-bottom: 4px;
}
.banner-title {
    font-size: 16.5pt;
    font-weight: bold;
    color: #FFFFFF;
    margin: 0 0 4px 0;
}
.banner-sub {
    font-size: 9.2pt;
    color: #E2E8F0;
    margin: 0;
}
.meta-strip {
    background-color: #EEF4FB;
    border-left: 4px solid #1B365D;
    padding: 7px 12px;
    font-size: 8.6pt;
    color: #1B365D;
    font-weight: bold;
    margin-bottom: 12px;
}
.kpi-table {
    width: 100%;
    border-collapse: collapse;
    margin: 0 0 12px 0;
}
.kpi-cell {
    background-color: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-top: 3px solid #2E75B6;
    padding: 8px 6px;
    text-align: center;
    width: 25%;
}
.kpi-num {
    font-size: 14pt;
    font-weight: bold;
    color: #1B365D;
    margin-bottom: 2px;
}
.kpi-lbl {
    font-size: 7.8pt;
    color: #475569;
    font-weight: bold;
}
h1 {
    font-size: 11.8pt;
    color: #FFFFFF;
    background-color: #1B365D;
    padding: 5px 10px;
    margin: 12px 0 6px 0;
    border-radius: 3px;
    page-break-after: avoid;
}
h2 {
    font-size: 10.1pt;
    color: #1B365D;
    border-bottom: 1.5px solid #2E75B6;
    padding-bottom: 2px;
    margin: 9px 0 5px 0;
    page-break-after: avoid;
}
h3 {
    font-size: 9.3pt;
    color: #2E75B6;
    margin: 7px 0 3px 0;
    page-break-after: avoid;
}
p {
    margin: 0 0 5px 0;
}
ul {
    margin: 3px 0 8px 0;
    padding-left: 16px;
}
li {
    margin-bottom: 3.5px;
}
table.data {
    width: 100%;
    border-collapse: collapse;
    margin: 5px 0 8px 0;
    font-size: 8.1pt;
}
table.data th {
    background-color: #1B365D;
    color: #FFFFFF;
    font-weight: bold;
    text-align: left;
    padding: 4.5px 6px;
    border: 1px solid #1B365D;
}
table.data td {
    padding: 4px 6px;
    border: 1px solid #CBD5E1;
    vertical-align: top;
}
table.data tr:nth-child(even) td {
    background-color: #F8FAFC;
}
table.data tr {
    break-inside: avoid;
}
.why-box {
    background-color: #EEF4FB;
    border-left: 3.5px solid #2E75B6;
    padding: 6.5px 10px;
    margin: 5px 0 8px 0;
    font-size: 8.7pt;
    break-inside: avoid;
}
.formula-box {
    background-color: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-left: 3.5px solid #D95F02;
    padding: 6.5px 10px;
    margin: 5px 0 7px 0;
    font-size: 8.6pt;
    break-inside: avoid;
}
.qa-box {
    background-color: #FAFBFD;
    border: 1px solid #CBD5E1;
    border-left: 3.5px solid #1B9E77;
    padding: 6.5px 10px;
    margin: 0 0 7px 0;
    break-inside: avoid;
}
.qa-q {
    font-weight: bold;
    color: #1B365D;
    margin-bottom: 3px;
}
"""

HTML = """
<!DOCTYPE html>
<html>
<head><meta charset="utf-8"><style>""" + CSS + """</style></head>
<body>

<div class="banner">
    <div class="banner-kicker">STA102: BIOSTATISTICS &amp; STATISTICAL DATA ANALYSIS  |  COMPLETE STUDY &amp; VIVA GUIDE</div>
    <div class="banner-title">Understanding Your Dengue Data Analysis Report</div>
    <div class="banner-sub">Full Walkthrough of What We Did, Why We Used Each Method to Find Each Result, All Statistical Terms &amp; Worked Formulas</div>
</div>

<div class="meta-strip">
    Report Covered: sta102 Assignment.docx &amp; Dengue_November_2026_Charts.xlsx &nbsp;|&nbsp; Dataset: DGHS Daily Dengue Deaths (Nov 1–25, 2026) &nbsp;|&nbsp; Group: Standard Deviants
</div>

<table class="kpi-table">
    <tr>
        <td class="kpi-cell"><div class="kpi-num">107</div><div class="kpi-lbl">Total National Deaths<br/>(60 Dhaka / 47 Outside)</div></td>
        <td class="kpi-cell"><div class="kpi-num">25 Days</div><div class="kpi-lbl">Active Study Period<br/>(Nov 1–25, 2026)</div></td>
        <td class="kpi-cell"><div class="kpi-num">64 Zillas</div><div class="kpi-lbl">All 8 Divisions &amp;<br/>77 Dhaka Entries</div></td>
        <td class="kpi-cell"><div class="kpi-num">12 Figures</div><div class="kpi-lbl">8 Tables + 3 Probability<br/>Models (Poisson/Exp/Binom)</div></td>
    </tr>
</table>

<h1>1. Big-Picture Roadmap: Why Every Section Exists</h1>
<p>Your report moves logically from <b>describing raw data</b> &rarr; <b>summarizing categories (Qualitative)</b> &rarr; <b>grouping numerical counts (Quantitative)</b> &rarr; <b>measuring spread &amp; outliers (Descriptive Stats &amp; Box Plot)</b> &rarr; <b>predicting risk and waiting times (Probability Models)</b>. Every tool was chosen to answer a specific question:</p>

<table class="data">
    <tr>
        <th style="width:17%;">Section</th>
        <th style="width:24%;">What We Used</th>
        <th style="width:30%;">Why We Used It (To Find What?)</th>
        <th style="width:29%;">Main Result Found</th>
    </tr>
    <tr>
        <td><b>1. Data Description</b></td>
        <td>Metadata Table (Source, Period, Variables, n)</td>
        <td>Classify Qualitative vs. Quantitative variables so every later chart &amp; formula is valid.</td>
        <td>140 rows &times; 25 days (3,500 cells); n = 107 deaths across 64 Zillas &amp; 77 Dhaka entries.</td>
    </tr>
    <tr>
        <td><b>2A. Qualitative (Group A)</b></td>
        <td>64-Zilla Table, 8-Division Table, Division Pie (Fig 1), District Bar + Inset (Fig 2)</td>
        <td>Compare proportional shares across divisions and rank individual districts without visual clutter.</td>
        <td>Dhaka Division = 64.49% (69); Dhaka District alone = 56.07% (60); 45 districts = 0 deaths.</td>
    </tr>
    <tr>
        <td><b>2B. Qualitative (Group B)</b></td>
        <td>Sector Table, Bar &amp; Pie (Figs 3–4), DSCC vs. DNCC Pie (Fig 5)</td>
        <td>Find which hospital sector and which side of Dhaka carry the fatal burden.</td>
        <td>Govt Hospitals = 95.00% (57/60); Private = 5.00%; Dhaka South (DSCC) = 73.33% (44/60).</td>
    </tr>
    <tr>
        <td><b>3. Quantitative</b></td>
        <td>5 Equal Class Intervals Table, Histogram (Fig 6), Polygon (Fig 7), Ogive (Fig 8)</td>
        <td>Reveal the shape, polarization, and cumulative buildup of district death counts.</td>
        <td>63 Zillas in 0–12 (47 deaths); 0 Zillas in 13–51; 1 Zilla (Dhaka) in 52–64 (60 deaths).</td>
    </tr>
    <tr>
        <td><b>4. Descriptive Stats &amp; Box Plot</b></td>
        <td>Summary Table (Table 4) &amp; Side-by-Side Box Plots (Fig 9)</td>
        <td>Quantify typical values, spread, skewness, and formally test for statistical outliers.</td>
        <td>Daily mean = 4.28/day (SD = 2.25); 64-Zilla median = 0, skewness = 7.30; Dhaka = extreme outlier.</td>
    </tr>
    <tr>
        <td><b>5. Probability Models</b></td>
        <td>Poisson (Fig 10), Exponential (Fig 11), Binomial (Fig 12)</td>
        <td>Predict daily mortality probabilities, time between deaths, and weekly surge risk.</td>
        <td>P(&ge;1 death/day) = 98.62%; avg gap = 5.61 hrs (DSCC 2.75&times; faster than DNCC); 2.80 surge days/wk.</td>
    </tr>
</table>

<h1>2. Section-by-Section Walkthrough: Why We Used This to Find This</h1>

<h2>Section 1: Data Description</h2>
<p><b>What we did:</b> We listed the official data source (DGHS daily bulletins), the exact 25-day active window (Nov 1–25, 2026; Nov 26–30 had no published entries), every qualitative and quantitative variable, and the exact observation counts (64 Zillas in Group A; 77 Dhaka entries in Group B).</p>
<div class="why-box">
    <b>Why we did this:</b> In biostatistics, you cannot pick charts or formulas before knowing whether a variable is <b>Qualitative</b> (categories/names like Division, District, Hospital Sector) or <b>Quantitative</b> (numerical counts like daily deaths). Also, because the assignment outline wrote "Dengue Cases" while our dataset specifically records <b>Dengue Deaths</b>, stating this upfront makes the report 100% transparent and scientifically honest.
</div>

<h2>Section 2A: Qualitative Analysis — Group A (Tables 1 &amp; 1B; Figures 1 &amp; 2)</h2>
<p><b>What we did:</b> We calculated Frequency (<i>f</i>), Relative Frequency (<i>rf</i>), and Percentage Relative Frequency (<i>%rf</i>) for all 64 districts (Table 1) and all 8 divisions (Table 1B), then plotted a <b>Division-Only Pie Chart (Figure 1)</b> and a <b>Ranked District Bar Chart with a Zoomed Inset (Figure 2)</b>.</p>
<div class="formula-box">
    <b>Formulas &amp; Worked Example (Dhaka District):</b><br/>
    &bull; <b>Relative Frequency:</b> rf = f / n = 60 / 107 = <b>0.5607</b> (sum of all 64 districts = 1.0000)<br/>
    &bull; <b>Percentage Relative Frequency:</b> %rf = (f / n) &times; 100% = 0.5607 &times; 100% = <b>56.07%</b> (sum = 100.00%)
</div>
<div class="why-box">
    <b>Why we used a Pie Chart ONLY for Divisions (Fig 1) and a Bar Chart for Districts (Fig 2):</b><br/>
    &bull; A pie chart is designed to show <b>parts of a whole (100%)</b> across a small number of categories (8 divisions). Putting 64 districts into a pie chart would create unreadable microscopic slivers.<br/>
    &bull; A bar chart makes it easy to compare exact heights across many categories (19 affected districts). Because Dhaka (56.07%) is 6&times; taller than #2 Chattogram (9.35%), we added a <b>zoomed inset</b> so the reader can clearly compare the other 18 districts without squishing them flat.<br/>
    &bull; <b>Why it matters:</b> Proves that <b>Dhaka Division (64.49%)</b> and the <b>top 4 districts (79.44%)</b> carry almost the entire national burden while 45 districts (70.31%) had zero deaths.
</div>

<h2>Section 2B: Qualitative Analysis — Group B (Table 2; Figures 3, 4 &amp; 5)</h2>
<p><b>What we did:</b> We grouped the 77 Dhaka District entries into 3 sector categories — <b>Government Hospitals</b> (18 entries &rarr; 57 deaths, 95.00%), <b>Private Hospitals</b> (58 entries &rarr; 3 deaths, 5.00%), and <b>Dhaka District excl. DMA</b> (1 entry &rarr; 0 deaths, 0.00%) — shown in <b>Table 2</b>, <b>Figure 3 (Bar)</b>, and <b>Figure 4 (Pie)</b>. We then mapped every Dhaka hospital to its municipal city corporation to create <b>Figure 5 (Dhaka South DSCC vs. Dhaka North DNCC Pie Chart)</b>.</p>
<div class="why-box">
    <b>Why we used both Sector Charts (Figs 3–4) AND the Dhaka South vs. North Pie Chart (Fig 5):</b><br/>
    &bull; <b>Bar + Pie together:</b> Figure 3 emphasizes the raw count gap (57 vs. 3 vs. 0 deaths alongside facility counts 18 vs. 58 vs. 1), while Figure 4 emphasizes the overwhelming proportional dominance (95% vs. 5%).<br/>
    &bull; <b>Adding DSCC vs. DNCC (Fig 5):</b> Knowing Dhaka has 60 deaths is still too broad for emergency planning. Splitting Dhaka reveals that <b>Dhaka South (DSCC) recorded 44 deaths (73.33%)</b> (led by DMCH = 21, Mugda MCH = 10, SSMC Mitford = 9) vs. <b>Dhaka North (DNCC) with 16 deaths (26.67%)</b> (led by Kurmitola General = 13).<br/>
    &bull; <b>Why it matters:</b> Shows that severe/critical dengue cases are heavily referred to <b>public tertiary medical colleges in South Dhaka</b>, guiding exactly where ICU beds and platelet stocks are needed most.
</div>

<h2>Section 3: Quantitative Data Analysis (Table 3; Figures 6, 7 &amp; 8)</h2>
<p><b>What we did:</b> We grouped the 64 district death counts (Min = 0, Max = 60) into <b>5 equal non-overlapping class intervals</b>, built <b>Table 3</b>, and plotted three standard quantitative graphs: <b>Histogram (Fig 6)</b>, <b>Frequency Polygon (Fig 7)</b>, and <b>Less-Than Ogive (Fig 8)</b>.</p>
<div class="formula-box">
    <b>Exact Class Construction Math:</b><br/>
    &bull; <b>Class Width:</b> w = ceil((Max &minus; Min + 1) / k) = ceil((60 &minus; 0 + 1) / 5) = ceil(12.2) = <b>13</b><br/>
    &bull; <b>5 Equal Intervals:</b> 0–12 (Mid 6), 13–25 (Mid 19), 26–38 (Mid 32), 39–51 (Mid 45), 52–64 (Mid 58)<br/>
    &bull; <b>Continuous True Boundaries:</b> Subtract/add 0.5 &rarr; [-0.5, 12.5], [12.5, 25.5], [25.5, 38.5], [38.5, 51.5], [51.5, 64.5]
</div>
<div class="why-box">
    <b>Why we used these 3 specific graphs (and how they differ):</b><br/>
    &bull; <b>Histogram (Fig 6):</b> Uses <b>touching bars</b> across continuous class boundaries to show quantitative frequency distribution (unlike a bar chart, which has gaps for separate qualitative categories).<br/>
    &bull; <b>Frequency Polygon (Fig 7):</b> Connects <b>class midpoints</b> with straight lines and anchors both ends to 0 at adjacent midpoints (-7 and 71) to highlight the overall shape — here, a sharp <b>U-shaped polarization</b>.<br/>
    &bull; <b>Ogive / Cumulative Frequency Curve (Fig 8):</b> Plots <b>cumulative deaths</b> against <b>upper class boundaries</b> so you can immediately read "how many deaths occurred at or below value X" (e.g., 47 deaths / 43.9% at &le;12.5, flat plateau until 51.5, then vertical jump to 107 / 100% at 64.5).<br/>
    &bull; <b>Why the 3 empty middle classes (13–51) matter:</b> They are <i>not</i> a mistake — they visually prove there is a massive gap between #2 Chattogram (10 deaths) and #1 Dhaka (60 deaths).
</div>

<h2>Section 4: Descriptive Statistics &amp; Box Plot (Table 4; Figure 9)</h2>
<p><b>What we did:</b> We computed a full 13-row descriptive statistics matrix (Table 4) across <b>Daily National</b>, <b>Daily Dhaka</b>, <b>Daily Outside Dhaka</b> (25 days), and <b>All 64 Zillas</b>, paired with <b>Figure 9 (Side-by-Side Box Plots)</b>.</p>
<div class="formula-box">
    <b>Key Formulas &amp; Worked Outlier Test (64 Zillas):</b><br/>
    &bull; <b>Mean:</b> x&#772; = &Sigma;x / n = 107 / 64 = <b>1.67</b> (Daily National: 107 / 25 = <b>4.28/day</b>)<br/>
    &bull; <b>IQR (Interquartile Range):</b> IQR = Q3 &minus; Q1 = 1.00 &minus; 0.00 = <b>1.00</b> (Daily National: 6.00 &minus; 3.00 = <b>3.00</b>)<br/>
    &bull; <b>Tukey Upper Outlier Fence:</b> Q3 + 1.5 &times; IQR = 1.00 + 1.5(1.00) = <b>2.50</b> &rarr; Dhaka (<b>60</b>) is an extreme outlier!<br/>
    &bull; <b>Coefficient of Variation:</b> CV = (s / x&#772;) &times; 100% = (7.65 / 1.67) &times; 100% = <b>457.5%</b> (massive spatial inequality)
</div>
<div class="why-box">
    <b>Why we used Descriptive Statistics + Box Plots together:</b><br/>
    &bull; The <b>Mean alone is misleading</b> when data is skewed! Across 64 Zillas, Mean = 1.67, yet Median = 0 and Mode = 0 (45 zeros). Reporting Mean, Median, Mode, Q1–Q3, SD, and Skewness (7.30) tells the full truth.<br/>
    &bull; A <b>Box Plot</b> turns the 5-number summary (Min, Q1, Median, Q3, Max) into an instant visual outlier detector — proving both <b>spatial outliers</b> (Dhaka = 60) and <b>daily surge outliers</b> (Dhaka = 7 deaths on Nov 10; Outside Dhaka = 5 deaths on Nov 1).
</div>

<h2>Section 5: Probability Distribution Modeling (Tables 5–7; Figures 10–12)</h2>
<p>Sections 1–4 <i>describe what already happened</i>. Section 5 uses three probability distributions to <b>model uncertainty and predict future risk</b>.</p>

<h3>5.1 Poisson Distribution — Daily Death Counts (Table 5; Figure 10)</h3>
<div class="formula-box">
    <b>Formula:</b> P(X = k) = (e<sup>&minus;&lambda;</sup> &middot; &lambda;<sup>k</sup>) / k! &nbsp;&nbsp;|&nbsp;&nbsp; <b>National Rate:</b> &lambda; = 107 / 25 = <b>4.28 deaths/day</b><br/>
    &bull; <b>Zero-death day:</b> P(X = 0) = e<sup>&minus;4.28</sup> = <b>0.0138 (1.38%)</b> &rArr; <b>At least 1 death:</b> P(X &ge; 1) = 1 &minus; 0.0138 = <b>98.62%</b><br/>
    &bull; <b>Surge day (&ge;5 deaths):</b> P(X &ge; 5) = 1 &minus; P(X &le; 4) = <b>0.4257 (42.57%)</b> — matches observed 10/25 = <b>40.00%</b>!
</div>
<div class="why-box">
    <b>Why we used Poisson (instead of Normal) for daily deaths:</b><br/>
    Daily dengue deaths are <b>discrete, non-negative, relatively rare counts occurring in a fixed time interval (1 day)</b> — the exact definition of a Poisson process. Best of all, a Poisson distribution requires <b>Variance &approx; Mean</b>. We checked the <b>Variance-to-Mean Ratio (VMR = s&sup2; / &lambda;)</b> and got <b>1.18 (National), 1.15 (Dhaka), and 0.90 (Outside Dhaka)</b> — all right around 1.0, statistically validating Poisson!
</div>

<h3>5.2 Exponential Distribution — Waiting Time Between Deaths (Table 6; Figure 11)</h3>
<div class="formula-box">
    <b>Formula:</b> P(T &le; t) = 1 &minus; e<sup>&minus;&lambda;t</sup> &nbsp;&nbsp;|&nbsp;&nbsp; <b>Mean Inter-Arrival Time:</b> &mu; = 1 / &lambda;<br/>
    &bull; <b>National (&lambda; = 4.28/day):</b> &mu; = 1/4.28 = 0.2336 days = <b>5.61 hours</b>; P(T &lt; 6 hrs) = 1 &minus; e<sup>&minus;4.28(6/24)</sup> = <b>65.70%</b><br/>
    &bull; <b>Dhaka South DSCC (&lambda; = 1.76/day):</b> &mu; = <b>13.64 hrs</b> vs. <b>Dhaka North DNCC (&lambda; = 0.64/day):</b> &mu; = <b>37.50 hrs</b> (2.75&times; slower)
</div>
<div class="why-box">
    <b>Why we used Exponential right after Poisson:</b><br/>
    They are <b>mathematical twins</b>: if event <i>counts</i> per day follow Poisson(&lambda;), the continuous <i>waiting time</i> between consecutive events follows Exponential(&lambda;). Translating "&lambda; = 4.28/day" into "<b>one death every 5.61 hours nationally, and 2.75&times; faster in DSCC than DNCC</b>" makes the severity immediately understandable to hospital administrators.
</div>

<h3>5.3 Binomial Distribution — Binary Risk Scenarios (Table 7; Figure 12)</h3>
<div class="formula-box">
    <b>Formula:</b> P(X = k) = C(n, k) &middot; p<sup>k</sup> &middot; (1 &minus; p)<sup>n&minus;k</sup> &nbsp;&nbsp;|&nbsp;&nbsp; E(X) = n&middot;p &nbsp;&nbsp;|&nbsp;&nbsp; SD = &radic;(n&middot;p&middot;(1&minus;p))<br/>
    &bull; <b>Scenario 1 (Dhaka Share):</b> n = 10 deaths, p = 60/107 = 0.5607 &rarr; E(X) = <b>5.61</b>, P(X &ge; 5) = <b>76.08%</b><br/>
    &bull; <b>Scenario 2 (District Spread):</b> n = 10 districts, p = 19/64 = 0.2969 &rarr; E(X) = <b>2.97</b>, P(X &ge; 3) = <b>60.88%</b><br/>
    &bull; <b>Scenario 3 (Weekly Surge Days):</b> n = 7 days, p = 10/25 = 0.4000 &rarr; E(X) = <b>2.80</b>, P(X &ge; 3) = <b>58.01%</b>
</div>
<div class="why-box">
    <b>Why we used Binomial for these 3 questions:</b><br/>
    Whenever you have a <b>fixed number of independent trials (n)</b> and each trial has a <b>Yes/No outcome</b> with probability <i>p</i> (e.g., "Is this death in Dhaka?" or "Is this day a surge day with &ge;5 deaths?"), the Binomial distribution is the exact tool. It tells planners to expect <b>~3 high-mortality surge days every week</b> (58.01% chance of &ge;3).
</div>

<h1>3. Glossary of Key Statistical Methods &amp; Terms</h1>
<table class="data">
    <tr>
        <th style="width:24%;">Term / Method</th>
        <th style="width:42%;">Plain-English Definition</th>
        <th style="width:34%;">How It Appears in Your Report</th>
    </tr>
    <tr>
        <td><b>Qualitative Variable</b></td>
        <td>Non-numeric category or label (nominal/ordinal) that classifies observations into groups.</td>
        <td>Division (8), District/Zilla (64), Hospital Sector (Govt/Private), City Zone (DSCC/DNCC).</td>
    </tr>
    <tr>
        <td><b>Quantitative Variable</b></td>
        <td>Numeric measurement or count on which arithmetic (mean, variance) is meaningful.</td>
        <td>Daily deaths per day (25 days) and 25-day total deaths per Zilla (0 to 60).</td>
    </tr>
    <tr>
        <td><b>Frequency (f) &amp; Relative Frequency (rf)</b></td>
        <td><i>f</i> is the raw count; <i>rf = f / n</i> is the proportion (0 to 1); <i>%rf = rf &times; 100%</i> is the percentage share.</td>
        <td>Tables 1, 1B, 2, and 3 (e.g., Dhaka = 60 deaths, rf = 0.5607, %rf = 56.07%).</td>
    </tr>
    <tr>
        <td><b>Cumulative Frequency</b></td>
        <td>Running total of frequencies up to and including a given class interval.</td>
        <td>Table 3 &amp; Figure 8 (Ogive): jumps from 0 &rarr; 47 (43.93%) &rarr; 107 (100.00%).</td>
    </tr>
    <tr>
        <td><b>Class Width, Midpoint &amp; True Boundaries</b></td>
        <td>Equal span of each interval (w = 13), center value ((lo+hi)/2), and continuous edges (&plusmn;0.5) so histogram bars touch.</td>
        <td>Section 3: 5 intervals (0–12 to 52–64), midpoints 6..58, boundaries -0.5..64.5.</td>
    </tr>
    <tr>
        <td><b>Bar Chart vs. Histogram</b></td>
        <td>Bar charts have <b>gaps</b> (separate qualitative categories); Histograms have <b>touching bars</b> (continuous quantitative intervals).</td>
        <td>Figures 2 &amp; 3 (Bar Charts) vs. Figure 6 (Histogram).</td>
    </tr>
    <tr>
        <td><b>Frequency Polygon &amp; Ogive</b></td>
        <td>Polygon = line connecting class midpoints (anchored at 0); Ogive = rising cumulative curve over upper class boundaries.</td>
        <td>Figure 7 (U-shaped polygon) &amp; Figure 8 (step-plateau-jump ogive).</td>
    </tr>
    <tr>
        <td><b>Mean, Median (Q2) &amp; Mode</b></td>
        <td>Mean = arithmetic average; Median = middle value (50th percentile); Mode = most frequent value.</td>
        <td>Daily National: Mean = 4.28, Median = 3.00, Mode = 3 (7 days). 64 Zillas: Mean = 1.67, Median = 0, Mode = 0.</td>
    </tr>
    <tr>
        <td><b>Quartiles (Q1, Q3) &amp; IQR</b></td>
        <td>Q1 = 25th percentile, Q3 = 75th percentile; IQR = Q3 &minus; Q1 measures the middle 50% spread (resistant to outliers).</td>
        <td>Daily National IQR = 3.00 (3 to 6); 64 Zillas IQR = 1.00 (0 to 1).</td>
    </tr>
    <tr>
        <td><b>Variance (s&sup2;) &amp; Std. Dev. (s)</b></td>
        <td>Average squared deviation from the mean (s&sup2;) and its square root (s) in original units (deaths).</td>
        <td>Daily National: s&sup2; = 5.04, s = 2.25 deaths. 64 Zillas: s&sup2; = 58.51, s = 7.65 deaths.</td>
    </tr>
    <tr>
        <td><b>Coeff. of Variation (CV)</b></td>
        <td>Relative spread: (s / Mean) &times; 100%. Lets you compare variability across datasets with different means.</td>
        <td>Daily National CV = 52.5% (moderate) vs. 64 Zillas CV = 457.5% (extreme inequality).</td>
    </tr>
    <tr>
        <td><b>Skewness &amp; Outliers</b></td>
        <td>Positive skewness (&gt;0) means a long right tail (Mean &gt; Median). Outliers exceed Q3 + 1.5 &times; IQR.</td>
        <td>64 Zillas Skewness = 7.30; Dhaka (60) sits far above the 2.50 upper fence (Fig 9).</td>
    </tr>
    <tr>
        <td><b>VMR (Variance-to-Mean Ratio)</b></td>
        <td>Ratio s&sup2; / &lambda;. For a true Poisson process, VMR &approx; 1.0 (VMR &gt;&gt; 1 means overdispersion).</td>
        <td>National VMR = 1.18, Dhaka = 1.15, Outside = 0.90 &rarr; confirms Poisson fit!</td>
    </tr>
    <tr>
        <td><b>PMF vs. CDF</b></td>
        <td>PMF gives exact discrete probability P(X = k); CDF gives cumulative probability P(X &le; x) or P(T &le; t).</td>
        <td>Poisson &amp; Binomial plots (Figs 10, 12) show PMFs; Exponential plot (Fig 11) shows CDFs.</td>
    </tr>
</table>

<h1>4. Viva &amp; Presentation Q&amp;A Cheat Sheet</h1>

<div class="qa-box">
    <div class="qa-q">Q1: Why does your report analyze Dengue Deaths when the assignment outline says "Dengue Cases"?</div>
    <div><b>Answer:</b> Our verified DGHS dataset for Nov 1–25, 2026 specifically tracks daily confirmed dengue-attributed deaths (n = 107). We transparently noted this in Section 1 and followed every single table, chart, and statistical requirement of the outline using exact death counts.</div>
</div>

<div class="qa-box">
    <div class="qa-q">Q2: Why did you use a Pie Chart for Divisions (Fig 1) instead of Districts, and why add a DSCC vs. DNCC Pie Chart (Fig 5)?</div>
    <div><b>Answer:</b> Pie charts only stay readable with a few categories, so we used the 8 Divisions as required by the outline and used a ranked Bar Chart with a zoomed inset for the 19 affected districts. Since Dhaka alone holds 56.07% of national deaths, adding Figure 5 (DSCC 73.33% vs. DNCC 26.67%) pinpoints which half of Dhaka carries the heaviest fatal load.</div>
</div>

<div class="qa-box">
    <div class="qa-q">Q3: Why are the three middle intervals (13–25, 26–38, 39–51) empty in your Histogram and Table 3?</div>
    <div><b>Answer:</b> The outline requires 5 equal-width intervals across all 64 Zillas (Min = 0, Max = 60, so width = 13). The empty middle classes reflect a real epidemiological gap: Chattogram is #2 with 10 deaths, while Dhaka is #1 with 60 deaths — no district falls between 11 and 59.</div>
</div>

<div class="qa-box">
    <div class="qa-q">Q4: How do you prove statistically that Dhaka is an outlier?</div>
    <div><b>Answer:</b> Across all 64 Zillas, Q1 = 0, Median = 0, and Q3 = 1, giving IQR = 1. By Tukey's rule, the upper outlier fence is Q3 + 1.5 &times; IQR = 2.50 deaths. Dhaka's 60 deaths is 24&times; higher than the fence, driving Skewness to 7.30 and CV to 457.5% (visualized in Figure 9).</div>
</div>

<div class="qa-box">
    <div class="qa-q">Q5: Why did you choose Poisson, Exponential, and Binomial — and how do they connect?</div>
    <div><b>Answer:</b> Daily deaths are rare discrete counts per fixed day with VMR = 1.18 &approx; 1, which is the exact mathematical condition for a <b>Poisson</b> process (&lambda; = 4.28/day). The waiting time between consecutive Poisson events automatically follows an <b>Exponential</b> distribution (&mu; = 1/&lambda; = 5.61 hours). Finally, fixed-trial yes/no risk questions (like surge days in a 7-day week) follow a <b>Binomial</b> distribution.</div>
</div>

<div class="qa-box">
    <div class="qa-q">Q6: What is the single biggest public-health takeaway from your entire assignment?</div>
    <div><b>Answer:</b> Dengue mortality in November 2026 is not evenly spread — 95% of Dhaka deaths occur in Government Hospitals, 73.33% inside Dhaka South (DSCC), with a death occurring every 5.61 hours nationwide and ~3 surge days expected per week. Focusing ICU capacity, referral triage, and fluid/platelet supplies on major DSCC public medical colleges (DMCH, Mugda, Mitford) gives the highest life-saving impact.</div>
</div>

</body>
</html>
"""


def build_pdf():
    html_tmp = OUT_PDF + ".tmp.html"
    raw_tmp = OUT_PDF + ".raw.pdf"
    with open(html_tmp, "w", encoding="utf-8") as f:
        f.write(HTML)

    file_url = "file:///" + html_tmp.replace("\\", "/")
    cmd = [
        EDGE_EXE,
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={raw_tmp}",
        file_url,
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
    if res.returncode != 0 or not os.path.exists(raw_tmp):
        raise RuntimeError(f"Edge PDF render failed: {res.stderr}")

    # Stamp clean running headers & footers with total page count
    doc = pymupdf.open(raw_tmp)
    total_pages = len(doc)
    for idx, page in enumerate(doc, start=1):
        w = page.rect.width
        h = page.rect.height
        if idx > 1:
            page.draw_line(pymupdf.Point(40, 32), pymupdf.Point(w - 40, 32), color=(0.80, 0.84, 0.88), width=0.6)
            page.insert_text(
                pymupdf.Point(40, 27),
                "STA102 Assignment Explainer & Viva Guide  |  Bangladesh Dengue Mortality (Nov 1-25, 2026)",
                fontsize=7.8, fontname="helv", color=(0.39, 0.45, 0.55),
            )
        page.draw_line(pymupdf.Point(40, h - 34), pymupdf.Point(w - 40, h - 34), color=(0.80, 0.84, 0.88), width=0.6)
        page.insert_text(
            pymupdf.Point(40, h - 22),
            "Group: Standard Deviants  |  Source: sta102 Assignment.docx & DGHS Surveillance Data",
            fontsize=7.8, fontname="helv", color=(0.39, 0.45, 0.55),
        )
        pg_txt = f"Page {idx} of {total_pages}"
        tw = pymupdf.get_text_length(pg_txt, fontname="helv", fontsize=7.8)
        page.insert_text(
            pymupdf.Point(w - 40 - tw, h - 22),
            pg_txt,
            fontsize=7.8, fontname="helv", color=(0.11, 0.21, 0.36),
        )

    doc.save(OUT_PDF, garbage=4, deflate=True)
    doc.close()
    for p in (html_tmp, raw_tmp):
        if os.path.exists(p):
            os.remove(p)
    print(f"Generated {OUT_PDF} ({total_pages} pages)")


if __name__ == "__main__":
    build_pdf()
