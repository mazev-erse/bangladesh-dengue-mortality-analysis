# Bangladesh Dengue Mortality Analysis (STA102 Project)

Statistical analysis, surveillance dataset compilation, automated reporting, and presentation materials examining daily Dengue mortality across Bangladesh based on official Directorate General of Health Services (DGHS) daily surveillance bulletins.

**Group:** Standard Deviants  
**Report:** [sta102 Assignment.pdf](sta102%20Assignment.pdf) | [sta102 Assignment.docx](sta102%20Assignment.docx)

---

## Key Findings (November 1–25, 2026)

| Metric | Value |
| --- | --- |
| **Observation Period** | November 1 – November 25, 2026 (25 days) |
| **Total National Deaths** | **107** |
| **Daily Mean (SD)** | **4.28** (±2.25) deaths/day |
| **Daily Median (IQR)** | **3.0** (3.0) deaths/day |
| **Daily Range (Min – Max)** | **1 – 8** deaths/day |
| **Dhaka Division Share** | **69 deaths (64.49%)** |
| **Dhaka Metropolitan Hospitals** | **60 deaths (56.07%)** |

### Mortality by Division (25-Day Total)

| Division | Deaths | Share (%) |
| --- | ---: | ---: |
| Dhaka | 69 | 64.49% |
| Chattogram | 11 | 10.28% |
| Mymensingh | 9 | 8.41% |
| Khulna | 9 | 8.41% |
| Barishal | 4 | 3.74% |
| Rajshahi | 3 | 2.80% |
| Rangpur | 1 | 0.93% |
| Sylhet | 1 | 0.93% |
| **Total** | **107** | **100.00%** |

---

## Report Preview

Full anonymized report: **[sta102 Assignment.pdf](sta102%20Assignment.pdf)** | **[sta102 Assignment.docx](sta102%20Assignment.docx)**

| Overview & Data Description (Page 1) | Division-Wise Distribution & Pie Chart (Page 3) |
| :---: | :---: |
| ![Report Page 1](assets/report_preview/page_01_overview.png) | ![Report Page 3](assets/report_preview/page_03_division_pie.png) |

| Dhaka Hospital Sector & Area Analysis (Page 5) | Grouped Quantitative Distribution & Histogram (Page 7) |
| :---: | :---: |
| ![Report Page 5](assets/report_preview/page_05_hospital_sector.png) | ![Report Page 7](assets/report_preview/page_07_histogram.png) |

<details>
<summary><strong>More Report Pages (Frequency Polygon, Box Plots, Poisson Modeling &amp; Summary)</strong></summary>

| Frequency Polygon & Ogive (Page 8) | Descriptive Statistics & Box Plots (Page 10) |
| :---: | :---: |
| ![Report Page 8](assets/report_preview/page_08_polygon_ogive.png) | ![Report Page 10](assets/report_preview/page_10_descriptive_stats.png) |

| Poisson Distribution Modeling (Page 11) | Summary & Key Findings (Page 13) |
| :---: | :---: |
| ![Report Page 11](assets/report_preview/page_11_poisson.png) | ![Report Page 13](assets/report_preview/page_13_summary.png) |

</details>

---

## Analysis Scope

1. **Data Description** — Source documentation (DGHS daily bulletins), study window, qualitative/quantitative variables, and hospital/district observation counts across all 8 divisions and 64 districts.
2. **Qualitative Data Analysis**
   - *District-wise & Division-wise:* Frequency tables, relative frequency distributions, district bar charts, and 8-division pie chart.
   - *Hospital & Dhaka Area Breakdown:* Government vs. Private hospitals, Dhaka District (outside DMA), and Dhaka South (DSCC) vs. Dhaka North (DNCC) zone comparison.
3. **Quantitative Data Analysis**
   - Grouped frequency distribution across 5 equal class intervals (`0–12`, `13–25`, `26–38`, `39–51`, `52–64`; class width = 13).
   - Histogram, frequency polygon, ogive (cumulative frequency curve), and descriptive statistics (mean, median, variance, standard deviation, quartiles, IQR, CV, skewness, kurtosis).

---

## Repository Structure

```text
.
├── Final_Dengue_Dataset_November_2026_Daily_Deaths.csv   # Final cleaned dataset (CSV)
├── Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx  # Final cleaned dataset (Excel)
├── Dengue_November_2026_Statistical_Analysis.xlsx        # Multi-sheet statistical workbook & dashboard
├── Dengue_November_2026_Charts.xlsx                      # Excel charts workbook
├── sta102 Assignment.docx                                # Final assignment report (Word)
├── sta102 Assignment.pdf                                 # Final assignment report (PDF)
├── STA102_Assignment_Complete_Explainer_and_Viva_Guide.pdf # Study & viva preparation guide
├── STA102_Dengue_Deaths_Presentation.pptx                # Project presentation slides
├── STA102_Presentation.pptx                              # Presentation deck
├── assets/report_preview/                                # Rendered PNG previews of the anonymized report
├── pdfs/                                                 # Raw DGHS daily surveillance PDFs (by date)
├── pdfs_indexed/                                         # Indexed DGHS surveillance PDFs
└── *.py                                                  # Python scripts for dataset, Excel, chart & report generation
```

### Key Python Scripts

| Script | Purpose |
| --- | --- |
| `build_full_dataset.py` | Compiles raw surveillance records into the structured dataset |
| `build_full_statistical_analysis.py` | Generates `Dengue_November_2026_Statistical_Analysis.xlsx` with KPI dashboard & formulas |
| `generate_charts_excel.py` | Generates `Dengue_November_2026_Charts.xlsx` |
| `generate_assignment_outline_report.py` | Generates the outline-aligned Word report with matplotlib visualizations |
| `generate_november_2026_word_report.py` | Generates the comprehensive November 2026 statistical Word report |
| `generate_study_guide_pdf.py` | Generates `STA102_Assignment_Complete_Explainer_and_Viva_Guide.pdf` |
| `test_stats_calculation.py` | Verifies national, divisional, and Dhaka hospital descriptive statistics |

---

## Reproducing the Analysis

### Prerequisites

- Python 3.10+
- Packages: `openpyxl`, `numpy`, `scipy`, `matplotlib`, `python-docx`, `reportlab`

```bash
pip install openpyxl numpy scipy matplotlib python-docx reportlab
```

### Run Verification & Generators

```bash
# Verify core statistical metrics
python test_stats_calculation.py

# Rebuild statistical Excel workbook and charts
python build_full_statistical_analysis.py
python generate_charts_excel.py

# Rebuild assignment report
python generate_assignment_outline_report.py
```

---

## Data Source

Daily Dengue Press Releases published by the **Directorate General of Health Services (DGHS)**, Ministry of Health and Family Welfare, Government of Bangladesh. Archived source bulletins are included in `pdfs/` and `pdfs_indexed/`.
