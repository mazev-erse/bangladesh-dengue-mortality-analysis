import openpyxl
import numpy as np
from scipy import stats

wb = openpyxl.load_workbook('Final_Dengue_Dataset_November_2026_Daily_Deaths.xlsx')
ws = wb.active

# Days 1 to 25
dates = [f'2026-11-{d:02d}' for d in range(1, 26)]
days_cols = [4 + d for d in range(1, 26)]

# Extract National daily deaths
national_daily = [sum(ws.cell(r, c).value or 0 for r in range(3, 150)) for c in days_cols]

# Extract Dhaka hospitals daily deaths (rows 3 to 78)
dhaka_hosp_daily = [sum(ws.cell(r, c).value or 0 for r in range(3, 79)) for c in days_cols]

# Extract Dhaka division outside hospitals (rows 79 to 91)
dhaka_outside_daily = [sum(ws.cell(r, c).value or 0 for r in range(79, 92)) for c in days_cols]

# Extract Dhaka division total
dhaka_div_daily = [dhaka_hosp_daily[i] + dhaka_outside_daily[i] for i in range(25)]

# Extract all 8 divisions daily deaths:
# Mymensingh: 93 to 96
mym_daily = [sum(ws.cell(r, c).value or 0 for r in range(93, 97)) for c in days_cols]
# Chattogram: 98 to 108
ctg_daily = [sum(ws.cell(r, c).value or 0 for r in range(98, 109)) for c in days_cols]
# Khulna: 110 to 119
khu_daily = [sum(ws.cell(r, c).value or 0 for r in range(110, 120)) for c in days_cols]
# Rajshahi: 121 to 128
raj_daily = [sum(ws.cell(r, c).value or 0 for r in range(121, 129)) for c in days_cols]
# Rangpur: 130 to 137
ran_daily = [sum(ws.cell(r, c).value or 0 for r in range(130, 138)) for c in days_cols]
# Barishal: 139 to 144
bar_daily = [sum(ws.cell(r, c).value or 0 for r in range(139, 145)) for c in days_cols]
# Sylhet: 146 to 149
syl_daily = [sum(ws.cell(r, c).value or 0 for r in range(146, 150)) for c in days_cols]

print("National daily:", national_daily)
print("Dhaka div daily:", dhaka_div_daily)
print("Dhaka hosp daily:", dhaka_hosp_daily)

# Compute basic stats for National
def calc_stats(series):
    arr = np.array(series, dtype=float)
    n = len(arr)
    mean = np.mean(arr)
    median = np.median(arr)
    std = np.std(arr, ddof=1)
    var = np.var(arr, ddof=1)
    se = std / np.sqrt(n)
    q1 = np.percentile(arr, 25)
    q3 = np.percentile(arr, 75)
    iqr = q3 - q1
    cv = (std / mean) * 100 if mean != 0 else 0
    sk = stats.skew(arr, bias=False)
    kt = stats.kurtosis(arr, bias=False)
    return {
        'n': n, 'sum': int(np.sum(arr)), 'mean': mean, 'median': median,
        'std': std, 'var': var, 'se': se, 'min': int(np.min(arr)),
        'max': int(np.max(arr)), 'range': int(np.max(arr) - np.min(arr)),
        'q1': q1, 'q3': q3, 'iqr': iqr, 'cv': cv, 'skew': sk, 'kurt': kt
    }

print("\nNational Daily Stats:", calc_stats(national_daily))
print("Dhaka Div Stats:", calc_stats(dhaka_div_daily))
print("Dhaka Hospitals Stats:", calc_stats(dhaka_hosp_daily))

# Check division totals
div_totals = {
    'Dhaka': sum(dhaka_div_daily),
    'Mymensingh': sum(mym_daily),
    'Chattogram': sum(ctg_daily),
    'Khulna': sum(khu_daily),
    'Rajshahi': sum(raj_daily),
    'Rangpur': sum(ran_daily),
    'Barishal': sum(bar_daily),
    'Sylhet': sum(syl_daily)
}
print("\nDivision 25-day totals:", div_totals)
print("Sum of divisions:", sum(div_totals.values()))
