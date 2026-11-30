# UPI Transaction Analysis (Jun 2021 to Oct 2026)

An end-to-end analysis of India's UPI payments using public NPCI statistics: data cleaning in Python, a SQL star schema, and a 3-page Power BI dashboard.

> Independent analysis of public NPCI data. Not affiliated with or endorsed by NPCI.

## Business questions
1. How fast is UPI growing, and is growth slowing?
2. Are payments getting larger or smaller?
3. Who is winning and losing market share, and is the market becoming more or less concentrated?

## Key findings
| Finding | Result |
|---|---|
| Volume growth | **9.1x** in 65 months (2,808 Mn in Jun 2021 to 25,467 Mn in Oct 2026) |
| Growth rate | YoY growth is **23.0%** (Oct 2026), down from about **84%** (2022 average) |
| Average ticket size | Fell **37%**, from ₹1,950 to ₹1,238 |
| Top-2 app share | PhonePe + Google Pay fell from **81.9% to 77.4%** (Oct 2025 to Oct 2026) |
| Share movers | Navi **+2.2 pts**, Paytm +0.6 pts, PhonePe -1.2 pts, Google Pay **-3.3 pts** |
| Concentration (HHI) | Down **8.7%** (3,485 to 3,182) but still above the 2,500 "highly concentrated" level |

## Dashboard
| Overview | App Market Share | Insights |
|---|---|---|
| ![Overview](dashboard/screenshots/overview.png) | ![App Market Share](dashboard/screenshots/app_market_share.png) | ![Insights](dashboard/screenshots/insights.png) |

Full export: [`dashboard/upi_dashboard.pdf`](dashboard/upi_dashboard.pdf). Power BI file: `dashboard/upi_dashboard.pbix`.
## Data
| Dataset | Source | Coverage |
|---|---|---|
| Monthly UPI statistics | NPCI, UPI Monthly Product Statistics | Jun 2021 to Oct 2026 (65 months) |
| App-wise statistics | NPCI, UPI Ecosystem Statistics (UPI Applications) | Sep 2025 to Oct 2026 (14 months, 112 apps) |

## Method
1. **Load and clean (Python, pandas).** Combined the yearly NPCI Excel files, stripped Indian-style number formatting, and dropped the partial current month.
2. **Data-quality checks.**
   - A completeness check found **8 of 65 months missing** from NPCI's downloadable files (April and May of 2022 to 2025). They were recovered from the NPCI website table and labelled `NPCI website (manual)` in the data.
   - Recent app files added an "On-us" column block, which moved the Total columns. The loader finds the Total column by its header, so all 14 files load correctly.
   - App totals were reconciled to NPCI's headline totals: **0.5% to 0.7%** below from Mar 2026, and **1.8% to 2.5%** below from Sep 2025 to Feb 2026.
3. **SQL star schema (SQLite).** Two fact tables (`fact_upi_monthly`, `fact_upi_app`) and two dimensions (`dim_date`, `dim_app`). Queries use joins, conditional aggregation and a `LAG()` window function. Results were cross-checked against pandas.
4. **Power BI.** Star-schema model with DAX measures for YoY growth, app share, share change vs the same month last year, Top-2 share and an HHI concentration index. Three pages: Overview, App Market Share, Insights.

## Limitations
- App shares are by **payer app**, not by merchant.
- App totals run 0.5% to 2.5% below NPCI's headline figure (NPCI notes the app table excludes some categories, such as cross-border).
- App-level data starts **Sep 2025**, so app charts are blank for earlier periods.
- The data shows **what changed, not why**. The causes of Navi's gain or Google Pay's decline are not tested here.
- On the Overview page, Total Value is shown in ₹ lakh crore.

## Repository structure
```
upi-market-analysis/
├── 01_clean_and_growth.ipynb             # cleaning, growth metrics, share analysis, SQL
├── upi-analytics-data-raw/               # NPCI files as downloaded
├── powerbi_data/                         # CSV exports of the 4 model tables
├── upi.db                                # SQLite star schema
├── upi_monthly.csv, upi_monthly_enriched.csv, upi_apps.csv   # cleaned data
├── manual_months.csv                     # 8 months recovered from the NPCI website
└── dashboard/                            # screenshots, PDF export and Power BI file
```

## Run it yourself
```
pip install pandas openpyxl notebook
jupyter notebook
```
Open `01_clean_and_growth.ipynb` and run the cells from top to bottom.

## Automation
`pipeline.py` refreshes the whole project with one command:

    python pipeline.py

It loads the NPCI files, runs 11 data-quality checks (no missing months, no nulls, month-on-month moves within 30%, app totals within 3% of NPCI's headline, and more), and **stops without writing anything if a check fails**. If everything passes, it rebuilds the SQLite star schema and the CSVs used by Power BI, in about 1.4 seconds.

NPCI's pages don't offer a direct download link, so new monthly files are added to `upi-analytics-data-raw/` by hand before running it.

## Roadmap
- Scheduled monthly run (GitHub Actions)

## Tools
Python (pandas), SQL (SQLite), Power BI (DAX, star schema), Figma (dashboard design)
