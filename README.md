# Pune Real Estate Price & Sales Analysis

![Dashboard](images/dashboard.png)

> **Data note:** the dataset in this repo is **simulated**. Locality price levels are calibrated to approximate Pune market ranges, but individual listings are randomly generated (`scripts/01_generate_raw_data.py`). Findings describe this dataset, not the live market. The pipeline is built so a real listings export (Kaggle, 99acres, MagicBricks) can be dropped into `data/raw/` and re-run.

## Problem statement
Home buyers, developers and marketers in Pune need to know which areas are expensive, which offer value, and how size, BHK and possession status affect price. This project cleans a messy listings dataset and answers those questions in an interactive Excel dashboard.

## Questions answered
1. Which Pune localities are most expensive, and which are best value (₹/sqft)?
2. How does price per sqft change with home size?
3. Is a 3 BHK worth more than a 2 BHK in every locality?
4. Do ready-to-move homes cost more than under-construction ones?
5. How are listings spread across budget bands?

## Key insights
- Premium belt: Koregaon Park (₹17,414/sqft) and Model Colony (₹14,230/sqft) are the priciest localities; Wagholi is the most affordable at ₹5,171/sqft, a 3.4x gap.
- IT-corridor value: among the big IT hubs, Hadapsar (₹6,992/sqft) is far cheaper than Baner (₹10,802/sqft), a candidate for best value near jobs.
- A 3 BHK costs more than a 2 BHK in 25 of 25 localities, with a median premium of 64%.
- Under-construction homes average ₹8,165/sqft versus ₹9,001/sqft for ready-to-move, a 9.3% discount.
- Price per sqft is lowest for mid-size homes (600-900 sqft at ₹8,362) and highest for luxury homes (Above 2200 sqft at ₹9,498); compact homes under 600 sqft also carry a premium (₹8,930).
- Property type matters: penthouses average ₹10,883/sqft versus ₹8,511 for apartments; builder floors are cheapest at ₹8,104.
- Market depth: 61% of listings are priced under ₹1 Cr, so mid-budget supply dominates.

## Data cleaning (6,130 raw rows → 5,681 clean rows)
| Step | Count |
|---|---|
| Duplicate listings removed | 230 |
| Locality spellings standardised (Hinjawadi → Hinjewadi etc.) | 650 |
| Rows dropped for missing price / area / locality (not imputed) | 199 |
| Outliers removed (area and ₹/sqft rules) | 20 |
| Possession missing → "Not Specified" | 59 |

Also: area text ("1,200 sqft") → number; price text ("1.25 Cr", "85 Lac") → ₹ Lakh; "2BHK"/"2 bhk" → "2 BHK"; derived Price_per_sqft, Area_Group and Budget_Band.

## Dashboard features
- 4 KPI cards, 5 charts and an insights panel
- 3 dropdown filters (BHK, property type, possession) that drive every KPI and chart through formulas (`COUNTIFS`, `AVERAGEIFS`, `INDEX/MATCH`)
- Top-15 locality chart re-ranks itself when filters change
- Sheets: Dashboard, Pivots, Insights, Cleaning_Log, Data

## Tools
Excel (formulas, charts, data validation), Python (pandas, openpyxl), SQL.

## Repository structure
```
├── README.md
├── requirements.txt
├── data/raw/pune_housing_raw.csv
├── data/cleaned/pune_housing_cleaned.csv, cleaning_log.json
├── dashboard/Pune_Real_Estate_Dashboard.xlsx
├── images/dashboard.png
├── scripts/01_generate_raw_data.py, 02_clean_data.py, 03_build_dashboard.py
└── sql/analysis_queries.sql
```

## How to run
```bash
pip install -r requirements.txt
python scripts/01_generate_raw_data.py   # skip if using real data
python scripts/02_clean_data.py
python scripts/03_build_dashboard.py
```
Or just open `dashboard/Pune_Real_Estate_Dashboard.xlsx` in Excel and use the yellow dropdowns.

## Next steps
Swap in live listings data, add a rent-vs-buy view, and build a Power BI version.
