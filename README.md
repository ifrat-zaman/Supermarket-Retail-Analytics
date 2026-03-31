# 🛒 Supermarket Retail Analytics Pipeline

> Data Normalization, Feature Engineering & Sales Dashboard  
> **Data Period:** 01 Jul 2020 – 30 Jun 2023 | **Records:** 877,909 transactions | **Categories:** 6

---

## 📌 Overview

This project transforms raw multi-source retail data from a Chinese supermarket into a clean, analysis-ready dataset and an interactive Excel business intelligence dashboard. The pipeline processes ~900,000 transactions across a 3-year period, engineers financial features, and surfaces actionable insights across nine analytical dimensions.

**Dataset source:** [Supermarket Sales Data – Kaggle](https://www.kaggle.com/datasets/yapwh1208/supermarket-sales-data)

> ⚠️ **Note:** The raw sales file (`sales_raw.csv`) is not included in this repository due to file size constraints. Please download it directly from the Kaggle link above.

---

## 📊 Key Results

| Metric | Value |
|---|---|
| Total Revenue | ¥3,371,495 |
| Total Gross Profit | ¥1,244,369 |
| Avg Gross Margin | 36.9% |
| Total Qty Sold | 471,185 kg |
| Clean Transactions | 877,909 |
| Return Rate | 0.0% |
| Below-Cost Transactions | 12,648 (~1.4%) |

---

## 🗂️ Repository Structure

```
.
├── supermarket_pipeline.py     # Full 7-phase pipeline
├── catalog.csv                 # Product catalog (251 items)
├── loss_rate.csv               # Product shrinkage/loss rates
├── wholesale_prices.csv        # Daily wholesale prices (55,982 records)
├── sales_raw.csv               # ⚠️ NOT INCLUDED – download from Kaggle
└── output/
    ├── 1_cleaned_catalog.xlsx
    ├── 2_cleaned_loss_rate.xlsx
    ├── 3_cleaned_sales.xlsx
    ├── 4_cleaned_wholesale.xlsx
    ├── 5_merged_master.xlsx
    ├── 6_dashboard.xlsx
    └── pipeline_log.txt
```

---

## ⚙️ Pipeline Phases

The pipeline (`supermarket_pipeline.py`) runs in 7 sequential phases:

1. **Import & Inspection** — Load all CSVs, log row counts and null values, strip BOM characters
2. **Cleaning & Normalization** — Fix datetimes, remove zero/negative quantities, standardize categorical values, deduplicate
3. **Merging** — Sequential left-joins on `[Date, Item Code]`; forward-fill wholesale prices for missing delivery dates
4. **Feature Engineering** — Derive 11 financial/behavioral columns (see below)
5. **Analytics** — Build 9 pivot-style summary tables
6. **Dashboard** — Generate styled Excel workbook with KPI cards, bar chart, line chart, and insights sheet
7. **Export** — Save 5 cleaned Excel files, the dashboard, and a machine-readable pipeline log

### Engineered Features

| Column | Formula |
|---|---|
| Total Sales Value | Quantity × Unit Selling Price |
| Total Cost | Quantity × Wholesale Price |
| Gross Profit | Total Sales Value − Total Cost |
| Gross Margin (%) | (Gross Profit / Total Sales Value) × 100 |
| Profit per kg | Unit Selling Price − Wholesale Price |
| Return Flag | 1 if Return, else 0 |
| Discount Flag | 1 if Yes, else 0 |
| Day of Week / Month / Quarter / Year | Extracted from DateTime |

---

## 📦 Requirements

```
pandas
numpy
openpyxl
```

Install with:

```bash
pip install pandas numpy openpyxl
```

---

## 🚀 Usage

1. Clone this repository
2. Download `sales_raw.csv` from [Kaggle](https://www.kaggle.com/datasets/yapwh1208/supermarket-sales-data) and place it in the project root
3. Run the pipeline:

```bash
python supermarket_pipeline.py
```

All outputs will be saved to the `output/` folder.

---

## 📈 Analytical Findings

### Category Performance
**Flower/Leaf Vegetables** is the top revenue and top margin category (¥1,079,652 revenue; 39.6% avg margin). **Aquatic Tuberous Vegetables** has the lowest average margin at 30.2% and the highest return rate — flagged for quality investigation.

### Discount Effectiveness
Discounted transactions show higher average quantity (0.67 kg vs. 0.53 kg) but significantly lower average margin (16.3% vs. 38.0%), suggesting volume uplift is coming at a substantial profitability cost.

### Quarterly Trends
Revenue peaks are visible in Q1 periods (likely driven by Chinese New Year demand). A general decline from 2020–2021 levels recovered by 2022–2023, with 2023Q1 reaching ¥340,316.

---

## ⚠️ Limitations

- No customer identifiers — analysis is transaction-level only; no basket or lifetime value metrics
- Wholesale prices are per delivery date; forward-fill imputation introduces approximation for off-delivery days
- 12,648 negative-margin transactions are retained and flagged but cannot be definitively explained without a promotions table
- No store-level data; all figures are aggregate across all locations
- Excel dashboard is a point-in-time snapshot; not auto-refreshing

---

## 👤 Author

**Ifrat Zaman**  
Report Date: 31 March 2026
