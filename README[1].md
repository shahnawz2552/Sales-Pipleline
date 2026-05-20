# 📊 Sales Data Cleaning & Analysis Pipeline

**Portfolio Project #1** — Automated data cleaning, visualization, and AI-powered insights.

## What This Does
- Ingests a messy sales CSV (320 rows, 585 missing values, 3 date formats, dirty text)
- Cleans and standardizes all data with Python + Pandas
- Generates 3 business charts with Matplotlib
- Calls Claude AI API to produce actionable business insights
- Exports a formatted Excel report (3 sheets) + professional PDF

## Results
| Metric | Raw Data | Clean Data |
|---|---|---|
| Rows | 320 | 285 |
| Missing values | 585 | 146 |
| Duplicate rows | 20 | 0 |
| Date formats | 3 mixed | 1 unified |

## Key Findings
1. **Electronics Dominates Revenue** — Electronics accounts for 37.8% of total revenue (₹3,045,409). Laptop is the single best-performing p...
2. **North Region Underperforms** — North region generates only ₹1,855,760 — 23.0% of total revenue — compared to South's ₹2,312,369. Th...
3. **Sales Concentration Risk** — Top sales rep Alice Johnson alone drives ₹1,891,429 in revenue. With 5 reps on the roster, this conc...

## Tech Stack
`Python` `Pandas` `Matplotlib` `OpenPyXL` `ReportLab` `Claude AI API`

## Files
| File | Description |
|---|---|
| `dirty_sales_data.csv` | Raw input (320 rows, messy) |
| `clean_sales.py` | Full cleaning + analysis pipeline |
| `Portfolio_Sales_Report.xlsx` | Clean data + KPIs + AI Insights (3 sheets) |
| `Portfolio_Sales_Report.pdf` | Formatted PDF report with charts |
| `chart1_monthly_trend.png` | Monthly revenue trend |
| `chart2_category_product.png` | Category & product breakdown |
| `chart3_region_reps.png` | Region & sales rep performance |

## How to Run
```bash
pip install pandas matplotlib openpyxl reportlab
python clean_sales.py
```

## Author
**Shahnawz Valvari** | MCA Graduate | Python · Data Automation · AI Integration  
[LinkedIn](#) · [Upwork](#)
