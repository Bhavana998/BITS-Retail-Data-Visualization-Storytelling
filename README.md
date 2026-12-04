# BITS Pilani Digital — Data Visualization & Storytelling (Assignment 1)
## From Raw Data to Business Decisions: BITS Retail Analytics (2024–2026)

This submission folder contains the complete, reproducible data pipeline, cleaned dataset, data-cleaning log, interactive Plotly + Streamlit dashboard, dashboard screenshots, and executive PDF report answering all five management questions.

---

## Folder Inventory

| File | Description |
| --- | --- |
| `Assignment_Report.pdf` | 6-page executive report covering Executive Summary, Approach, Data Preparation, Dashboard Findings (Q1–Q4), 4 Evidence-Based Insights, 2 Prioritized Recommendations (Q5), and Limitations/Conclusion. |
| `Interactive_Dashboard.py` | Interactive BI dashboard built with Python, Streamlit, and Plotly (Sections A–E with multi-select filters for Year, Region, Category, Subcategory, Customer Segment, Month, and a sensitivity toggle for `ORD-2026-0225`). |
| `Data_Preparation.py` | Reproducible Python ETL script integrating the 5 raw Excel workbooks, validating joins, standardizing labels, deriving business measures, and exporting the cleaned dataset and cleaning log. |
| `Cleaned_Integrated_Dataset.xlsx` | Integrated dataset (`1,310` unique transactions, `30` columns) with `Annual_KPI_Summary`, `Data_Dictionary`, and `Source_Student_Guide` tabs. |
| `Data_Cleaning_Log.xlsx` | Structured audit log (`CL-01` through `CL-07`), `Validation_Summary` reconciliation checks, and `Removed_Duplicate_Rows`. |
| `generate_report.py` | Reproducible script that verifies metrics from `Cleaned_Integrated_Dataset.xlsx`, embeds dashboard screenshots, and renders `Assignment_Report.pdf`. |
| `screenshots/` | High-resolution screenshots of all five dashboard sections (`01_Executive_Overview.png` through `05_Discount_Analysis.png`). |
| `requirements.txt` | Python package dependencies. |

---

## How to Run Locally

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Reproduce Data Preparation (Optional — Pre-generated Files Included)
Ensure the five raw source workbooks (`BITS_Retail_2024.xlsx`, `BITS_Retail_2025.xlsx`, `BITS_Retail_2026.xlsx`, `BITS_Retail_Master.xlsx`, `BITS_Retail_Student_Guide.xlsx`) are in the parent directory (or the same directory), then run:
```bash
python Data_Preparation.py
```
This regenerates `Cleaned_Integrated_Dataset.xlsx` and `Data_Cleaning_Log.xlsx`.

### 3. Launch the Interactive Dashboard
From inside `BITS_Retail_Assignment_Submission`:
```bash
streamlit run Interactive_Dashboard.py
```
Open the local URL displayed in your terminal (typically `http://localhost:8501`).
# Live demo link: https://bhavana998-bits-retail-data-visual-interactive-dashboard-klpipo.streamlit.app/

---

## Key Verified Metrics Summary (2024–2026)

- **Raw Rows → Clean Unique Orders:** `1,316` raw rows → `6` exact duplicates removed → **`1,310` unique transactions** (`3,596` units sold)
- **Master Join Match Rate:** `100%` (`0` unmatched `Product_ID` or `Customer_ID` keys)
- **Total Net Sales:** **₹3,52,15,016.82** (`₹3.52 Cr`)
- **Total Net Profit:** **₹58,02,471.12** (`₹58.02 L`) | **Overall Profit Margin:** **16.48%**
- **Annual Growth:** Sales grew **+49.04% YoY** in 2025 (`₹1.16 Cr`) and **+36.13% YoY** in 2026 (`₹1.58 Cr`); Profit grew **+94.35%** in 2025 and **+64.14%** in 2026.
