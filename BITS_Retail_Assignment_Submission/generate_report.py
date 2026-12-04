"""
Generates Assignment_Report.pdf for BITS Pilani Digital — Data Visualization & Storytelling
Assignment 1: From Raw Data to Business Decisions.

Reads verified metrics directly from Cleaned_Integrated_Dataset.xlsx and embeds
live screenshots from screenshots/ into a styled print HTML, rendered to PDF via Playwright.
"""

import base64
import subprocess
import sys
from pathlib import Path
import pandas as pd


def img_to_data_uri(path: Path) -> str:
    data = path.read_bytes()
    b64 = base64.b64encode(data).decode("ascii")
    return f"data:image/png;base64,{b64}"


def build_html(sub_dir: Path) -> str:
    df = pd.read_excel(sub_dir / "Cleaned_Integrated_Dataset.xlsx", sheet_name="Cleaned_Transactions")
    shots = sub_dir / "screenshots"

    # Compute exact verified numbers directly from Cleaned_Integrated_Dataset.xlsx
    tot_orders = len(df)
    tot_qty = int(df["Quantity"].sum())
    tot_sales = df["Sales"].sum()
    tot_profit = df["Profit"].sum()
    margin = tot_profit / tot_sales * 100
    avg_disc = df["Discount_Pct"].mean() * 100

    assert tot_orders == 1310
    assert tot_qty == 3596

    img_exec = img_to_data_uri(shots / "01_Executive_Overview.png")
    img_sales = img_to_data_uri(shots / "02_Sales_Performance.png")
    img_reg = img_to_data_uri(shots / "03_Regional_Performance.png")
    img_prod = img_to_data_uri(shots / "04_Product_Performance.png")
    img_disc = img_to_data_uri(shots / "05_Discount_Analysis.png")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<title>BITS Pilani Digital — Graded Assignment 1 Report</title>
<style>
  @page {{
    size: A4;
    margin: 10.5mm 12mm 12mm 12mm;
    @bottom-left {{
      content: "BITS Pilani Digital | Data Visualization & Storytelling — Assignment 1";
      font-family: 'Segoe UI', Arial, sans-serif;
      font-size: 7.5pt;
      color: #64748B;
    }}
    @bottom-right {{
      content: "Page " counter(page) " of " counter(pages);
      font-family: 'Segoe UI', Arial, sans-serif;
      font-size: 7.5pt;
      color: #64748B;
    }}
  }}
  @page :first {{
    @bottom-left {{ content: ""; }}
    @bottom-right {{ content: ""; }}
  }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: 'Segoe UI', 'Inter', Arial, sans-serif;
    font-size: 8.7pt;
    line-height: 1.36;
    color: #1E293B;
    margin: 0;
    padding: 0;
  }}
  .page-break {{ page-break-before: always; break-before: page; }}
  .avoid-break {{ page-break-inside: avoid; break-inside: avoid; }}

  /* Cover / Page 1 Header */
  .hero {{
    background: linear-gradient(135deg, #1B365D 0%, #0F2342 100%);
    color: #FFFFFF;
    padding: 16px 20px;
    border-radius: 7px;
    margin-bottom: 10px;
  }}
  .hero-kicker {{
    font-size: 8pt;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: #93C5FD;
    font-weight: 600;
    margin-bottom: 3px;
  }}
  .hero h1 {{
    font-size: 16.5pt;
    margin: 0 0 3px 0;
    line-height: 1.18;
  }}
  .hero-sub {{
    font-size: 9.2pt;
    color: #E2E8F0;
    margin: 0 0 8px 0;
  }}
  .meta-row {{
    display: flex;
    gap: 16px;
    font-size: 8pt;
    color: #CBD5E1;
    border-top: 1px solid rgba(255,255,255,0.18);
    padding-top: 6px;
  }}

  h2 {{
    font-size: 11.4pt;
    color: #1B365D;
    border-bottom: 1.8px solid #1B365D;
    padding-bottom: 2px;
    margin: 9px 0 5px 0;
  }}
  h3 {{
    font-size: 9.5pt;
    color: #0F172A;
    margin: 7px 0 3px 0;
  }}
  p {{ margin: 0 0 5px 0; }}
  ul {{ margin: 2px 0 5px 16px; padding: 0; }}
  li {{ margin-bottom: 2.5px; }}

  /* KPI Strip */
  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 7px;
    margin: 6px 0 8px 0;
  }}
  .kpi-box {{
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-top: 3px solid #1B365D;
    border-radius: 5px;
    padding: 6px 8px;
  }}
  .kpi-box.teal {{ border-top-color: #0D9488; }}
  .kpi-box.blue {{ border-top-color: #2563EB; }}
  .kpi-box.amber {{ border-top-color: #D97706; }}
  .kpi-lbl {{ font-size: 6.9pt; font-weight: 700; color: #64748B; text-transform: uppercase; }}
  .kpi-val {{ font-size: 11.5pt; font-weight: 700; color: #0F172A; margin: 1px 0; }}
  .kpi-note {{ font-size: 7pt; color: #475569; }}

  /* Tables */
  table {{
    width: 100%;
    border-collapse: collapse;
    margin: 4px 0 7px 0;
    font-size: 7.8pt;
  }}
  th {{
    background: #1B365D;
    color: #FFFFFF;
    text-align: left;
    padding: 4px 6px;
    font-weight: 600;
  }}
  td {{
    border-bottom: 1px solid #E2E8F0;
    padding: 3.5px 6px;
    vertical-align: top;
  }}
  tr:nth-child(even) td {{ background: #F8FAFC; }}
  .num {{ text-align: right; font-variant-numeric: tabular-nums; }}

  /* Callout boxes */
  .callout {{
    background: #EFF6FF;
    border-left: 3.5px solid #2563EB;
    padding: 5px 8px;
    border-radius: 0 4px 4px 0;
    margin: 5px 0 7px 0;
    font-size: 8.1pt;
  }}
  .callout.warn {{
    background: #FEF2F2;
    border-left-color: #DC2626;
  }}
  .callout.teal {{
    background: #F0FDFA;
    border-left-color: #0D9488;
  }}

  /* Figures */
  .fig-wrap {{
    border: 1px solid #CBD5E1;
    border-radius: 5px;
    padding: 4px;
    background: #FFFFFF;
    margin: 4px auto 6px auto;
    text-align: center;
    width: 88%;
  }}
  .fig-wrap.wide {{ width: 92%; }}
  .fig-wrap img {{
    width: 100%;
    height: auto;
    max-height: 84mm;
    object-fit: contain;
    display: block;
    margin: 0 auto;
    border-radius: 3px;
  }}
  .fig-cap {{
    font-size: 7.4pt;
    color: #475569;
    margin-top: 3px;
    text-align: left;
    padding: 0 3px;
  }}

  /* Insight & Recommendation Cards */
  .story-card {{
    border: 1px solid #CBD5E1;
    border-left: 4px solid #1B365D;
    border-radius: 5px;
    padding: 6px 9px;
    margin-bottom: 6px;
    background: #FFFFFF;
  }}
  .story-title {{
    font-weight: 700;
    font-size: 9.1pt;
    color: #1B365D;
    margin-bottom: 3px;
  }}
  .tag {{
    display: inline-block;
    font-size: 6.9pt;
    font-weight: 700;
    padding: 1px 5px;
    border-radius: 3px;
    background: #E2E8F0;
    color: #1E293B;
    margin-right: 4px;
    text-transform: uppercase;
  }}
  .tag.obs {{ background: #DBEAFE; color: #1E40AF; }}
  .tag.interp {{ background: #FEF3C7; color: #92400E; }}
  .tag.imp {{ background: #CCFBF1; color: #115E59; }}

  .rec-card {{
    border: 1px solid #94A3B8;
    border-top: 3.5px solid #0D9488;
    border-radius: 5px;
    padding: 7px 10px;
    margin-bottom: 7px;
    background: #F8FAFC;
  }}
  .rec-card h3 {{
    color: #0F172A;
    margin: 0 0 4px 0;
    font-size: 9.4pt;
  }}
  .two-col {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
  }}
</style>
</head>
<body>

<!-- ==================== PAGE 1: TITLE & EXECUTIVE SUMMARY ==================== -->
<div class="hero">
  <div class="hero-kicker">BITS Pilani Digital | Data Visualization &amp; Storytelling | Graded Assignment 1</div>
  <h1>From Raw Data to Business Decisions: BITS Retail Analytics (2024–2026)</h1>
  <div class="hero-sub">End-to-End Data Integration, Profitability Diagnostics, Interactive BI Dashboard &amp; Strategic Recommendations</div>
  <div class="meta-row">
    <span><strong>Assignment:</strong> Individual Graded Assignment (20 Marks)</span>
    <span><strong>Currency:</strong> INR (₹)</span>
    <span><strong>Dataset Scope:</strong> 1,310 Unique Orders (2024–2026)</span>
    <span><strong>Submission Date:</strong> 5 December 2026</span>
  </div>
</div>

<h2>1. Executive Summary</h2>
<p>
  This report analyzes three years of retail transaction data (2024–2026) across five regions, three product categories, and three customer segments to guide management decisions on revenue growth, regional profitability, product mix, and discounting discipline. After integrating the three annual order workbooks with Product and Customer master tables and resolving duplicate and label-quality issues, the clean dataset comprises <strong>{tot_orders:,} unique transactions</strong> and <strong>{tot_qty:,} units sold</strong>.
</p>

<div class="kpi-grid">
  <div class="kpi-box">
    <div class="kpi-lbl">Total Net Sales</div>
    <div class="kpi-val">₹3.52 Cr</div>
    <div class="kpi-note">₹{tot_sales:,.2f}</div>
  </div>
  <div class="kpi-box teal">
    <div class="kpi-lbl">Total Net Profit</div>
    <div class="kpi-val">₹58.02 L</div>
    <div class="kpi-note">₹{tot_profit:,.2f}</div>
  </div>
  <div class="kpi-box blue">
    <div class="kpi-lbl">Units Sold</div>
    <div class="kpi-val">{tot_qty:,}</div>
    <div class="kpi-note">2.75 units / order</div>
  </div>
  <div class="kpi-box teal">
    <div class="kpi-lbl">Profit Margin</div>
    <div class="kpi-val">{margin:.2f}%</div>
    <div class="kpi-note">12.14% → 19.09% YoY</div>
  </div>
  <div class="kpi-box amber">
    <div class="kpi-lbl">Avg Discount</div>
    <div class="kpi-val">{avg_disc:.2f}%</div>
    <div class="kpi-note">108 loss-making orders</div>
  </div>
</div>

<table>
  <thead>
    <tr>
      <th style="width:26%;">Management Question</th>
      <th style="width:74%;">Executive Answer &amp; Supporting Evidence</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><strong>Q1. Sales Trend &amp; Seasonality (2024–2026)</strong></td>
      <td>Net sales more than doubled (+102.9%), rising from <strong>₹77.92 L</strong> (2024) to <strong>₹1.16 Cr</strong> (2025, +49.0% YoY) and <strong>₹1.58 Cr</strong> (2026, +36.1% YoY). Clear Q4 seasonality: Q4 delivers 31.9%–35.1% of annual sales (peaking in Oct at ₹16.12 L/yr avg), while Q1 averages only 15.1%.</td>
    </tr>
    <tr>
      <td><strong>Q2. Regional Sales vs. Profitability</strong></td>
      <td><strong>West</strong> leads in Sales (₹1.06 Cr) and Profit (₹17.71 L), while <strong>Central</strong> ranks lowest in both (₹38.79 L Sales; ₹5.15 L Profit). Higher sales do <em>not</em> guarantee higher margin: <strong>North</strong> earns the highest margin (<strong>17.33%</strong> vs. West 16.76%), and Central lags at <strong>13.28%</strong> due to 11.90% avg discounting.</td>
    </tr>
    <tr>
      <td><strong>Q3. Category &amp; Subcategory Mix</strong></td>
      <td><strong>Technology</strong> generates 78.28% of sales (₹2.76 Cr) and 74.84% of profit (₹43.43 L) at 15.75% margin; <strong>Office Supplies</strong> contributes least (1.95% sales, ₹6.88 L) despite a 22.01% category margin. Top subcategory: <strong>Computers</strong> (₹1.40 Cr sales, ₹19.23 L profit). Lowest: <strong>Writing</strong> (₹60,792 sales, ₹10,360 profit) and <strong>Paper</strong> (11.84% margin; 71 loss orders).</td>
    </tr>
    <tr>
      <td><strong>Q4. Discounts, Sales &amp; Profitability</strong></td>
      <td>Discounts show <strong>no sales lift</strong> (Pearson r = -0.061) but a <strong>strong negative correlation with profit margin</strong> (r = -0.494; Spearman ρ = -0.559). Orders discounted &gt;20% (64 orders) yield a net <strong>-0.71% margin (-₹7,422 loss)</strong> with 34.4% loss-making orders, versus 23.80% margin at 0% discount.</td>
    </tr>
    <tr>
      <td><strong>Q5. Two Priority Actions</strong></td>
      <td><strong>(1) Enforce margin-aware discount guardrails</strong> (cap standard discounts at 10% on hardware and audit Central's &gt;15% discounting); <strong>(2) Address shipping-drag losses on low-ticket Office Supplies</strong> via a ₹1,000 free-shipping threshold / 4+ unit Paper bundles.</td>
    </tr>
  </tbody>
</table>

<div class="fig-wrap wide avoid-break" style="margin-top:8px;">
  <img src="{img_exec}" alt="Dashboard Executive Overview" style="max-height:74mm;" />
  <div class="fig-cap"><strong>Figure 1 (Dashboard Section A):</strong> Executive Overview showing headline KPIs, interactive multi-select sidebar filters, and the 36-month Net Sales, Net Profit, and Margin trajectory.</div>
</div>

<!-- ==================== PAGE 2: APPROACH & DATA PREPARATION ==================== -->
<div class="page-break"></div>
<h2>2. Business Questions &amp; Analysis Approach</h2>
<p>
  Per the assignment brief and <em>BITS_Retail_Student_Guide.xlsx</em>, all currency values are in <strong>INR (₹)</strong> and no precomputed sales or profit fields exist in the raw files. Every management question is mapped below to exact derived measures and analytical comparisons:
</p>

<table>
  <thead>
    <tr>
      <th>Question</th>
      <th>Relevant Business Measures</th>
      <th>Analytical Comparisons &amp; Visual Methods</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><strong>Q1 (Trends &amp; Seasonality)</strong></td>
      <td>Net Sales, Net Profit, Order Count, YoY Growth %, Monthly &amp; Quarterly Share %</td>
      <td>Annual bar comparisons, YoY growth bars, 12-month multi-year line overlay (Jan–Dec), and Q1–Q4 share comparison.</td>
    </tr>
    <tr>
      <td><strong>Q2 (Regional Performance)</strong></td>
      <td>Regional Net Sales, Net Profit, Profit Margin %, Average Discount %</td>
      <td>Sorted horizontal bars for Sales/Profit; Sales vs. Margin bubble quadrant chart to test volume-margin alignment.</td>
    </tr>
    <tr>
      <td><strong>Q3 (Product Portfolio)</strong></td>
      <td>Category &amp; Category–Subcategory Sales, Profit, Margin %, Loss-Order Count</td>
      <td>Grouped category bars; horizontal subcategory bars for Sales, Profit, Margin %, and shipping-drag loss counts.</td>
    </tr>
    <tr>
      <td><strong>Q4 (Discount Impact)</strong></td>
      <td>Discount %, Order Net Sales, Order Margin %, Discount-Band Margin &amp; Loss Rate</td>
      <td>Order-level scatter plots with linear OLS trendlines &amp; Pearson/Spearman correlations; 6-tier discount band breakdown.</td>
    </tr>
    <tr>
      <td><strong>Q5 (Management Actions)</strong></td>
      <td>Margin leakage by discount tier, Central vs. peers, shipping % of low-ticket sales</td>
      <td>Root-cause loss decomposition (excess discounts vs. shipping drag) to size feasible, high-ROI interventions.</td>
    </tr>
  </tbody>
</table>

<div class="callout">
  <strong>Derived Measure Formulas (from Student Guide definitions):</strong>
  <code>Gross_Sales = Quantity × Unit_Price</code> &nbsp;|&nbsp;
  <code>Net Sales (Sales) = Quantity × Unit_Price × (1 − Discount_Pct)</code> &nbsp;|&nbsp;
  <code>COGS = Quantity × Unit_Cost</code> &nbsp;|&nbsp;
  <code>Profit = Net Sales − COGS − Shipping_Cost</code> &nbsp;|&nbsp;
  <code>Profit Margin (%) = (Σ Profit / Σ Net Sales) × 100</code>.
</div>

<h2>3. Data Preparation, Integration &amp; Cleaning</h2>
<p>
  All preparation steps are reproducibly scripted in <code>Data_Preparation.py</code>, generating <code>Cleaned_Integrated_Dataset.xlsx</code> and <code>Data_Cleaning_Log.xlsx</code>. Schema verification confirmed identical 9-column structures across <code>Orders_2024</code> (362 rows), <code>Orders_2025</code> (442 rows), and <code>Orders_2026</code> (512 rows), yielding <strong>1,316 raw rows</strong> before cleaning. Master tables (<code>Product_Master</code>: 15 SKUs; <code>Customer_Master</code>: 220 customers) were validated for key uniqueness and joined via many-to-one left joins with <strong>100% match rate</strong> (0 unmatched keys).
</p>

<table>
  <thead>
    <tr>
      <th style="width:9%;">Log ID</th>
      <th style="width:19%;">Issue Identified</th>
      <th style="width:9%;" class="num">Affected</th>
      <th style="width:32%;">Action Taken &amp; Justification</th>
      <th style="width:31%;">Validation Outcome</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><strong>CL-01</strong></td>
      <td>6 exact duplicate rows (2 per year: ORD-2024/25/26-0036 &amp; -0171).</td>
      <td class="num">6</td>
      <td>Removed duplicate rows keeping first occurrence; Student Guide defines <code>Order_ID</code> as unique transaction ID.</td>
      <td>1,316 → <strong>1,310 unique orders</strong>; 100% Order_ID uniqueness verified.</td>
    </tr>
    <tr>
      <td><strong>CL-02</strong></td>
      <td>Inconsistent <code>Category</code> typos in Product_Master: <code>Tech</code> (P003), <code>Office Suply</code> (P012), <code>Office Suppllies</code> (P014).</td>
      <td class="num">280</td>
      <td>Standardized to 3 canonical categories (<code>Technology</code>, <code>Furniture</code>, <code>Office Supplies</code>); retained <code>Category_Raw</code> for audit.</td>
      <td>6 fragmented labels consolidated to 3 clean categories; 0 nulls.</td>
    </tr>
    <tr>
      <td><strong>CL-03</strong></td>
      <td>IEEE-754 binary float noise in <code>Discount_Pct</code> (e.g., <code>0.15000000000000002</code>, <code>0.16999999999999998</code>).</td>
      <td class="num">92</td>
      <td>Rounded <code>Discount_Pct</code> to 2 decimal places (preserved raw float in <code>Discount_Pct_Raw</code>).</td>
      <td>15 exact discount rates (0.00–0.35); max rounding delta &lt; 3e-17.</td>
    </tr>
    <tr>
      <td><strong>CL-04 / 05</strong></td>
      <td>Master join integrity, missing values, whitespace, and <code>YYYY-MM-DD</code> date/year alignment checks.</td>
      <td class="num">1,310</td>
      <td>Trimmed strings, parsed dates, validated <code>many_to_one</code> joins on <code>Product_ID</code> and <code>Customer_ID</code>.</td>
      <td>0 nulls, 0 unmatched keys, 0 invalid dates, 0 year mismatches.</td>
    </tr>
    <tr>
      <td><strong>CL-06</strong></td>
      <td>Price anomaly on <code>ORD-2026-0225</code> (West, P004 Monitor 24-inch, Qty 2): <code>Unit_Price = ₹55,564.33</code> (~4.4× P004 median ₹12,613).</td>
      <td class="num">1</td>
      <td><strong>Retained &amp; flagged</strong> (<code>Unit_Price Anomaly - Verify Source</code>). Not deleted/altered without ERP confirmation.</td>
      <td>Sensitivity quantified: 0.27% of total sales, 1.32% of profit; rankings unchanged.</td>
    </tr>
    <tr>
      <td><strong>CL-07</strong></td>
      <td>Bulk orders (30 orders with Qty 10–12), deep discounts (64 orders &gt;20%), &amp; 108 loss-making orders.</td>
      <td class="num">175</td>
      <td><strong>Retained &amp; tagged</strong> in <code>Data_Quality_Flag</code>. Proportional shipping &amp; economic drivers prove these are real orders.</td>
      <td>Arithmetic reconciliation error = 0.000000 across all 1,310 rows.</td>
    </tr>
  </tbody>
</table>

<!-- ==================== PAGE 3: FINDINGS Q1 & Q2 ==================== -->
<div class="page-break"></div>
<h2>4. Dashboard &amp; Visualization Findings</h2>

<h3>4.1 Management Question 1 — Sales Trajectory &amp; Seasonal Patterns (2024–2026)</h3>
<p>
  <strong>Observed Growth:</strong> Net sales expanded every year, surging <strong>+49.04% YoY</strong> from ₹77,92,247 (360 orders, 998 units) in 2024 to ₹1,16,13,237 (440 orders, 1,182 units) in 2025, and rising another <strong>+36.13% YoY</strong> to ₹1,58,09,533 (510 orders, 1,416 units) in 2026 (+102.89% cumulative growth; 42.44% CAGR). Net profit outpaced revenue growth—rising <strong>+94.35%</strong> in 2025 (₹18.39 L) and <strong>+64.14%</strong> in 2026 (₹30.18 L)—lifting company-wide profit margin from <strong>12.14%</strong> (2024) to <strong>15.83%</strong> (2025) and <strong>19.09%</strong> (2026) as average order size and higher-margin Monitor/Accessory mix improved while per-order shipping scaled sub-linearly.
</p>
<p>
  <strong>Seasonal Patterns:</strong> Across all three years, sales exhibit a pronounced <strong>Q4 festive/year-end peak</strong> and a <strong>Q1 trough</strong>. Q4 contributes <strong>35.1%</strong> (2024), <strong>31.9%</strong> (2025), and <strong>32.9%</strong> (2026) of annual revenue (33.1% overall), compared to just <strong>11.6%–16.6%</strong> in Q1 (15.1% overall). On 3-year monthly averages, <strong>October (₹16.12 L/yr)</strong>, <strong>September (₹13.55 L/yr)</strong>, and <strong>November (₹12.39 L/yr)</strong> are the top three months, whereas <strong>March (₹5.39 L/yr)</strong> and <strong>January (₹5.94 L/yr)</strong> are the weakest.
</p>

<div class="fig-wrap avoid-break">
  <img src="{img_sales}" alt="Dashboard Section B — Sales Performance" style="max-height:76mm;" />
  <div class="fig-cap"><strong>Figure 2 (Dashboard Section B):</strong> Annual Sales vs. Profit, YoY Growth (%), 12-Month Seasonality Overlay, and Quarterly Revenue Share confirming recurring Q4 peaks.</div>
</div>

<h3>4.2 Management Question 2 — Regional Performance &amp; Sales-Profitability Alignment</h3>
<div class="fig-wrap avoid-break">
  <img src="{img_reg}" alt="Dashboard Section C — Regional Performance" style="max-height:76mm;" />
  <div class="fig-cap"><strong>Figure 3 (Dashboard Section C):</strong> Regional Sales, Net Profit, Sales vs. Profit Margin (%) quadrant comparison, and performance table.</div>
</div>
<p>
  <strong>Highest &amp; Lowest Regions:</strong> <strong>West</strong> ranks #1 in both Net Sales (<strong>₹1,05,64,589</strong>; 30.00% share; 350 orders) and Net Profit (<strong>₹17,70,598</strong>; 30.51% share), followed closely by <strong>North</strong> (₹95,44,036 Sales; ₹16,53,761 Profit). <strong>Central</strong> ranks lowest in both Net Sales (<strong>₹38,78,710</strong>; 11.01% share; 147 orders) and Net Profit (<strong>₹5,15,172</strong>; 8.88% share), behind South (₹42.62 L Sales; ₹7.05 L Profit).
</p>
<p>
  <strong>Does higher sales always mean higher profitability? No.</strong> Although West leads in absolute rupee profit, <strong>North achieves the highest profit margin at 17.33%</strong> versus West's <strong>16.76%</strong> (and if the single price anomaly <code>ORD-2026-0225</code> is excluded, West's margin drops to <strong>16.18%</strong>, placing it 4th behind North, East 16.63%, and South 16.53%). Even more strikingly, in 2024 West led all regions in sales (₹23.10 L) yet posted the <em>lowest</em> regional margin (<strong>9.65%</strong>) due to heavy Laptop concentration, while South's 2026 margin hit <strong>20.73%</strong> on lower volume. Central suffers both the lowest volume and the worst margin (<strong>13.28%</strong>) because its average discount (<strong>11.90%</strong>) is ~3 percentage points above North (8.71%) and East (8.89%).
</p>

<!-- ==================== PAGE 4: FINDINGS Q3 & Q4 ==================== -->
<div class="page-break"></div>
<h3>4.3 Management Question 3 — Category &amp; Subcategory Contributions</h3>
<div class="fig-wrap avoid-break">
  <img src="{img_prod}" alt="Dashboard Section D — Product Performance" style="max-height:76mm;" />
  <div class="fig-cap"><strong>Figure 4 (Dashboard Section D):</strong> Category Sales &amp; Profit comparison alongside Category–Subcategory Net Sales, Net Profit, Profit Margin (%), and loss-order counts.</div>
</div>

<table>
  <thead>
    <tr>
      <th>Category / Key Subcategories</th>
      <th class="num">Orders</th>
      <th class="num">Units</th>
      <th class="num">Net Sales (₹)</th>
      <th class="num">Sales Share</th>
      <th class="num">Net Profit (₹)</th>
      <th class="num">Profit Share</th>
      <th class="num">Margin %</th>
      <th class="num">Loss Orders</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td><strong>Technology (Total)</strong></td>
      <td class="num">565</td><td class="num">1,569</td><td class="num">2,75,65,777</td><td class="num">78.28%</td><td class="num">43,42,748</td><td class="num">74.84%</td><td class="num">15.75%</td><td class="num">17</td>
    </tr>
    <tr>
      <td>&nbsp;&nbsp;• Computers (Highest overall)</td>
      <td class="num">102</td><td class="num">286</td><td class="num">1,39,89,539</td><td class="num">39.73%</td><td class="num">19,23,426</td><td class="num">33.15%</td><td class="num">13.75%</td><td class="num">8</td>
    </tr>
    <tr>
      <td>&nbsp;&nbsp;• Phones | Monitors | Tech Accessories</td>
      <td class="num">463</td><td class="num">1,283</td><td class="num">1,35,76,238</td><td class="num">38.55%</td><td class="num">24,19,322</td><td class="num">41.69%</td><td class="num">17.82%</td><td class="num">9</td>
    </tr>
    <tr>
      <td><strong>Furniture (Total)</strong></td>
      <td class="num">340</td><td class="num">930</td><td class="num">69,61,185</td><td class="num">19.77%</td><td class="num">13,08,307</td><td class="num">22.55%</td><td class="num">18.79%</td><td class="num">9</td>
    </tr>
    <tr>
      <td><strong>Office Supplies (Total)</strong></td>
      <td class="num">405</td><td class="num">1,097</td><td class="num">6,88,052</td><td class="num">1.95%</td><td class="num">1,51,416</td><td class="num">2.61%</td><td class="num">22.01%</td><td class="num">82</td>
    </tr>
    <tr>
      <td>&nbsp;&nbsp;• Paper (A4 Ream + Notebook Pack)</td>
      <td class="num">175</td><td class="num">521</td><td class="num">1,47,688</td><td class="num">0.42%</td><td class="num">17,481</td><td class="num">0.30%</td><td class="num">11.84%</td><td class="num">71</td>
    </tr>
    <tr>
      <td>&nbsp;&nbsp;• Writing (Lowest overall)</td>
      <td class="num">69</td><td class="num">156</td><td class="num">60,792</td><td class="num">0.17%</td><td class="num">10,360</td><td class="num">0.18%</td><td class="num">17.04%</td><td class="num">10</td>
    </tr>
  </tbody>
</table>

<p>
  <strong>Category &amp; Subcategory Summary:</strong> <strong>Technology</strong> contributes the most to both sales (78.28%) and profit (74.84%), driven by <strong>Computers</strong> (39.73% of sales, 33.15% of profit) and <strong>Phones</strong> (25.33% of sales, 21.56% of profit), though both earn compressed margins (~13.7%–14.0%). <strong>Office Supplies</strong> contributes least (1.95% of sales, 2.61% of profit), with <strong>Writing</strong> ranking lowest in both sales (₹60,792) and profit (₹10,360), followed by <strong>Paper</strong> (₹1.48 L sales, ₹17,481 profit, and the lowest margin of any subcategory at <strong>11.84%</strong> due to 71 loss-making orders). Notably, <strong>Technology | Accessories</strong> (28.29%), <strong>Furniture | Accessories</strong> (29.89%), and <strong>Monitors</strong> (23.49%) deliver the highest margins.
</p>

<h3>4.4 Management Question 4 — Relationship Between Discounts, Sales &amp; Profitability</h3>
<div class="fig-wrap avoid-break">
  <img src="{img_disc}" alt="Dashboard Section E — Discount Analysis" style="max-height:74mm;" />
  <div class="fig-cap"><strong>Figure 5 (Dashboard Section E):</strong> Order-level Discount (%) vs. Net Sales and Profit Margin (%) scatter plots alongside 6-tier Discount Band Profit, Margin, and Loss-Order Rate.</div>
</div>

<!-- ==================== PAGE 5: Q4 ANALYSIS & STORYTELLING INSIGHTS ==================== -->
<p>
  <strong>Discount vs. Sales:</strong> Across 1,310 orders, discounting produces <strong>no meaningful sales lift</strong> (Pearson <em>r</em> = −0.061; Spearman <em>ρ</em> = −0.021). Mean order net sales actually decline from <strong>₹30,287</strong> at 0% discount to <strong>₹24,402</strong> at 11%–15% and <strong>₹16,419</strong> at &gt;20% discount, indicating that higher discounts primarily erode realized unit price rather than stimulating larger order quantities.
</p>
<p>
  <strong>Discount vs. Profitability:</strong> Discounts exhibit a <strong>strong negative relationship with Profit Margin</strong> (Pearson <em>r</em> = −0.494; Spearman <em>ρ</em> = −0.559) and negative correlation with rupee Profit (<em>r</em> = −0.228). Moving from 0% discount to &gt;20% discount causes margin to collapse monotonically from <strong>23.80%</strong> (₹16.73 L profit, 1.7% loss orders) → <strong>20.39%</strong> (1%–5%) → <strong>15.64%</strong> (6%–10%) → <strong>13.84%</strong> (11%–15%) → <strong>4.27%</strong> (16%–20%, 19.4% loss orders) → <strong>−0.71%</strong> (&gt;20% discount: 64 orders yielding a <strong>−₹7,422 net loss</strong> and <strong>34.4% loss-making orders</strong>).
</p>

<h2>5. Evidence-Based Business Insights (Data-Driven Story)</h2>
<p>
  To maintain analytical rigor, each narrative below explicitly separates <em>observed data patterns</em> from <em>business interpretations</em> and connects directly to dashboard visuals.
</p>

<div class="story-card avoid-break">
  <div class="story-title">Insight 1: Scale Expansion Masks Margin Fragility in High-Ticket Technology &amp; Excess Discounting</div>
  <p>
    <span class="tag obs">Observation</span> In <strong>Dashboard Sections A, D &amp; E</strong>, <code>Computers</code> (Laptop 14-inch) and <code>Phones</code> (Smartphone) together generate <strong>65.06% of company sales (₹2.29 Cr)</strong> and <strong>54.71% of profit (₹31.75 L)</strong>, yet carry the thinnest margins in Technology (<strong>13.75%</strong> and <strong>14.03%</strong>). Meanwhile, 17 Technology orders (8 Computers, 9 Phones) discounted at an average of <strong>22.4%</strong> produced <strong>−₹75,493 in losses</strong>—88.2% of total gross-loss rupees across all 108 loss-making orders (e.g., <code>ORD-2024-0125</code>, 10 Laptops at 20% discount lost ₹29,307).
  </p>
  <p>
    <span class="tag interp">Interpretation</span> Because Laptop (₹42,000 cost vs. ~₹53,138 median price) and Smartphone (₹19,800 cost vs. ~₹25,516 median price) carry narrow pre-shipping gross margins (~19%–24%), any discount ≥20% pushes realized price below unit cost—and unlike lower-priced accessories, high ticket sizes amplify every percentage point of over-discounting into thousands of rupees of direct loss.
  </p>
  <p>
    <span class="tag imp">Implication</span> Management cannot apply uniform promotional discounts across categories; hardware requires strict discount ceilings while high-margin <code>Accessories</code> (28.5% margin) and <code>Monitors</code> (23.5%) should be bundled to preserve margin.
  </p>
</div>

<div class="story-card avoid-break">
  <div class="story-title">Insight 2: Central Region's Profitability Lag Is Driven by Unchecked Discounting, Not Weak Product Economics</div>
  <p>
    <span class="tag obs">Observation</span> <strong>Dashboard Section C</strong> shows <strong>Central</strong> trailing all regions in Sales (₹38.79 L), Profit (₹5.15 L), and Profit Margin (<strong>13.28%</strong> vs. 16.53%–17.33% across the other four regions). Central's average discount is <strong>11.90%</strong> (vs. 8.71% in North), with <strong>25.2%</strong> of Central orders discounted &gt;15% and <strong>14.3%</strong> discounted &gt;20% (nearly 4× the 3.7% rate in non-Central regions), resulting in a <strong>10.88% loss-order rate</strong>. Yet in 2026, when Central's high-ticket Laptop share moderated and overall company pricing firmed, Central's margin improved from 10.48% (2024) to <strong>17.33%</strong> (2026).
  </p>
  <p>
    <span class="tag interp">Interpretation</span> Central's historical profit deficit reflects commercial discounting behavior rather than structural unviability of its customer base (which mirrors the company-wide Consumer/Corporate/Small Business mix).
  </p>
  <p>
    <span class="tag imp">Implication</span> Aligning Central's discount governance with North (8.71% avg discount) offers an immediate margin recovery lever without requiring major capital expansion.
  </p>
</div>

<div class="story-card avoid-break">
  <div class="story-title">Insight 3: Shipping Economics Create a "Small-Basket Trap" in Office Supplies (Especially Paper)</div>
  <p>
    <span class="tag obs">Observation</span> <strong>Dashboard Section D</strong> highlights a paradox: <code>Office Supplies</code> posts the highest aggregate category margin (<strong>22.01%</strong>), yet accounts for <strong>82 of the company's 108 loss-making orders (75.9%)</strong>. Within Office Supplies, <strong>71 of 175 Paper orders (40.6%)</strong> and <strong>10 of 69 Writing orders</strong> lost money. Shipping consumes <strong>10.68%</strong> of Office Supplies sales (vs. 0.63% in Technology and 1.16% in Furniture). Specifically, 1-unit Paper orders (55 orders, avg shipping ₹143.27) lose <strong>−16.63% margin</strong> (−₹2,642 total), whereas ≥4-unit Paper orders earn <strong>15.4%–27.0% margin</strong> with near-zero losses. Notably, 55 of the 60 customers behind these negative Office Supplies orders also purchased high-ticket Technology or Furniture.
  </p>
  <p>
    <span class="tag interp">Interpretation</span> Flat-like per-transaction shipping expenses (₹88–₹448) exceed the ₹90–₹135 gross profit on single-unit Paper/Pen reorders, turning routine replenishment orders from otherwise valuable multi-category customers into fulfillment losses.
  </p>
  <p>
    <span class="tag imp">Implication</span> Management should restructure small-order fulfillment via minimum-basket thresholds or cross-category cart bundling rather than discontinuing Paper/Writing SKUs that serve active B2B and Consumer accounts.
  </p>
</div>

<div class="story-card avoid-break">
  <div class="story-title">Insight 4: Pronounced Q4 Festive Surge Concentrates Working-Capital &amp; Discount Risk in Oct–Nov</div>
  <p>
    <span class="tag obs">Observation</span> <strong>Dashboard Section B</strong> demonstrates that Q4 generates <strong>33.1% of 3-year sales</strong> (peaking every October at ₹11.79 L in 2024, ₹13.46 L in 2025, and ₹23.10 L in 2026), more than double Q1's 15.1% share. However, in 2024 and 2025, Q4 margins dipped below Q1/Q2 levels (e.g., 10.82% in 2024 Q4 and 14.17% in 2025 Q4 vs. 18.07% in 2025 Q1).
  </p>
  <p>
    <span class="tag interp">Interpretation</span> Demand is strongly seasonal around Q3-end/Q4 procurement and festive cycles, and historical Q4 volume surges have been partially accompanied by heavier promotional discounting.
  </p>
  <p>
    <span class="tag imp">Implication</span> Pre-positioning inventory for Sep–Nov demand while locking Q4 promotional caps protects peak-season cash flow and margin, as demonstrated by 2026 Q3–Q4 achieving 18.2%–20.5% margins.
  </p>
</div>

<!-- ==================== PAGE 6: RECOMMENDATIONS & LIMITATIONS ==================== -->
<h2>6. Prioritized Business Recommendations (Management Question 5)</h2>
<p>
  Based on quantified profit leakage and operational feasibility, management should prioritize the following <strong>two actions</strong>:
</p>

<div class="rec-card avoid-break">
  <h3>Priority Action 1: Enforce Margin-Aware Discount Guardrails &amp; Rebalance Central Region Pricing</h3>
  <ul>
    <li><strong>Identified Problem:</strong> Discounts above 15% fail to lift order value (<em>r</em> = −0.061) and destroy profitability (&gt;20% discount band yields −0.71% margin and 34.4% loss orders). Twenty-four deep-discount Technology &amp; Furniture orders caused <strong>−₹80,803</strong> in losses, and Central region's 11.90% average discount (14.3% of orders &gt;20%) depresses its margin to 13.28%.</li>
    <li><strong>Proposed Action:</strong> Implement tiered approval rules in the order system: (a) cap standard sales-rep discounts at <strong>10%</strong> for narrow-margin hardware (<code>Computers</code>, <code>Phones</code>, <code>Desks</code>, <code>Filing Cabinets</code>); (b) require finance/regional-director sign-off for any 11%–15% discount and block discounts &gt;15% unless net margin post-shipping exceeds 5%; and (c) replace deep cash discounts in Central with value-added bundles pairing hardware with high-margin <code>Accessories</code> (28.5% margin).</li>
    <li><strong>Expected Business Benefit:</strong> Eliminating the −₹80,803 direct loss on over-discounted Tech/Furniture orders and shifting Central's &gt;15% discount cohort (37 orders) toward the 6%–10% band (15.6% company margin) can recover <strong>₹80,000–₹1.50 L+</strong> in net profit over a 3-year cycle while elevating Central's margin toward the 16.5%–17.3% peer benchmark.</li>
    <li><strong>What to Investigate Before Action:</strong> Audit whether Central's and hardware's &gt;20% discount orders were tied to multi-year Corporate framework contracts, aged-stock clearance, or competitive tenders, and verify whether discounted buyers generated profitable follow-on orders.</li>
  </ul>
</div>

<div class="rec-card avoid-break" style="border-top-color:#1B365D;">
  <h3>Priority Action 2: Introduce Minimum Basket / Free-Shipping Thresholds &amp; Multi-Pack Bundles for Paper &amp; Writing</h3>
  <ul>
    <li><strong>Identified Problem:</strong> <strong>82 of 108 loss-making orders (75.9%)</strong> occur in Office Supplies—chiefly 1–2 unit orders of <code>A4 Paper Ream</code> (41/87 loss orders, 7.85% margin), <code>Notebook Pack</code> (30/88 loss orders), and <code>Ballpoint Pen Box</code> (10/69 loss orders)—where ₹88–₹448 transaction shipping exceeds item gross profit. Orders of ≥4 Paper units earn <strong>15.4%–27.0%</strong> margin.</li>
    <li><strong>Proposed Action:</strong> Establish a <strong>4-unit Minimum Order Quantity (MOQ)</strong> or a <strong>₹1,000 free-shipping cart threshold</strong> for standalone <code>Paper</code> and <code>Writing</code> orders (applying a flat ₹120–₹150 small-order shipping recovery fee below ₹1,000), while offering 5-pack Paper/Pen multipacks and free shipping when bundled with <code>Printer Ink</code>, <code>Monitors</code>, or <code>Furniture</code>.</li>
    <li><strong>Expected Business Benefit:</strong> Eliminates ~₹4,341 in direct Office Supplies fulfillment losses across 82 orders, lifts <code>Paper</code> subcategory margin from <strong>11.84% toward 18%+</strong>, and reduces low-value parcel handling across 100+ small shipments—improving overall Office Supplies contribution without dropping the category.</li>
    <li><strong>What to Investigate Before Action:</strong> Because <strong>55 of the 60 customers</strong> placing loss-making Office Supplies orders also bought high-ticket Tech or Furniture, verify customer-level lifetime value (LTV) and test a free-shipping threshold / cart-upsell prompt rather than a rigid MOQ that could irritate loyal Corporate accounts. Also audit carrier rate cards to confirm whether <code>Shipping_Cost</code> reflects actual parcel weight or a flat allocation.</li>
  </ul>
</div>

<!-- ==================== PAGE 7: LIMITATIONS & CONCLUSION ==================== -->
<h2>7. Limitations &amp; Conclusion</h2>

<h3>7.1 Analytical &amp; Data Limitations</h3>
<ul>
  <li><strong>Retained Price Anomaly (<code>ORD-2026-0225</code>):</strong> One 2026 order for <code>Monitor 24-inch</code> (P004, Qty 2, West) carries <code>Unit_Price = ₹55,564.33</code> against <code>Unit_Cost = ₹8,700</code>, contributing ₹94,459.36 in sales and ₹76,835.85 in profit. Retaining it per data-integrity rules (no deletion/modification without ERP source verification) leaves all rankings unchanged, though excluding it reduces overall Monitor margin from 23.49% to 21.68% (2026 Monitor margin from 26.85% to 23.04%) and West margin from 16.76% to 16.18%.</li>
  <li><strong>Static Master Unit Costs (2024–2026):</strong> <code>Product_Master</code> provides a single static <code>Unit_Cost</code> per SKU across all three years, whereas observed <code>Unit_Price</code> rises ~3%–7% from 2024 to 2026. Part of the apparent margin expansion from 12.14% (2024) to 19.09% (2026) may reflect supplier cost inflation not captured in a static cost table.</li>
  <li><strong>Absence of Overhead, Returns &amp; Tax Data:</strong> Calculated <code>Profit</code> reflects contribution margin after COGS and transaction shipping only; warehouse overhead, sales commissions, payment gateway fees, GST, and product returns/cancellations are outside the supplied schema.</li>
  <li><strong>Transaction-Level vs. Multi-Item Basket Structure:</strong> Each row represents one <code>Order_ID</code> mapped to a single <code>Product_ID</code>; if multi-line customer orders were split into separate rows with independent <code>Shipping_Cost</code> allocations, Office Supplies shipping drag could be overstated relative to consolidated parcel delivery.</li>
</ul>

<h3>7.2 Conclusion</h3>
<p>
  Between 2024 and 2026, BITS Retail delivered strong top-line momentum—more than doubling net sales from <strong>₹77.92 L</strong> to <strong>₹1.58 Cr</strong> and expanding net profit more than threefold from <strong>₹9.46 L</strong> to <strong>₹30.18 L</strong>—anchored by Q4 seasonal demand and leading revenue contributions from the West and North regions and the Technology category. However, granular profitability diagnostics reveal that high volume does not automatically translate into superior margins: Technology hardware suffers severe margin erosion above 15%–20% discounts, Central region's aggressive discounting cuts its margin nearly four percentage points below North, and flat transaction shipping turns single-unit Paper and Writing orders into the primary source of loss-making transactions. By instituting margin-aware discount guardrails and restructuring small-order Office Supplies fulfillment around bundling and basket thresholds, management can protect peak-season growth while converting volume expansion into durable bottom-line profitability.
</p>

<div class="callout teal" style="margin-top:14px;">
  <strong>Reproducibility &amp; Submission Inventory:</strong> All figures in this report reconcile 100% with <code>Cleaned_Integrated_Dataset.xlsx</code> (generated by <code>Data_Preparation.py</code>), <code>Data_Cleaning_Log.xlsx</code>, and the live interactive Plotly/Streamlit application (<code>Interactive_Dashboard.py</code>).
</div>

</body>
</html>
"""
    return html


def main() -> None:
    sub_dir = Path(__file__).resolve().parent
    html_path = sub_dir / "_report_source.html"
    pdf_path = sub_dir / "Assignment_Report.pdf"

    html = build_html(sub_dir)
    html_path.write_text(html, encoding="utf-8")

    # Render HTML to PDF via Playwright Chromium (Python310 environment)
    pw_render = r'''
import sys
from pathlib import Path
from playwright.sync_api import sync_playwright

html_uri = Path(sys.argv[1]).resolve().as_uri()
pdf_out = sys.argv[2]

with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    page = browser.new_page()
    page.goto(html_uri, wait_until="networkidle")
    page.pdf(
        path=pdf_out,
        format="A4",
        print_background=True,
        display_header_footer=False,
        margin={"top": "10.5mm", "bottom": "12mm", "left": "12mm", "right": "12mm"},
    )
    browser.close()
print("PDF rendered:", pdf_out)
'''
    py310 = r"C:\Users\bhava\AppData\Local\Programs\Python\Python310\python.EXE"
    res = subprocess.run([py310, "-c", pw_render, str(html_path), str(pdf_path)], capture_output=True, text=True)
    print(res.stdout)
    if res.returncode != 0:
        print("ERR:", res.stderr)
        raise RuntimeError("PDF rendering failed")

    # Remove intermediate HTML so submission folder stays clean
    html_path.unlink(missing_ok=True)


if __name__ == "__main__":
    main()
