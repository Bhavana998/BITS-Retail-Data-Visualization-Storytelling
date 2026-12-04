"""
BITS Retail Performance & Profitability Analytics Dashboard (2024–2026)
BITS Pilani Digital | Data Visualization & Storytelling — Graded Assignment 1

Run locally:
    streamlit run Interactive_Dashboard.py
"""

from pathlib import Path
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

# ---------------------------------------------------------------------------
# Page & Theme Configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="BITS Retail Analytics (2024–2026)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

PALETTE = {
    "navy": "#1B365D",
    "blue": "#2563EB",
    "teal": "#0D9488",
    "amber": "#D97706",
    "coral": "#DC2626",
    "slate": "#475569",
    "muted": "#94A3B8",
    "bg": "#F8FAFC",
    "card": "#FFFFFF",
    "border": "#E2E8F0",
}

CAT_COLORS = {
    "Technology": "#1B365D",
    "Furniture": "#0D9488",
    "Office Supplies": "#D97706",
}

YEAR_COLORS = {
    2024: "#94A3B8",
    2025: "#2563EB",
    2026: "#1B365D",
}

MONTH_ORDER = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
DISC_BAND_ORDER = ["0% (No Discount)", "1%-5%", "6%-10%", "11%-15%", "16%-20%", ">20%"]

st.markdown(
    """
    <style>
        .stApp { background-color: #F8FAFC; font-family: 'Inter', 'Segoe UI', sans-serif; }
        .block-container { padding-top: 1.4rem; padding-bottom: 2.5rem; max-width: 1420px; }
        .kpi-card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 4px solid #1B365D;
            border-radius: 10px;
            padding: 14px 18px;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
        }
        .kpi-label { font-size: 0.78rem; font-weight: 600; color: #64748B; text-transform: uppercase; letter-spacing: 0.04em; }
        .kpi-value { font-size: 1.65rem; font-weight: 700; color: #0F172A; margin: 4px 0 2px 0; }
        .kpi-sub { font-size: 0.80rem; color: #475569; }
        .section-header {
            scroll-margin-top: 64px;
            background: #FFFFFF;
            border-left: 5px solid #1B365D;
            padding: 10px 16px;
            border-radius: 6px;
            margin: 1.6rem 0 0.8rem 0;
            border-top: 1px solid #E2E8F0;
            border-right: 1px solid #E2E8F0;
            border-bottom: 1px solid #E2E8F0;
        }
        .section-title { font-size: 1.15rem; font-weight: 700; color: #1B365D; margin: 0; }
        .section-desc { font-size: 0.85rem; color: #475569; margin: 2px 0 0 0; }
        .insight-pill {
            background: #EFF6FF;
            border: 1px solid #BFDBFE;
            border-radius: 8px;
            padding: 10px 14px;
            font-size: 0.86rem;
            color: #1E3A8A;
            margin-top: 0.4rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


def fmt_inr(val: float, compact: bool = True) -> str:
    """Format Indian Rupee values cleanly in Cr / L or full INR."""
    if pd.isna(val):
        return "₹0"
    sign = "-" if val < 0 else ""
    av = abs(val)
    if compact:
        if av >= 1e7:
            return f"{sign}₹{av / 1e7:.2f} Cr"
        if av >= 1e5:
            return f"{sign}₹{av / 1e5:.2f} L"
    return f"{sign}₹{av:,.0f}"


def style_fig(fig: go.Figure, title_text: str, height: int = 380) -> go.Figure:
    """Apply consistent B2B layout styling to every Plotly figure."""
    fig.update_layout(
        template="plotly_white",
        height=height,
        margin=dict(l=52, r=28, t=84, b=46),
        font=dict(family="Inter, Segoe UI, sans-serif", size=12, color="#1E293B"),
        title=dict(
            text=title_text,
            font=dict(size=14, color="#0F172A"),
            x=0.0,
            xanchor="left",
            y=0.96,
            yanchor="top",
        ),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1.0,
            title_text="",
            bgcolor="rgba(255,255,255,0.8)",
        ),
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
    )
    fig.update_xaxes(showgrid=False, linecolor="#CBD5E1", zeroline=False)
    fig.update_yaxes(gridcolor="#F1F5F9", linecolor="#CBD5E1", zeroline=True, zerolinecolor="#CBD5E1")
    return fig


def section_banner(code: str, title: str, subtitle: str) -> None:
    st.markdown(
        f"""
        <div class="section-header" id="section-{code.lower()}">
            <p class="section-title">Section {code} — {title}</p>
            <p class="section-desc">{subtitle}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


@st.cache_data
def load_data() -> pd.DataFrame:
    """Load the cleaned integrated dataset produced by Data_Preparation.py."""
    here = Path(__file__).resolve().parent
    xlsx_path = here / "Cleaned_Integrated_Dataset.xlsx"
    if not xlsx_path.exists():
        raise FileNotFoundError(
            f"Missing {xlsx_path}. Run Data_Preparation.py first to generate Cleaned_Integrated_Dataset.xlsx."
        )
    df = pd.read_excel(xlsx_path, sheet_name="Cleaned_Transactions")
    df["Order_Date"] = pd.to_datetime(df["Order_Date"])
    df["Year"] = df["Year"].astype(int)
    df["Month"] = df["Month"].astype(int)
    df["Category_Subcategory"] = df["Category"] + " | " + df["Subcategory"]
    return df


# ---------------------------------------------------------------------------
# Load Data & Sidebar Filters
# ---------------------------------------------------------------------------
df_all = load_data()

with st.sidebar:
    st.markdown("### Dashboard Filters")
    st.caption("All charts & KPIs update dynamically.")

    years_avail = sorted(df_all["Year"].unique().tolist())
    sel_years = st.multiselect("Year", years_avail, default=years_avail)

    regions_avail = sorted(df_all["Region"].unique().tolist())
    sel_regions = st.multiselect("Region", regions_avail, default=regions_avail)

    cats_avail = sorted(df_all["Category"].unique().tolist())
    sel_cats = st.multiselect("Category", cats_avail, default=cats_avail)

    subcats_scoped = sorted(
        df_all[df_all["Category"].isin(sel_cats if sel_cats else cats_avail)]["Subcategory"].unique().tolist()
    )
    sel_subcats = st.multiselect("Subcategory", subcats_scoped, default=subcats_scoped)

    segs_avail = sorted(df_all["Customer_Segment"].unique().tolist())
    sel_segs = st.multiselect("Customer Segment", segs_avail, default=segs_avail)

    sel_months = st.multiselect("Month", MONTH_ORDER, default=MONTH_ORDER)

    st.markdown("---")
    exclude_anomaly = st.checkbox(
        "Exclude Price Anomaly (ORD-2026-0225)",
        value=False,
        help="Optional sensitivity toggle: ORD-2026-0225 (Monitor 24-inch at ₹55,564.33) is retained by default per assignment rules.",
    )

    st.markdown("---")
    st.caption(
        "Source: Cleaned_Integrated_Dataset.xlsx (1,310 unique orders, 2024–2026). "
        "Currency: INR (₹)."
    )

mask = (
    df_all["Year"].isin(sel_years)
    & df_all["Region"].isin(sel_regions)
    & df_all["Category"].isin(sel_cats)
    & df_all["Subcategory"].isin(sel_subcats)
    & df_all["Customer_Segment"].isin(sel_segs)
    & df_all["Month_Name"].isin(sel_months)
)
if exclude_anomaly:
    mask &= df_all["Order_ID"] != "ORD-2026-0225"

dff = df_all.loc[mask].copy()

# Title Header
st.markdown(
    """
    <div style="display:flex; justify-content:space-between; align-items:flex-end; margin-bottom:0.5rem;">
        <div>
            <h1 style="margin:0; font-size:1.75rem; color:#0F172A;">BITS Retail Business Performance Dashboard (2024–2026)</h1>
            <p style="margin:2px 0 0 0; color:#475569; font-size:0.92rem;">
                Integrated Transaction, Product & Customer Analytics | Currency: INR (₹)
            </p>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

if dff.empty:
    st.warning("No transactions match the selected filter combination. Adjust filters in the sidebar.")
    st.stop()

# ---------------------------------------------------------------------------
# SECTION A — EXECUTIVE OVERVIEW
# ---------------------------------------------------------------------------
section_banner(
    "A",
    "Executive Overview",
    "Headline financial performance, order volume, margin efficiency, and 2024–2026 trajectory.",
)

tot_sales = dff["Sales"].sum()
tot_profit = dff["Profit"].sum()
tot_qty = int(dff["Quantity"].sum())
tot_orders = len(dff)
profit_margin = (tot_profit / tot_sales * 100.0) if tot_sales else 0.0
avg_disc = dff["Discount_Pct"].mean() * 100.0
neg_orders = int((dff["Profit"] < 0).sum())

k1, k2, k3, k4, k5 = st.columns(5)
with k1:
    st.markdown(
        f"""<div class="kpi-card" style="border-top-color:{PALETTE['navy']};">
            <div class="kpi-label">Total Net Sales</div>
            <div class="kpi-value">{fmt_inr(tot_sales)}</div>
            <div class="kpi-sub">Exact: ₹{tot_sales:,.0f} · {tot_orders:,} orders</div>
        </div>""",
        unsafe_allow_html=True,
    )
with k2:
    st.markdown(
        f"""<div class="kpi-card" style="border-top-color:{PALETTE['teal']};">
            <div class="kpi-label">Total Net Profit</div>
            <div class="kpi-value">{fmt_inr(tot_profit)}</div>
            <div class="kpi-sub">Exact: ₹{tot_profit:,.0f} · {neg_orders} loss orders</div>
        </div>""",
        unsafe_allow_html=True,
    )
with k3:
    st.markdown(
        f"""<div class="kpi-card" style="border-top-color:{PALETTE['blue']};">
            <div class="kpi-label">Total Quantity Sold</div>
            <div class="kpi-value">{tot_qty:,} units</div>
            <div class="kpi-sub">Avg {tot_qty / tot_orders:.2f} units / order</div>
        </div>""",
        unsafe_allow_html=True,
    )
with k4:
    st.markdown(
        f"""<div class="kpi-card" style="border-top-color:{PALETTE['teal']};">
            <div class="kpi-label">Profit Margin</div>
            <div class="kpi-value">{profit_margin:.2f}%</div>
            <div class="kpi-sub">Net Profit / Net Sales</div>
        </div>""",
        unsafe_allow_html=True,
    )
with k5:
    st.markdown(
        f"""<div class="kpi-card" style="border-top-color:{PALETTE['amber']};">
            <div class="kpi-label">Average Discount</div>
            <div class="kpi-value">{avg_disc:.2f}%</div>
            <div class="kpi-sub">Avg Order Value: {fmt_inr(tot_sales / tot_orders, compact=False)}</div>
        </div>""",
        unsafe_allow_html=True,
    )

monthly_ts = (
    dff.groupby(["Year_Month", "Year", "Month"], as_index=False)
    .agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Orders=("Order_ID", "count"))
    .sort_values(["Year", "Month"])
)
monthly_ts["Margin_Pct"] = monthly_ts["Profit"] / monthly_ts["Sales"] * 100.0

fig_exec_trend = make_subplots(specs=[[{"secondary_y": True}]])
fig_exec_trend.add_trace(
    go.Scatter(
        x=monthly_ts["Year_Month"],
        y=monthly_ts["Sales"],
        name="Net Sales (₹)",
        mode="lines+markers",
        line=dict(color=PALETTE["navy"], width=2.5),
        fill="tozeroy",
        fillcolor="rgba(27, 54, 93, 0.08)",
        hovertemplate="<b>%{x}</b><br>Sales: ₹%{y:,.0f}<extra></extra>",
    ),
    secondary_y=False,
)
fig_exec_trend.add_trace(
    go.Bar(
        x=monthly_ts["Year_Month"],
        y=monthly_ts["Profit"],
        name="Net Profit (₹)",
        marker_color=PALETTE["teal"],
        opacity=0.65,
        hovertemplate="<b>%{x}</b><br>Profit: ₹%{y:,.0f}<extra></extra>",
    ),
    secondary_y=False,
)
fig_exec_trend.add_trace(
    go.Scatter(
        x=monthly_ts["Year_Month"],
        y=monthly_ts["Margin_Pct"],
        name="Profit Margin (%)",
        mode="lines",
        line=dict(color=PALETTE["amber"], width=2, dash="dot"),
        hovertemplate="<b>%{x}</b><br>Margin: %{y:.2f}%<extra></extra>",
    ),
    secondary_y=True,
)
style_fig(fig_exec_trend, "Monthly Net Sales, Net Profit (₹) & Margin Trend (2024–2026)", height=370)
fig_exec_trend.update_yaxes(title_text="Amount (INR ₹)", rangemode="tozero", secondary_y=False)
fig_exec_trend.update_yaxes(title_text="Profit Margin (%)", showgrid=False, secondary_y=True)
fig_exec_trend.update_xaxes(tickangle=-45, nticks=18)
st.plotly_chart(fig_exec_trend, use_container_width=True)

# ---------------------------------------------------------------------------
# SECTION B — SALES PERFORMANCE (Q1)
# ---------------------------------------------------------------------------
section_banner(
    "B",
    "Sales Performance & Seasonality (Management Question 1)",
    "Annual sales & profit trajectory, Year-over-Year growth, and recurring Q4 / Oct–Nov seasonal peaks.",
)

annual = (
    dff.groupby("Year", as_index=False)
    .agg(Orders=("Order_ID", "count"), Quantity=("Quantity", "sum"), Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .sort_values("Year")
)
annual["Margin_Pct"] = annual["Profit"] / annual["Sales"] * 100.0
annual["Sales_YoY_Pct"] = annual["Sales"].pct_change() * 100.0
annual["Profit_YoY_Pct"] = annual["Profit"].pct_change() * 100.0
annual["Year_Str"] = annual["Year"].astype(str)

b_col1, b_col2 = st.columns([1.05, 1.15])

with b_col1:
    fig_yoy = go.Figure()
    fig_yoy.add_trace(
        go.Bar(
            x=annual["Year_Str"],
            y=annual["Sales"],
            name="Net Sales (₹)",
            marker_color=PALETTE["navy"],
            text=[fmt_inr(v) for v in annual["Sales"]],
            textposition="outside",
            hovertemplate="<b>%{x}</b><br>Sales: ₹%{y:,.0f}<extra></extra>",
        )
    )
    fig_yoy.add_trace(
        go.Bar(
            x=annual["Year_Str"],
            y=annual["Profit"],
            name="Net Profit (₹)",
            marker_color=PALETTE["teal"],
            text=[fmt_inr(v) for v in annual["Profit"]],
            textposition="outside",
            hovertemplate="<b>%{x}</b><br>Profit: ₹%{y:,.0f}<extra></extra>",
        )
    )
    style_fig(fig_yoy, "Annual Sales vs. Net Profit (INR)", height=370)
    fig_yoy.update_layout(
        barmode="group",
        yaxis_title="Amount (INR ₹)",
        yaxis_range=[0, annual["Sales"].max() * 1.18],
    )
    st.plotly_chart(fig_yoy, use_container_width=True)

with b_col2:
    # YoY growth bar chart
    yoy_rows = annual.dropna(subset=["Sales_YoY_Pct"])
    if not yoy_rows.empty:
        fig_growth = go.Figure()
        fig_growth.add_trace(
            go.Bar(
                x=yoy_rows["Year_Str"],
                y=yoy_rows["Sales_YoY_Pct"],
                name="Sales YoY Growth (%)",
                marker_color=PALETTE["blue"],
                text=[f"+{v:.1f}%" if v >= 0 else f"{v:.1f}%" for v in yoy_rows["Sales_YoY_Pct"]],
                textposition="outside",
            )
        )
        fig_growth.add_trace(
            go.Bar(
                x=yoy_rows["Year_Str"],
                y=yoy_rows["Profit_YoY_Pct"],
                name="Profit YoY Growth (%)",
                marker_color=PALETTE["teal"],
                text=[f"+{v:.1f}%" if v >= 0 else f"{v:.1f}%" for v in yoy_rows["Profit_YoY_Pct"]],
                textposition="outside",
            )
        )
        style_fig(fig_growth, "Year-over-Year (YoY) Sales & Profit Growth (%)", height=370)
        max_g = max(yoy_rows["Sales_YoY_Pct"].max(), yoy_rows["Profit_YoY_Pct"].max(), 10)
        min_g = min(yoy_rows["Sales_YoY_Pct"].min(), yoy_rows["Profit_YoY_Pct"].min(), 0)
        fig_growth.update_layout(
            barmode="group",
            yaxis_title="YoY Growth (%)",
            yaxis_range=[min(0, min_g * 1.2), max_g * 1.2],
        )
        st.plotly_chart(fig_growth, use_container_width=True)
    else:
        st.info("Select at least two years in the sidebar to view Year-over-Year growth rates.")

b_col3, b_col4 = st.columns([1.25, 0.95])
with b_col3:
    mo_overlay = (
        dff.groupby(["Year", "Month", "Month_Name"], as_index=False)["Sales"]
        .sum()
        .sort_values(["Year", "Month"])
    )
    fig_season = go.Figure()
    for yr in sorted(mo_overlay["Year"].unique()):
        sub = mo_overlay[mo_overlay["Year"] == yr]
        fig_season.add_trace(
            go.Scatter(
                x=sub["Month_Name"],
                y=sub["Sales"],
                name=str(yr),
                mode="lines+markers",
                line=dict(width=2.6, color=YEAR_COLORS.get(yr, PALETTE["blue"])),
                hovertemplate=f"<b>{yr} %{{x}}</b><br>Sales: ₹%{{y:,.0f}}<extra></extra>",
            )
        )
    style_fig(fig_season, "Monthly Seasonality Overlay (Jan–Dec by Year)", height=360)
    fig_season.update_layout(
        yaxis_title="Monthly Net Sales (INR ₹)",
        yaxis_rangemode="tozero",
        xaxis=dict(categoryorder="array", categoryarray=MONTH_ORDER),
    )
    st.plotly_chart(fig_season, use_container_width=True)

with b_col4:
    q_df = (
        dff.groupby(["Year", "Quarter"], as_index=False)["Sales"]
        .sum()
        .sort_values(["Year", "Quarter"])
    )
    q_df["Year_Str"] = q_df["Year"].astype(str)
    q_df["Share_Pct"] = q_df.groupby("Year")["Sales"].transform(lambda s: s / s.sum() * 100.0)
    fig_q = px.bar(
        q_df,
        x="Quarter",
        y="Share_Pct",
        color="Year_Str",
        barmode="group",
        color_discrete_map={"2024": "#94A3B8", "2025": "#2563EB", "2026": "#1B365D"},
        text=q_df["Share_Pct"].map(lambda v: f"{v:.1f}%"),
        category_orders={"Quarter": ["Q1", "Q2", "Q3", "Q4"]},
    )
    style_fig(fig_q, "Quarterly Sales Share (%) — Q4 Peak vs. Q1 Trough", height=360)
    fig_q.update_traces(textposition="outside")
    fig_q.update_layout(
        yaxis_title="Share of Annual Sales (%)",
        yaxis_range=[0, q_df["Share_Pct"].max() * 1.22],
        xaxis_title="",
    )
    st.plotly_chart(fig_q, use_container_width=True)

# ---------------------------------------------------------------------------
# SECTION C — REGIONAL PERFORMANCE (Q2)
# ---------------------------------------------------------------------------
section_banner(
    "C",
    "Regional Performance & Profitability Comparison (Management Question 2)",
    "Comparing total sales, total profit, and profit margin (%) across all five regions.",
)

reg_df = (
    dff.groupby("Region", as_index=False)
    .agg(
        Orders=("Order_ID", "count"),
        Quantity=("Quantity", "sum"),
        Sales=("Sales", "sum"),
        Profit=("Profit", "sum"),
        Avg_Discount_Pct=("Discount_Pct", lambda s: s.mean() * 100.0),
    )
    .sort_values("Sales", ascending=True)
)
reg_df["Margin_Pct"] = reg_df["Profit"] / reg_df["Sales"] * 100.0

top_sales_reg = reg_df.loc[reg_df["Sales"].idxmax(), "Region"]
low_sales_reg = reg_df.loc[reg_df["Sales"].idxmin(), "Region"]
top_margin_reg = reg_df.loc[reg_df["Margin_Pct"].idxmax(), "Region"]

c_col1, c_col2 = st.columns(2)
with c_col1:
    bar_colors_sales = [
        PALETTE["navy"] if r == top_sales_reg else (PALETTE["coral"] if r == low_sales_reg else "#64748B")
        for r in reg_df["Region"]
    ]
    fig_reg_sales = go.Figure(
        go.Bar(
            y=reg_df["Region"],
            x=reg_df["Sales"],
            orientation="h",
            marker_color=bar_colors_sales,
            text=[fmt_inr(v) for v in reg_df["Sales"]],
            textposition="outside",
            hovertemplate="<b>%{y}</b><br>Sales: ₹%{x:,.0f}<extra></extra>",
        )
    )
    style_fig(fig_reg_sales, f"Net Sales by Region (Top: {top_sales_reg} | Low: {low_sales_reg})", height=350)
    fig_reg_sales.update_layout(
        xaxis_title="Net Sales (INR ₹)",
        xaxis_range=[0, reg_df["Sales"].max() * 1.24],
    )
    st.plotly_chart(fig_reg_sales, use_container_width=True)

with c_col2:
    reg_prof_sorted = reg_df.sort_values("Profit", ascending=True)
    top_prof_reg = reg_prof_sorted.loc[reg_prof_sorted["Profit"].idxmax(), "Region"]
    low_prof_reg = reg_prof_sorted.loc[reg_prof_sorted["Profit"].idxmin(), "Region"]
    bar_colors_prof = [
        PALETTE["teal"] if r == top_prof_reg else (PALETTE["coral"] if r == low_prof_reg else "#64748B")
        for r in reg_prof_sorted["Region"]
    ]
    fig_reg_prof = go.Figure(
        go.Bar(
            y=reg_prof_sorted["Region"],
            x=reg_prof_sorted["Profit"],
            orientation="h",
            marker_color=bar_colors_prof,
            text=[f"{fmt_inr(v)} ({m:.1f}%)" for v, m in zip(reg_prof_sorted["Profit"], reg_prof_sorted["Margin_Pct"])],
            textposition="outside",
            hovertemplate="<b>%{y}</b><br>Profit: ₹%{x:,.0f}<extra></extra>",
        )
    )
    style_fig(fig_reg_prof, f"Net Profit & Margin by Region (Top: {top_prof_reg} | Low: {low_prof_reg})", height=350)
    fig_reg_prof.update_layout(
        xaxis_title="Net Profit (INR ₹)",
        xaxis_range=[0, reg_prof_sorted["Profit"].max() * 1.32],
    )
    st.plotly_chart(fig_reg_prof, use_container_width=True)

c_col3, c_col4 = st.columns([1.15, 1.05])
with c_col3:
    fig_reg_quad = px.scatter(
        reg_df,
        x="Sales",
        y="Margin_Pct",
        size="Orders",
        color="Region",
        text="Region",
        size_max=40,
        color_discrete_sequence=[PALETTE["coral"], "#64748B", PALETTE["blue"], PALETTE["teal"], PALETTE["navy"]],
        hover_data={"Sales": ":,.0f", "Profit": ":,.0f", "Margin_Pct": ":.2f", "Avg_Discount_Pct": ":.2f", "Orders": True},
    )
    fig_reg_quad.update_traces(textposition="top center", textfont=dict(size=12, color="#0F172A"))
    fig_reg_quad.add_hline(y=profit_margin, line_dash="dash", line_color="#64748B")
    fig_reg_quad.add_annotation(
        x=reg_df["Sales"].min() + (reg_df["Sales"].max() - reg_df["Sales"].min()) * 0.28,
        y=profit_margin,
        text=f"Company Avg Margin: {profit_margin:.2f}%",
        showarrow=False,
        yshift=-14,
        font=dict(size=11, color="#475569"),
        bgcolor="rgba(255,255,255,0.85)",
    )
    style_fig(fig_reg_quad, "Sales vs. Profit Margin (%) — Higher Sales ≠ Highest Margin", height=360)
    fig_reg_quad.update_layout(
        xaxis_title="Total Net Sales (INR ₹)",
        yaxis_title="Profit Margin (%)",
        showlegend=False,
        yaxis_range=[max(0, reg_df["Margin_Pct"].min() - 2.2), reg_df["Margin_Pct"].max() + 2.5],
        xaxis_range=[reg_df["Sales"].min() * 0.72, reg_df["Sales"].max() * 1.14],
    )
    st.plotly_chart(fig_reg_quad, use_container_width=True)

with c_col4:
    reg_display = reg_df.sort_values("Sales", ascending=False)[
        ["Region", "Orders", "Sales", "Profit", "Margin_Pct", "Avg_Discount_Pct"]
    ].copy()
    reg_display["Sales"] = reg_display["Sales"].map(lambda v: fmt_inr(v))
    reg_display["Profit"] = reg_display["Profit"].map(lambda v: fmt_inr(v))
    reg_display["Margin_Pct"] = reg_display["Margin_Pct"].map(lambda v: f"{v:.2f}%")
    reg_display["Avg_Discount_Pct"] = reg_display["Avg_Discount_Pct"].map(lambda v: f"{v:.2f}%")
    reg_display.columns = ["Region", "Orders", "Net Sales", "Net Profit", "Margin", "Avg Disc."]
    st.markdown("**Regional Performance Summary**")
    st.dataframe(reg_display, use_container_width=True, hide_index=True)
    st.markdown(
        f"""<div class="insight-pill">
        <b>Key Takeaway:</b> <b>{top_sales_reg}</b> leads in total sales & profit, while <b>{top_margin_reg}</b> achieves
        the highest profit margin. <b>{low_sales_reg}</b> lags on both volume and margin due to heavier discounting.
        </div>""",
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------------------------
# SECTION D — PRODUCT PERFORMANCE (Q3)
# ---------------------------------------------------------------------------
section_banner(
    "D",
    "Product Category & Subcategory Performance (Management Question 3)",
    "Revenue and profit contribution across standardized Categories and Category–Subcategory lines.",
)

cat_df = (
    dff.groupby("Category", as_index=False)
    .agg(Orders=("Order_ID", "count"), Quantity=("Quantity", "sum"), Sales=("Sales", "sum"), Profit=("Profit", "sum"))
    .sort_values("Sales", ascending=False)
)
cat_df["Margin_Pct"] = cat_df["Profit"] / cat_df["Sales"] * 100.0
cat_df["Sales_Share"] = cat_df["Sales"] / tot_sales * 100.0
cat_df["Profit_Share"] = cat_df["Profit"] / tot_profit * 100.0 if tot_profit else 0.0

d_col1, d_col2 = st.columns([1.05, 1.15])
with d_col1:
    fig_cat = go.Figure()
    fig_cat.add_trace(
        go.Bar(
            x=cat_df["Category"],
            y=cat_df["Sales"],
            name="Net Sales (₹)",
            marker_color=PALETTE["navy"],
            text=[f"{fmt_inr(s)}<br>({sh:.1f}%)" for s, sh in zip(cat_df["Sales"], cat_df["Sales_Share"])],
            textposition="outside",
        )
    )
    fig_cat.add_trace(
        go.Bar(
            x=cat_df["Category"],
            y=cat_df["Profit"],
            name="Net Profit (₹)",
            marker_color=PALETTE["teal"],
            text=[f"{fmt_inr(p)}<br>({m:.1f}% mgn)" for p, m in zip(cat_df["Profit"], cat_df["Margin_Pct"])],
            textposition="outside",
        )
    )
    style_fig(fig_cat, "Category Sales & Profit (with Share & Margin)", height=380)
    fig_cat.update_layout(
        barmode="group",
        yaxis_title="Amount (INR ₹)",
        yaxis_range=[0, cat_df["Sales"].max() * 1.24],
    )
    st.plotly_chart(fig_cat, use_container_width=True)

with d_col2:
    sub_df = (
        dff.groupby(["Category", "Subcategory", "Category_Subcategory"], as_index=False)
        .agg(
            Orders=("Order_ID", "count"),
            Quantity=("Quantity", "sum"),
            Sales=("Sales", "sum"),
            Profit=("Profit", "sum"),
            Neg_Orders=("Profit", lambda s: int((s < 0).sum())),
        )
        .sort_values("Sales", ascending=True)
    )
    sub_df["Margin_Pct"] = sub_df["Profit"] / sub_df["Sales"] * 100.0

    fig_sub = go.Figure()
    fig_sub.add_trace(
        go.Bar(
            y=sub_df["Category_Subcategory"],
            x=sub_df["Sales"],
            name="Net Sales (₹)",
            orientation="h",
            marker_color=[CAT_COLORS.get(c, PALETTE["navy"]) for c in sub_df["Category"]],
            text=[f"{fmt_inr(s)} ({m:.1f}%)" for s, m in zip(sub_df["Sales"], sub_df["Margin_Pct"])],
            textposition="outside",
            hovertemplate="<b>%{y}</b><br>Sales: ₹%{x:,.0f}<extra></extra>",
        )
    )
    style_fig(fig_sub, "Subcategory Net Sales (₹) & Margin %", height=380)
    fig_sub.update_layout(
        xaxis_title="Net Sales (INR ₹)",
        xaxis_range=[0, sub_df["Sales"].max() * 1.42],
        showlegend=False,
    )
    st.plotly_chart(fig_sub, use_container_width=True)

# Subcategory profit & margin comparison
sub_prof = sub_df.sort_values("Profit", ascending=True)
fig_sub_prof = make_subplots(
    rows=1,
    cols=2,
    shared_yaxes=True,
    subplot_titles=("Net Profit by Subcategory (INR ₹)", "Profit Margin (%) & Loss-Order Count"),
    horizontal_spacing=0.06,
)
fig_sub_prof.add_trace(
    go.Bar(
        y=sub_prof["Category_Subcategory"],
        x=sub_prof["Profit"],
        orientation="h",
        marker_color=[CAT_COLORS.get(c, PALETTE["teal"]) for c in sub_prof["Category"]],
        text=[fmt_inr(v) for v in sub_prof["Profit"]],
        textposition="outside",
        showlegend=False,
    ),
    row=1,
    col=1,
)
fig_sub_prof.add_trace(
    go.Bar(
        y=sub_prof["Category_Subcategory"],
        x=sub_prof["Margin_Pct"],
        orientation="h",
        marker_color=[PALETTE["coral"] if n >= 10 else PALETTE["teal"] for n in sub_prof["Neg_Orders"]],
        text=[f"{m:.1f}% ({n} loss)" if n > 0 else f"{m:.1f}%" for m, n in zip(sub_prof["Margin_Pct"], sub_prof["Neg_Orders"])],
        textposition="outside",
        showlegend=False,
    ),
    row=1,
    col=2,
)
style_fig(fig_sub_prof, "Subcategory Net Profit (₹), Profit Margin (%), and Loss-Making Order Count", height=420)
fig_sub_prof.update_xaxes(title_text="Net Profit (INR ₹)", range=[0, sub_prof["Profit"].max() * 1.26], row=1, col=1)
fig_sub_prof.update_xaxes(title_text="Profit Margin (%)", range=[0, sub_prof["Margin_Pct"].max() * 1.38], row=1, col=2)
st.plotly_chart(fig_sub_prof, use_container_width=True)

# ---------------------------------------------------------------------------
# SECTION E — DISCOUNT ANALYSIS (Q4)
# ---------------------------------------------------------------------------
section_banner(
    "E",
    "Discount vs. Sales & Profitability Analysis (Management Question 4)",
    "Evaluating whether higher discount rates generate sales lift or erode order-level profit margins.",
)

e_col1, e_col2 = st.columns(2)
with e_col1:
    dff_plot = dff.copy()
    dff_plot["Discount_Pct_100"] = dff_plot["Discount_Pct"] * 100.0
    corr_sales = dff_plot["Discount_Pct"].corr(dff_plot["Sales"])
    fig_disc_sales = px.scatter(
        dff_plot,
        x="Discount_Pct_100",
        y="Sales",
        color="Category",
        color_discrete_map=CAT_COLORS,
        opacity=0.68,
        hover_data=["Order_ID", "Product_Name", "Region", "Quantity", "Profit"],
    )
    # Linear fit line
    if len(dff_plot) >= 2 and dff_plot["Discount_Pct_100"].nunique() > 1:
        m_s, b_s = np.polyfit(dff_plot["Discount_Pct_100"], dff_plot["Sales"], 1)
        x_line = np.linspace(dff_plot["Discount_Pct_100"].min(), dff_plot["Discount_Pct_100"].max(), 50)
        fig_disc_sales.add_trace(
            go.Scatter(
                x=x_line,
                y=m_s * x_line + b_s,
                mode="lines",
                name="Trendline",
                line=dict(color="#0F172A", width=2, dash="dash"),
            )
        )
    style_fig(fig_disc_sales, f"Discount (%) vs. Order Net Sales (Pearson r = {corr_sales:.3f})", height=380)
    fig_disc_sales.update_layout(
        xaxis_title="Discount (%)",
        yaxis_title="Order Net Sales (INR ₹)",
    )
    st.plotly_chart(fig_disc_sales, use_container_width=True)

with e_col2:
    corr_margin = dff_plot["Discount_Pct"].corr(dff_plot["Profit_Margin_Pct"])
    fig_disc_prof = px.scatter(
        dff_plot,
        x="Discount_Pct_100",
        y="Profit_Margin_Pct",
        color="Category",
        color_discrete_map=CAT_COLORS,
        opacity=0.68,
        hover_data=["Order_ID", "Product_Name", "Region", "Quantity", "Profit"],
    )
    fig_disc_prof.add_hline(y=0, line_color=PALETTE["coral"], line_width=1.8, line_dash="solid")
    fig_disc_prof.add_annotation(
        x=dff_plot["Discount_Pct_100"].max() * 0.92,
        y=0,
        text="Break-Even (0%)",
        showarrow=False,
        yshift=12,
        font=dict(size=11, color=PALETTE["coral"]),
        bgcolor="rgba(255,255,255,0.88)",
    )
    if len(dff_plot) >= 2 and dff_plot["Discount_Pct_100"].nunique() > 1:
        m_p, b_p = np.polyfit(dff_plot["Discount_Pct_100"], dff_plot["Profit_Margin_Pct"], 1)
        x_line = np.linspace(dff_plot["Discount_Pct_100"].min(), dff_plot["Discount_Pct_100"].max(), 50)
        fig_disc_prof.add_trace(
            go.Scatter(
                x=x_line,
                y=m_p * x_line + b_p,
                mode="lines",
                name="Trendline",
                line=dict(color="#0F172A", width=2, dash="dash"),
            )
        )
    style_fig(fig_disc_prof, f"Discount (%) vs. Order Profit Margin (%) (Pearson r = {corr_margin:.3f})", height=380)
    fig_disc_prof.update_layout(
        xaxis_title="Discount (%)",
        yaxis_title="Order Profit Margin (%)",
    )
    st.plotly_chart(fig_disc_prof, use_container_width=True)

# Discount Band Aggregation Charts (Side-by-side for zero label collision)
db_df = (
    dff.groupby("Discount_Band", as_index=False)
    .agg(
        Orders=("Order_ID", "count"),
        Total_Sales=("Sales", "sum"),
        Total_Profit=("Profit", "sum"),
        Neg_Orders=("Profit", lambda s: int((s < 0).sum())),
    )
)
db_df["Margin_Pct"] = db_df["Total_Profit"] / db_df["Total_Sales"] * 100.0
db_df["Neg_Rate_Pct"] = db_df["Neg_Orders"] / db_df["Orders"] * 100.0
db_df["Discount_Band"] = pd.Categorical(db_df["Discount_Band"], categories=DISC_BAND_ORDER, ordered=True)
db_df = db_df.sort_values("Discount_Band")

e_col3, e_col4 = st.columns(2)
with e_col3:
    fig_band_prof = go.Figure(
        go.Bar(
            x=db_df["Discount_Band"].astype(str),
            y=db_df["Total_Profit"],
            marker_color=[PALETTE["coral"] if v < 0 else PALETTE["navy"] for v in db_df["Total_Profit"]],
            text=[fmt_inr(v, compact=(abs(v) >= 1e5)) for v in db_df["Total_Profit"]],
            textposition="outside",
            hovertemplate="<b>%{x}</b><br>Total Profit: ₹%{y:,.0f}<extra></extra>",
        )
    )
    style_fig(fig_band_prof, "Total Net Profit (₹) by Discount Band", height=360)
    min_bp = min(db_df["Total_Profit"].min(), 0)
    max_bp = max(db_df["Total_Profit"].max(), 1e5)
    low_y = min(min_bp * 2.5, -max_bp * 0.14) if min_bp < 0 else 0
    fig_band_prof.update_layout(
        xaxis_title="Discount Band",
        yaxis_title="Total Net Profit (INR ₹)",
        yaxis_range=[low_y, max_bp * 1.18],
        showlegend=False,
    )
    st.plotly_chart(fig_band_prof, use_container_width=True)

with e_col4:
    fig_band_rate = go.Figure()
    fig_band_rate.add_trace(
        go.Scatter(
            x=db_df["Discount_Band"].astype(str),
            y=db_df["Margin_Pct"],
            name="Profit Margin (%)",
            mode="lines+markers+text",
            text=[f"{v:.1f}%" for v in db_df["Margin_Pct"]],
            textposition="top center",
            line=dict(color=PALETTE["teal"], width=2.8),
            marker=dict(size=9),
        )
    )
    fig_band_rate.add_trace(
        go.Scatter(
            x=db_df["Discount_Band"].astype(str),
            y=db_df["Neg_Rate_Pct"],
            name="Loss-Making Order Rate (%)",
            mode="lines+markers+text",
            text=[f"{v:.1f}%" for v in db_df["Neg_Rate_Pct"]],
            textposition="top center",
            line=dict(color=PALETTE["coral"], width=2.5, dash="dot"),
            marker=dict(size=9),
        )
    )
    fig_band_rate.add_hline(y=0, line_color="#94A3B8", line_width=1.2)
    style_fig(fig_band_rate, "Profit Margin (%) vs. Loss-Order Rate (%) by Discount Band", height=360)
    fig_band_rate.update_layout(
        xaxis_title="Discount Band",
        yaxis_title="Percentage (%)",
        yaxis_range=[min(-6, db_df["Margin_Pct"].min() - 6), max(db_df["Neg_Rate_Pct"].max(), db_df["Margin_Pct"].max()) + 8],
    )
    st.plotly_chart(fig_band_rate, use_container_width=True)

with st.expander("View Filtered Transaction Audit Table (Top 100 Sorted by Sales)"):
    show_cols = [
        "Order_ID", "Order_Date", "Region", "Customer_Segment", "Category",
        "Subcategory", "Product_Name", "Quantity", "Unit_Price", "Discount_Pct",
        "Shipping_Cost", "Sales", "Profit", "Profit_Margin_Pct", "Data_Quality_Flag",
    ]
    st.dataframe(dff.sort_values("Sales", ascending=False)[show_cols].head(100), use_container_width=True, hide_index=True)
