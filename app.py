"""
Kitchen PNL + Variance Dashboard
Assignment: Data Analyst Case Study - Data Analysis and Dashboard Creation

Python version used/recommended: Python 3.11+
Core package versions recommended in requirements.txt:
- streamlit==1.40.2
- pandas==2.2.3
- numpy==2.1.3
- plotly==5.24.1
- openpyxl==3.1.5

Run:
    pip install -r requirements.txt
    streamlit run app.py
"""

from __future__ import annotations

from pathlib import Path
from typing import Iterable

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st


APP_TITLE = "Kitchen PNL & Variance Dashboard"
DATA_FILE = Path(__file__).with_name("Kittchen_PNL_Data.xlsx")

REVENUE_RANGE_ORDER = [
    "(a) Below INR 15 lacs",
    "(b) INR 15 to 25 lacs",
    "(c) INR 25 to 35 lacs",
    "(d) INR 35 to 45 lacs",
    "(e) Above INR 45 lacs",
]
VARIANCE_CATEGORY_ORDER = [
    "(a) Var < 2%",
    "(b) Var 2% to 3%",
    "(c) Var 3% to 5%",
    "(d) Var > 5%",
]


# -----------------------------
# Formatting helpers
# -----------------------------
def rupees(value: float | int | None) -> str:
    if pd.isna(value):
        return "-"
    abs_value = abs(float(value))
    sign = "-" if float(value) < 0 else ""
    if abs_value >= 10_000_000:
        return f"{sign}₹{abs_value / 10_000_000:.2f} Cr"
    if abs_value >= 100_000:
        return f"{sign}₹{abs_value / 100_000:.2f} L"
    return f"{sign}₹{abs_value:,.0f}"


def pct(value: float | int | None) -> str:
    if pd.isna(value):
        return "-"
    return f"{float(value) * 100:.2f}%"


def clean_col(col: str) -> str:
    return str(col).strip().upper().replace(" ", "_").replace("%", "PCT")


def safe_select_all(label: str, options: Iterable, default=None, key=None):
    options = list(options)
    if default is None:
        default = options
    return st.multiselect(label, options=options, default=default, key=key)


# -----------------------------
# Data loading and preparation
# -----------------------------
@st.cache_data(show_spinner="Loading and preparing dashboard data...")
def load_data(uploaded_file=None) -> pd.DataFrame:
    """Load the Excel file and create all dashboard-ready metrics.

    The original Excel has an extra title row; the actual header starts at row 2,
    so header=1 is intentional.
    """
    source = uploaded_file if uploaded_file is not None else DATA_FILE
    df = pd.read_excel(source, sheet_name=0, header=1, engine="openpyxl")

    # Clean column names for stable code.
    df.columns = [clean_col(c) for c in df.columns]
    df = df.dropna(how="all").copy()

    # Parse month and keep both display and sortable date columns.
    df["MONTH_DT"] = pd.to_datetime(df["MONTH"], format="%b-%Y", errors="coerce")
    df = df.dropna(subset=["MONTH_DT", "STORE", "NET_REVENUE"]).copy()
    df["MONTH_LABEL"] = df["MONTH_DT"].dt.strftime("%b %Y")

    # Numeric coercion for dashboard stability.
    numeric_cols = [
        "ORDER_COUNT",
        "CART_SALES",
        "DISCOUNT",
        "NET_REVENUE",
        "IDEAL_FOOD_COST",
        "GROSS_MARGIN",
        "KITCHEN_EBITDA",
        "VARIANCE",
    ]
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    # Assignment aliases/derived metrics.
    df["GM"] = df["GROSS_MARGIN"]
    df["GM_PCT"] = np.where(df["NET_REVENUE"].ne(0), df["GM"] / df["NET_REVENUE"], np.nan)

    # Dataset does not include a separate contribution margin amount column.
    # For dashboard purposes, CM is derived as available post-food-cost margin.
    df["CM"] = df["GROSS_MARGIN"]
    df["CM_PCT"] = np.where(df["NET_REVENUE"].ne(0), df["CM"] / df["NET_REVENUE"], np.nan)

    df["EBITDA"] = df["KITCHEN_EBITDA"]
    df["EBITDA_PCT"] = np.where(df["NET_REVENUE"].ne(0), df["EBITDA"] / df["NET_REVENUE"], np.nan)
    df["VARIANCE_PCT"] = np.where(df["NET_REVENUE"].ne(0), df["VARIANCE"] / df["NET_REVENUE"], np.nan)

    # Revenue categories requested in the assignment visual.
    revenue_bins = [-np.inf, 1_500_000, 2_500_000, 3_500_000, 4_500_000, np.inf]
    df["REVENUE_RANGE"] = pd.cut(
        df["NET_REVENUE"],
        bins=revenue_bins,
        labels=REVENUE_RANGE_ORDER,
        include_lowest=True,
        right=False,
    ).astype(str)

    # Variance category requested in the assignment visual.
    variance_bins = [-np.inf, 0.02, 0.03, 0.05, np.inf]
    df["VARIANCE_CATEGORY"] = pd.cut(
        df["VARIANCE_PCT"],
        bins=variance_bins,
        labels=VARIANCE_CATEGORY_ORDER,
        include_lowest=True,
        right=False,
    ).astype(str)

    # Downcast for dashboard performance with larger/refreshing datasets.
    object_cols = ["CITY", "STORE", "STATUS", "ZONE_MAPPING", "REVENUE_COHORT", "CM_COHORT", "EBITDA_CATEGORY", "EBITDA_COHORT", "REVENUE_RANGE", "VARIANCE_CATEGORY"]
    for col in object_cols:
        if col in df.columns:
            df[col] = df[col].astype("category")
    for col in df.select_dtypes(include=["float64"]).columns:
        df[col] = pd.to_numeric(df[col], downcast="float")
    for col in df.select_dtypes(include=["int64"]).columns:
        df[col] = pd.to_numeric(df[col], downcast="integer")

    return df.sort_values(["MONTH_DT", "CITY", "STORE"]).reset_index(drop=True)


@st.cache_data(show_spinner=False)
def aggregate_monthly(df: pd.DataFrame) -> pd.DataFrame:
    return (
        df.groupby(["MONTH_DT", "MONTH_LABEL"], observed=True)
        .agg(
            NET_REVENUE=("NET_REVENUE", "sum"),
            EBITDA=("EBITDA", "sum"),
            GM=("GM", "sum"),
            CM=("CM", "sum"),
            VARIANCE=("VARIANCE", "sum"),
            STORES=("STORE", "nunique"),
        )
        .reset_index()
        .assign(
            GM_PCT=lambda x: x["GM"] / x["NET_REVENUE"],
            CM_PCT=lambda x: x["CM"] / x["NET_REVENUE"],
            EBITDA_PCT=lambda x: x["EBITDA"] / x["NET_REVENUE"],
            VARIANCE_PCT=lambda x: x["VARIANCE"] / x["NET_REVENUE"],
        )
    )


# -----------------------------
# Streamlit layout
# -----------------------------
st.set_page_config(page_title=APP_TITLE, page_icon="🍳", layout="wide")

st.markdown(
    """
    <style>
    .main .block-container {padding-top: 1.5rem; padding-bottom: 2rem;}
    .metric-card {border: 1px solid #e6e6e6; border-radius: 14px; padding: 16px; background: #fffdf5; box-shadow: 0 2px 8px rgba(0,0,0,0.04);}
    .small-note {font-size: 0.86rem; color: #666;}
    div[data-testid="stMetricValue"] {font-size: 1.45rem;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("🍳 Kitchen PNL & Variance Dashboard")
st.caption("Interactive Streamlit solution for the Data Analyst case study: Kitchen Level PNL and Variance Level PNL.")

with st.sidebar:
    st.header("Data Source")
    uploaded_file = st.file_uploader("Upload updated PNL Excel file", type=["xlsx"])
    st.caption("Leave blank to use the assignment file bundled with this submission.")

raw_df = load_data(uploaded_file)

with st.sidebar:
    st.header("Global Filters")
    month_labels = raw_df.sort_values("MONTH_DT")["MONTH_LABEL"].unique().tolist()
    selected_months = safe_select_all("Month", month_labels, key="month")
    selected_cities = safe_select_all("City", raw_df["CITY"].cat.categories.tolist(), key="city")
    selected_zones = safe_select_all("Zone", raw_df["ZONE_MAPPING"].cat.categories.tolist(), key="zone")
    selected_status = safe_select_all("Status", raw_df["STATUS"].cat.categories.tolist(), key="status")

    store_options = raw_df["STORE"].astype(str).sort_values().unique().tolist()
    selected_stores = st.multiselect("Store", options=store_options, default=[], placeholder="All stores")

    selected_revenue_cohort = safe_select_all("Revenue Cohort", raw_df["REVENUE_COHORT"].cat.categories.tolist(), key="revcohort")
    selected_cm_cohort = safe_select_all("CM Cohort", raw_df["CM_COHORT"].cat.categories.tolist(), key="cmcohort")
    selected_ebitda_cat = safe_select_all("EBITDA Category", raw_df["EBITDA_CATEGORY"].cat.categories.tolist(), key="ebitdacat")
    selected_ebitda_cohort = safe_select_all("EBITDA Cohort", raw_df["EBITDA_COHORT"].cat.categories.tolist(), key="ebitdacohort")

    st.divider()
    st.subheader("Range Filters")
    revenue_min, revenue_max = float(raw_df["NET_REVENUE"].min()), float(raw_df["NET_REVENUE"].max())
    ebitda_min, ebitda_max = float(raw_df["EBITDA"].min()), float(raw_df["EBITDA"].max())
    cm_min, cm_max = float(raw_df["CM"].min()), float(raw_df["CM"].max())

    revenue_range = st.slider("NET_REVENUE range", revenue_min, revenue_max, (revenue_min, revenue_max), step=50_000.0, format="₹%.0f")
    ebitda_range = st.slider("EBITDA range", ebitda_min, ebitda_max, (ebitda_min, ebitda_max), step=50_000.0, format="₹%.0f")
    cm_range = st.slider("CM range", cm_min, cm_max, (cm_min, cm_max), step=50_000.0, format="₹%.0f")

    st.divider()
    st.subheader("Variance Dashboard Filter")
    selected_variance = safe_select_all("Variance category", VARIANCE_CATEGORY_ORDER, key="variancecat")

filtered = raw_df[
    raw_df["MONTH_LABEL"].isin(selected_months)
    & raw_df["CITY"].isin(selected_cities)
    & raw_df["ZONE_MAPPING"].isin(selected_zones)
    & raw_df["STATUS"].isin(selected_status)
    & raw_df["REVENUE_COHORT"].isin(selected_revenue_cohort)
    & raw_df["CM_COHORT"].isin(selected_cm_cohort)
    & raw_df["EBITDA_CATEGORY"].isin(selected_ebitda_cat)
    & raw_df["EBITDA_COHORT"].isin(selected_ebitda_cohort)
    & raw_df["NET_REVENUE"].between(*revenue_range)
    & raw_df["EBITDA"].between(*ebitda_range)
    & raw_df["CM"].between(*cm_range)
].copy()
if selected_stores:
    filtered = filtered[filtered["STORE"].astype(str).isin(selected_stores)]

if filtered.empty:
    st.warning("No data available for the selected filters. Please adjust filters.")
    st.stop()

monthly = aggregate_monthly(filtered)

# Top KPI strip
kpi = {
    "Total Net Revenue": rupees(filtered["NET_REVENUE"].sum()),
    "Gross Margin %": pct(filtered["GM"].sum() / filtered["NET_REVENUE"].sum()),
    "CM %": pct(filtered["CM"].sum() / filtered["NET_REVENUE"].sum()),
    "EBITDA": rupees(filtered["EBITDA"].sum()),
    "EBITDA %": pct(filtered["EBITDA"].sum() / filtered["NET_REVENUE"].sum()),
    "Variance %": pct(filtered["VARIANCE"].sum() / filtered["NET_REVENUE"].sum()),
}
cols = st.columns(len(kpi))
for col, (label, value) in zip(cols, kpi.items()):
    col.metric(label, value)

st.markdown("<span class='small-note'>CM is derived from available post-food-cost margin because the source file does not provide a separate CM amount column.</span>", unsafe_allow_html=True)

# Tabs required by assignment
tab1, tab2, tab3, tab4 = st.tabs(["1. Kitchen Level PNL", "2. Variance Level PNL", "Insights", "Filtered Data"])

with tab1:
    st.subheader("Kitchen Level PNL")
    st.write("Filters used: Store, GM%, GM, CM%, CM, EBITDA, NET_REVENUE, Month, Revenue Cohort, CM Cohort, EBITDA Category and EBITDA Cohort.")

    left, right = st.columns([1.2, 1])
    with left:
        fig = px.line(
            monthly.sort_values("MONTH_DT"),
            x="MONTH_LABEL",
            y=["NET_REVENUE", "EBITDA", "GM"],
            markers=True,
            title="Monthly PNL Trend",
            labels={"value": "Amount", "MONTH_LABEL": "Month", "variable": "Metric"},
        )
        fig.update_layout(legend_title_text="Metric", hovermode="x unified")
        st.plotly_chart(fig, use_container_width=True)

    with right:
        city_summary = (
            filtered.groupby("CITY", observed=True)
            .agg(NET_REVENUE=("NET_REVENUE", "sum"), EBITDA=("EBITDA", "sum"), STORES=("STORE", "nunique"))
            .reset_index()
            .sort_values("NET_REVENUE", ascending=False)
        )
        fig = px.bar(city_summary, x="CITY", y="NET_REVENUE", color="EBITDA", title="Revenue by City with EBITDA Intensity")
        st.plotly_chart(fig, use_container_width=True)

    top_store_summary = (
        filtered.groupby("STORE", observed=True)
        .agg(
            NET_REVENUE=("NET_REVENUE", "sum"),
            GM=("GM", "sum"),
            CM=("CM", "sum"),
            EBITDA=("EBITDA", "sum"),
            VARIANCE=("VARIANCE", "sum"),
            MONTHS=("MONTH_LABEL", "nunique"),
        )
        .reset_index()
        .assign(
            GM_PCT=lambda x: x["GM"] / x["NET_REVENUE"],
            CM_PCT=lambda x: x["CM"] / x["NET_REVENUE"],
            EBITDA_PCT=lambda x: x["EBITDA"] / x["NET_REVENUE"],
            VARIANCE_PCT=lambda x: x["VARIANCE"] / x["NET_REVENUE"],
        )
        .sort_values("NET_REVENUE", ascending=False)
    )

    c1, c2 = st.columns(2)
    with c1:
        fig = px.bar(top_store_summary.head(15), x="NET_REVENUE", y="STORE", orientation="h", title="Top 15 Stores by Net Revenue")
        fig.update_layout(yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig, use_container_width=True)
    with c2:
        # Plotly marker size cannot be negative. Some stores have negative EBITDA,
        # so use a safe positive sizing metric while keeping EBITDA % on the y-axis.
        scatter_data = top_store_summary.copy()
        scatter_data["MARKER_SIZE"] = scatter_data["NET_REVENUE"].abs().clip(lower=1)
        fig = px.scatter(
            scatter_data,
            x="NET_REVENUE",
            y="EBITDA_PCT",
            size="MARKER_SIZE",
            hover_name="STORE",
            hover_data={"MARKER_SIZE": False, "EBITDA": ":,.0f", "NET_REVENUE": ":,.0f"},
            title="Store Profitability Matrix",
            labels={"EBITDA_PCT": "EBITDA %", "NET_REVENUE": "Net Revenue"},
        )
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("### Kitchen Snapshot Table")
    snapshot_cols = ["STORE", "NET_REVENUE", "GM", "GM_PCT", "CM", "CM_PCT", "EBITDA", "EBITDA_PCT", "VARIANCE", "VARIANCE_PCT", "MONTHS"]
    snapshot = top_store_summary[snapshot_cols].copy()
    st.dataframe(
        snapshot.style.format(
            {
                "NET_REVENUE": rupees,
                "GM": rupees,
                "GM_PCT": pct,
                "CM": rupees,
                "CM_PCT": pct,
                "EBITDA": rupees,
                "EBITDA_PCT": pct,
                "VARIANCE": rupees,
                "VARIANCE_PCT": pct,
            }
        ).background_gradient(subset=["EBITDA_PCT", "VARIANCE_PCT"]),
        use_container_width=True,
        height=520,
    )

with tab2:
    st.subheader("Variance Level PNL")
    variance_filtered = filtered[filtered["VARIANCE_CATEGORY"].isin(selected_variance)].copy()
    if variance_filtered.empty:
        st.warning("No rows available for the selected variance category.")
    else:
        st.markdown("### Sub-dashboard 1: Average Variance % by Revenue Category")
        avg_variance = (
            variance_filtered.groupby(["REVENUE_RANGE", "MONTH_DT", "MONTH_LABEL"], observed=True)
            .agg(AVG_VARIANCE_PCT=("VARIANCE_PCT", "mean"), KITCHENS=("STORE", "nunique"))
            .reset_index()
            .sort_values(["REVENUE_RANGE", "MONTH_DT"])
        )
        avg_pivot = avg_variance.pivot(index="REVENUE_RANGE", columns="MONTH_LABEL", values="AVG_VARIANCE_PCT").reindex(REVENUE_RANGE_ORDER)
        avg_pivot = avg_pivot[[m for m in month_labels if m in avg_pivot.columns]]

        fig = px.imshow(
            avg_pivot,
            text_auto=".2%",
            aspect="auto",
            title="Average Variance % Heatmap",
            labels={"x": "Month", "y": "Revenue Category", "color": "Average Variance %"},
        )
        st.plotly_chart(fig, use_container_width=True)
        st.dataframe(avg_pivot.style.format(pct), use_container_width=True)

        st.markdown("### Sub-dashboard 2: Store Count by Variance Filter and Revenue Range")
        store_count = (
            variance_filtered.groupby(["REVENUE_RANGE", "MONTH_DT", "MONTH_LABEL"], observed=True)
            .agg(STORE_COUNT=("STORE", "nunique"))
            .reset_index()
            .sort_values(["REVENUE_RANGE", "MONTH_DT"])
        )
        count_pivot = store_count.pivot(index="REVENUE_RANGE", columns="MONTH_LABEL", values="STORE_COUNT").reindex(REVENUE_RANGE_ORDER).fillna(0).astype(int)
        count_pivot = count_pivot[[m for m in month_labels if m in count_pivot.columns]]
        st.dataframe(count_pivot, use_container_width=True)

        fig = px.bar(
            store_count,
            x="MONTH_LABEL",
            y="STORE_COUNT",
            color="REVENUE_RANGE",
            barmode="group",
            title="Number of Kitchen Stores by Revenue Range and Month",
            category_orders={"REVENUE_RANGE": REVENUE_RANGE_ORDER, "MONTH_LABEL": month_labels},
        )
        st.plotly_chart(fig, use_container_width=True)

        variance_dist = variance_filtered.groupby("VARIANCE_CATEGORY", observed=True).agg(ROWS=("STORE", "count"), STORES=("STORE", "nunique")).reset_index()
        fig = px.pie(variance_dist, names="VARIANCE_CATEGORY", values="ROWS", title="Variance Category Distribution")
        st.plotly_chart(fig, use_container_width=True)

with tab3:
    st.subheader("Automatically Generated Insights")
    total_revenue = filtered["NET_REVENUE"].sum()
    total_ebitda = filtered["EBITDA"].sum()
    weighted_ebitda_pct = total_ebitda / total_revenue
    weighted_variance_pct = filtered["VARIANCE"].sum() / total_revenue
    best_city = filtered.groupby("CITY", observed=True)["NET_REVENUE"].sum().idxmax()
    best_city_revenue = filtered.groupby("CITY", observed=True)["NET_REVENUE"].sum().max()
    best_store = top_store_summary.iloc[0]["STORE"]
    best_store_revenue = top_store_summary.iloc[0]["NET_REVENUE"]
    neg_ebitda_pct = (filtered["EBITDA"] < 0).mean()
    highest_var_month = monthly.sort_values("VARIANCE_PCT", ascending=False).iloc[0]

    st.markdown(
        f"""
        - **Total filtered revenue:** {rupees(total_revenue)} across **{filtered['STORE'].nunique():,} stores** and **{filtered['MONTH_LABEL'].nunique()} months**.
        - **Weighted EBITDA margin:** {pct(weighted_ebitda_pct)}; **weighted variance impact:** {pct(weighted_variance_pct)}.
        - **Highest revenue city:** {best_city} with {rupees(best_city_revenue)} in filtered net revenue.
        - **Highest revenue store:** {best_store} with {rupees(best_store_revenue)} in filtered net revenue.
        - **Negative EBITDA row share:** {neg_ebitda_pct * 100:.1f}% of filtered store-month records.
        - **Highest variance % month:** {highest_var_month['MONTH_LABEL']} at {pct(highest_var_month['VARIANCE_PCT'])}.
        """
    )

    rev_mix = filtered.groupby("REVENUE_RANGE", observed=True).agg(STORES=("STORE", "nunique"), REVENUE=("NET_REVENUE", "sum")).reindex(REVENUE_RANGE_ORDER).reset_index()
    fig = px.treemap(rev_mix, path=["REVENUE_RANGE"], values="REVENUE", color="STORES", title="Revenue Mix by Fixed Revenue Range")
    st.plotly_chart(fig, use_container_width=True)

with tab4:
    st.subheader("Filtered Row-Level Data")
    display_cols = [
        "MONTH_LABEL", "CITY", "STORE", "STATUS", "ZONE_MAPPING", "ORDER_COUNT", "NET_REVENUE", "GM", "GM_PCT", "CM", "CM_PCT", "EBITDA", "EBITDA_PCT", "VARIANCE", "VARIANCE_PCT", "REVENUE_COHORT", "CM_COHORT", "EBITDA_CATEGORY", "EBITDA_COHORT", "REVENUE_RANGE", "VARIANCE_CATEGORY"
    ]
    out = filtered.sort_values(["MONTH_DT", "CITY", "STORE"])[display_cols]
    st.dataframe(out, use_container_width=True, height=560)
    csv = out.to_csv(index=False).encode("utf-8")
    st.download_button("Download filtered data as CSV", data=csv, file_name="filtered_kitchen_pnl.csv", mime="text/csv")
