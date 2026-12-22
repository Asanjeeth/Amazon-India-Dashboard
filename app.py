
import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path

# ============================================================
# 1. PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Amazon India | Sales Intelligence",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

DATA_PATH = Path("data/Amazon Sales Data India.xlsx")

ORANGE = "#FF9900"
GOLD = "#F5B942"
BLUE = "#4C9AFF"
GREEN = "#32C48D"
RED = "#F06A75"
PURPLE = "#A78BFA"

# ============================================================
# 2. PROFESSIONAL VISUAL THEME
# ============================================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap');

:root {
    --accent: #FF9900;
    --accent-light: #FFB84D;
    --navy: #101827;
    --muted: #98A5B8;
}

html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}

.stApp {
    background:
        radial-gradient(ellipse at 85% 0%, rgba(39, 83, 135, 0.17), transparent 38%),
        linear-gradient(145deg, #0D1421 0%, #111B2B 55%, #0C1420 100%);
}

.block-container {
    max-width: 1600px;
    padding: 2.2rem 3rem 3.5rem 3rem;
}

h1 {
    font-size: 2.45rem !important;
    font-weight: 800 !important;
    letter-spacing: -1.3px;
    color: #F5F7FB !important;
}

h2, h3 {
    font-weight: 700 !important;
    letter-spacing: -0.5px;
    color: #F5F7FB !important;
}

p, label {
    color: #C0CAD8;
}

[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #101A2A 0%, #111827 100%);
    border-right: 1px solid rgba(255,255,255,0.08);
}

[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    color: #F5F7FB !important;
}

[data-testid="stSidebar"] [data-testid="stExpander"] {
    border: 1px solid rgba(255,255,255,0.10);
    border-radius: 12px;
    background: rgba(255,255,255,0.025);
}

[data-baseweb="tag"] {
    background-color: rgba(255,153,0,0.20) !important;
    border: 1px solid rgba(255,153,0,0.35) !important;
}

[data-baseweb="tag"] span {
    color: #FFD08A !important;
}

[data-testid="stMetric"] {
    background: linear-gradient(
        145deg,
        rgba(30, 45, 65, 0.95),
        rgba(20, 31, 47, 0.95)
    );
    border: 1px solid rgba(255,255,255,0.10);
    border-top: 2px solid rgba(255,153,0,0.75);
    padding: 22px 20px;
    border-radius: 15px;
    min-height: 125px;
    box-shadow: 0 8px 24px rgba(0,0,0,0.15);
    transition: transform 0.2s ease, border-color 0.2s ease;
}

[data-testid="stMetric"]:hover {
    transform: translateY(-3px);
    border-color: rgba(255,153,0,0.55);
}

[data-testid="stMetricLabel"] {
    color: #AAB7C8 !important;
    font-size: 0.88rem !important;
    font-weight: 600 !important;
}

[data-testid="stMetricValue"] {
    color: #FFFFFF !important;
    font-size: 1.65rem !important;
    font-weight: 800 !important;
    letter-spacing: -0.7px;
}

[data-testid="stMetricDelta"] {
    font-size: 0.78rem;
}

[data-testid="stTabs"] [role="tablist"] {
    gap: 10px;
    border-bottom: 1px solid rgba(255,255,255,0.10);
}

[data-testid="stTabs"] button {
    border-radius: 9px 9px 0 0;
    font-weight: 650;
    padding: 12px 18px;
}

[data-testid="stTabs"] button[aria-selected="true"] {
    color: #FFB84D !important;
    border-bottom: 3px solid #FF9900 !important;
}

div[data-testid="stPlotlyChart"] {
    background: linear-gradient(
        145deg,
        rgba(25, 39, 58, 0.85),
        rgba(17, 29, 45, 0.85)
    );
    border: 1px solid rgba(255,255,255,0.09);
    border-radius: 15px;
    padding: 10px;
    box-shadow: 0 8px 24px rgba(0,0,0,0.12);
}

div[data-testid="stDataFrame"] {
    border: 1px solid rgba(255,255,255,0.10);
    border-radius: 12px;
    overflow: hidden;
}

hr {
    border-color: rgba(255,255,255,0.10) !important;
    margin: 1.8rem 0 !important;
}

.stButton button {
    border-radius: 9px;
}

.hero {
    background:
        radial-gradient(circle at 90% 15%, rgba(255,153,0,0.18), transparent 35%),
        linear-gradient(115deg, #1A2B43, #172438 60%, #202C3C);
    border: 1px solid rgba(255,255,255,0.11);
    border-left: 4px solid #FF9900;
    border-radius: 18px;
    padding: 25px 30px;
    margin: 8px 0 25px 0;
}

.hero-kicker {
    color: #FFB84D;
    text-transform: uppercase;
    letter-spacing: 2px;
    font-size: 0.72rem;
    font-weight: 800;
}

.hero-title {
    color: #FFFFFF;
    font-size: 2rem;
    font-weight: 800;
    margin-top: 8px;
    letter-spacing: -0.8px;
}

.hero-subtitle {
    color: #B7C4D5;
    font-size: 0.95rem;
    margin-top: 7px;
}

.section-intro {
    color: #98A5B8;
    font-size: 0.88rem;
    margin-top: -8px;
    margin-bottom: 18px;
}

.footer {
    text-align: center;
    color: #8492A6;
    font-size: 0.78rem;
    padding: 12px;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# 3. DATA LOADING AND VALIDATION
# ============================================================

@st.cache_data
def load_data():

    if not DATA_PATH.exists():
        raise FileNotFoundError(
            f"Dataset not found: {DATA_PATH}"
        )

    data = pd.read_excel(DATA_PATH)

    required_columns = [
        "Order_ID",
        "Order_Date",
        "Category",
        "Product",
        "Quantity",
        "Unit_Price_INR",
        "Discount_Pct",
        "Total_Sales_INR",
        "Profit_INR",
        "Payment_Method",
        "Fulfillment",
        "Order_Status",
        "Ship_State"
    ]

    missing = set(required_columns) - set(data.columns)

    if missing:
        raise ValueError(
            f"Missing columns: {sorted(missing)}"
        )

    data["Order_Date"] = pd.to_datetime(
        data["Order_Date"],
        errors="coerce"
    )

    data = data.dropna(subset=["Order_Date"]).copy()

    return data


try:
    df = load_data()

except Exception as error:
    st.error(f"Dataset loading failed: {error}")
    st.stop()


# ============================================================
# 4. HELPER FUNCTIONS
# ============================================================

def inr(value):
    return f"₹{value:,.2f}"


def compact_inr(value):

    value = float(value)

    if abs(value) >= 10_000_000:
        return f"₹{value / 10_000_000:.2f} Cr"

    if abs(value) >= 100_000:
        return f"₹{value / 100_000:.2f} L"

    return f"₹{value:,.0f}"


def chart_style(fig, height=420):

    fig.update_layout(
        template="plotly_dark",
        height=height,
        margin=dict(l=25, r=25, t=65, b=35),
        font=dict(
            family="DM Sans",
            size=12,
            color="#C7D2E1"
        ),
        title=dict(
            font=dict(size=16, color="#F5F7FB"),
            x=0.03
        ),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1
        ),
        hoverlabel=dict(
            bgcolor="#172438",
            font_color="#FFFFFF"
        )
    )

    fig.update_xaxes(
        showgrid=False,
        automargin=True,
        zeroline=False
    )

    fig.update_yaxes(
        gridcolor="rgba(255,255,255,0.08)",
        automargin=True,
        zeroline=False
    )

    return fig


def show_currency_table(data, currency_columns):

    styled = data.style.format({
        column: "₹{:,.2f}"
        for column in currency_columns
    })

    st.dataframe(
        styled,
        use_container_width=True,
        hide_index=True
    )


def section_heading(title, description):

    st.subheader(title)

    st.markdown(
        f'<div class="section-intro">{description}</div>',
        unsafe_allow_html=True
    )


# ============================================================
# 5. SIDEBAR AND FILTERS
# ============================================================

st.sidebar.markdown("## 📊 Control Centre")
st.sidebar.caption("Configure your business reporting view.")

min_date = df["Order_Date"].min().date()
max_date = df["Order_Date"].max().date()

with st.sidebar.expander("📅 Reporting Period", expanded=True):

    date_range = st.date_input(
        "Select date range",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date
    )

with st.sidebar.expander("📦 Products & Categories", expanded=True):

    all_categories = sorted(df["Category"].dropna().unique())

    st.caption("Tick the categories to include in your analysis.")

    categories = []

    for index, category in enumerate(all_categories):

        selected = st.checkbox(
            category,
            value=True,
            key=f"category_filter_{index}"
        )

        if selected:
            categories.append(category)

    st.caption(
        f"{len(categories)} of {len(all_categories)} categories selected"
    )

with st.sidebar.expander("📍 Geography", expanded=False):

    states = st.multiselect(
        "States",
        sorted(df["Ship_State"].dropna().unique()),
        default=sorted(df["Ship_State"].dropna().unique())
    )

with st.sidebar.expander("💳 Payment & Fulfillment", expanded=False):

    payments = st.multiselect(
        "Payment methods",
        sorted(df["Payment_Method"].dropna().unique()),
        default=sorted(df["Payment_Method"].dropna().unique())
    )

    fulfillments = st.multiselect(
        "Fulfillment methods",
        sorted(df["Fulfillment"].dropna().unique()),
        default=sorted(df["Fulfillment"].dropna().unique())
    )

st.sidebar.divider()

st.sidebar.caption(
    "Source: Amazon Sales Data India.xlsx"
)

st.sidebar.caption(
    "All financial KPIs use delivered orders only."
)


# ============================================================
# 6. FILTER VALIDATION
# ============================================================

if not isinstance(date_range, (tuple, list)) or len(date_range) != 2:

    st.warning("Please select both a start date and an end date.")
    st.stop()

start_date, end_date = date_range

if start_date > end_date:

    st.error("Start date cannot be after end date.")
    st.stop()


# ============================================================
# 7. FILTER DATA
# ============================================================

filtered = df[
    (df["Order_Date"].dt.date >= start_date)
    & (df["Order_Date"].dt.date <= end_date)
    & (df["Category"].isin(categories))
    & (df["Ship_State"].isin(states))
    & (df["Payment_Method"].isin(payments))
    & (df["Fulfillment"].isin(fulfillments))
].copy()

if filtered.empty:

    st.warning(
        "No records match these filters. "
        "Try changing your selections."
    )
    st.stop()


delivered = filtered[
    filtered["Order_Status"] == "Delivered"
].copy()

shipped = filtered[
    filtered["Order_Status"] == "Shipped"
].copy()

returned = filtered[
    filtered["Order_Status"] == "Returned"
].copy()

cancelled = filtered[
    filtered["Order_Status"] == "Cancelled"
].copy()


# ============================================================
# 8. KPI CALCULATIONS
# ============================================================

total_orders = filtered["Order_ID"].nunique()

delivered_orders = delivered["Order_ID"].nunique()

completed_sales = delivered["Total_Sales_INR"].sum()

completed_profit = delivered["Profit_INR"].sum()

delivered_aov = (
    completed_sales / delivered_orders
    if delivered_orders else 0
)

profit_margin = (
    completed_profit / completed_sales * 100
    if completed_sales else 0
)

return_rate = (
    returned["Order_ID"].nunique() / total_orders * 100
    if total_orders else 0
)

cancellation_rate = (
    cancelled["Order_ID"].nunique() / total_orders * 100
    if total_orders else 0
)


# ============================================================
# 9. DASHBOARD HERO
# ============================================================

st.markdown("""
<div class="hero">
    <div class="hero-kicker">Business Intelligence Platform</div>
    <div class="hero-title">Amazon India Sales Intelligence</div>
    <div class="hero-subtitle">
        A unified view of revenue, profitability, customer orders,
        product performance and regional business activity.
    </div>
</div>
""", unsafe_allow_html=True)

st.markdown(
    f"**Reporting period:** {start_date.strftime('%d %b %Y')} "
    f"— {end_date.strftime('%d %b %Y')}"
)

st.divider()


# ============================================================
# 10. EXECUTIVE OVERVIEW
# ============================================================

section_heading(
    "Executive Overview",
    "The key financial indicators of your selected business period."
)

col1, col2, col3, col4 = st.columns(4, gap="medium")

with col1:
    st.metric(
        "Completed Sales",
        compact_inr(completed_sales),
        help=f"Exact value: {inr(completed_sales)}"
    )

with col2:
    st.metric(
        "Completed Profit",
        compact_inr(completed_profit),
        help=f"Exact value: {inr(completed_profit)}"
    )

with col3:
    st.metric(
        "Delivered Orders",
        f"{delivered_orders:,}"
    )

with col4:
    st.metric(
        "Profit Margin",
        f"{profit_margin:.2f}%"
    )

st.markdown("### Order Health")

col1, col2, col3, col4 = st.columns(4, gap="medium")

with col1:
    st.metric(
        "Total Orders",
        f"{total_orders:,}"
    )

with col2:
    st.metric(
        "Average Order Value",
        inr(delivered_aov)
    )

with col3:
    st.metric(
        "Return Rate",
        f"{return_rate:.2f}%"
    )

with col4:
    st.metric(
        "Cancellation Rate",
        f"{cancellation_rate:.2f}%"
    )

st.caption(
    "Financial KPIs use delivered orders only. "
    "Order-status rates use all filtered orders."
)

st.divider()


# ============================================================
# 11. DASHBOARD NAVIGATION
# ============================================================

overview_tab, products_tab, operations_tab, geography_tab = st.tabs([
    "📈 Overview",
    "📦 Products",
    "🚚 Operations",
    "🌍 Geography"
])


# ============================================================
# TAB 1 — OVERVIEW
# ============================================================

with overview_tab:

    section_heading(
        "Sales & Profitability",
        "Track financial performance over time using delivered orders."
    )

    if not delivered.empty:

        monthly = (
            delivered
            .set_index("Order_Date")
            .resample("MS")
            .agg(
                Sales=("Total_Sales_INR", "sum"),
                Profit=("Profit_INR", "sum")
            )
            .reset_index()
        )

        monthly["Month"] = monthly["Order_Date"].dt.strftime("%b %Y")

        left, right = st.columns(2, gap="large")

        with left:

            fig = px.area(
                monthly,
                x="Month",
                y="Sales",
                markers=True,
                title="Monthly Delivered Sales"
            )

            fig.update_traces(
                line=dict(color=ORANGE, width=3),
                fillcolor="rgba(255,153,0,0.13)"
            )

            fig.update_yaxes(
                tickprefix="₹",
                tickformat="~s"
            )

            chart_style(fig)

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        with right:

            fig = px.line(
                monthly,
                x="Month",
                y="Profit",
                markers=True,
                title="Monthly Delivered Profit"
            )

            fig.update_traces(
                line=dict(color=BLUE, width=3),
                marker=dict(size=6)
            )

            fig.update_yaxes(
                tickprefix="₹",
                tickformat="~s"
            )

            chart_style(fig)

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        st.caption(
            "The last month may contain partial-month data. "
            "Compare it cautiously with complete months."
        )

    else:

        st.info("No delivered orders in this reporting period.")

    st.divider()

    section_heading(
        "Business Highlights",
        "A quick look at the strongest category in the selected period."
    )

    if not delivered.empty and completed_sales > 0:

        category_sales = (
            delivered.groupby("Category")["Total_Sales_INR"]
            .sum()
            .sort_values(ascending=False)
        )

        if not category_sales.empty:

            top_category = category_sales.index[0]

            category_share = (
                category_sales.iloc[0] / completed_sales * 100
            )

            col1, col2 = st.columns(2, gap="large")

            with col1:
                st.metric(
                    "Leading Category",
                    top_category
                )

            with col2:
                st.metric(
                    "Share of Delivered Sales",
                    f"{category_share:.1f}%"
                )


# ============================================================
# TAB 2 — PRODUCT PERFORMANCE
# ============================================================

with products_tab:

    section_heading(
        "Category Performance",
        "Compare sales, profit and product volume across categories."
    )

    if not delivered.empty:

        category_data = (
            delivered.groupby("Category")
            .agg(
                Sales=("Total_Sales_INR", "sum"),
                Profit=("Profit_INR", "sum"),
                Units=("Quantity", "sum"),
                Orders=("Order_ID", "nunique")
            )
            .reset_index()
            .sort_values("Sales", ascending=False)
        )

        left, right = st.columns(2, gap="large")

        with left:

            fig = px.bar(
                category_data,
                x="Category",
                y="Sales",
                title="Delivered Sales by Category",
                color="Sales",
                color_continuous_scale=["#633B18", ORANGE, GOLD]
            )

            fig.update_yaxes(
                tickprefix="₹",
                tickformat="~s"
            )

            chart_style(fig, 440)

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        with right:

            fig = px.bar(
                category_data,
                x="Category",
                y="Profit",
                title="Delivered Profit by Category",
                color="Profit",
                color_continuous_scale=["#17375B", BLUE, "#8CC7FF"]
            )

            fig.update_yaxes(
                tickprefix="₹",
                tickformat="~s"
            )

            chart_style(fig, 440)

            st.plotly_chart(
                fig,
                use_container_width=True
            )

        st.markdown("### Category Details")

        show_currency_table(
            category_data,
            ["Sales", "Profit"]
        )

    st.divider()

    section_heading(
        "Top 10 Products",
        "Products ranked by completed sales value."
    )

    if not delivered.empty:

        products = (
            delivered.groupby("Product")
            .agg(
                Sales=("Total_Sales_INR", "sum"),
                Profit=("Profit_INR", "sum"),
                Units=("Quantity", "sum"),
                Orders=("Order_ID", "nunique")
            )
            .reset_index()
            .nlargest(10, "Sales")
            .sort_values("Sales", ascending=True)
        )

        fig = px.bar(
            products,
            x="Sales",
            y="Product",
            orientation="h",
            title="Top Products by Delivered Sales",
            color="Sales",
            color_continuous_scale=["#633B18", ORANGE, GOLD]
        )

        fig.update_xaxes(
            tickprefix="₹",
            tickformat="~s"
        )

        chart_style(fig, 520)

        st.plotly_chart(
            fig,
            use_container_width=True
        )

        st.markdown("### Product Details")

        show_currency_table(
            products.sort_values("Sales", ascending=False),
            ["Sales", "Profit"]
        )


# ============================================================
# TAB 3 — OPERATIONS
# ============================================================

with operations_tab:

    section_heading(
        "Order Status Analysis",
        "Understand how orders move through the business."
    )

    status_data = (
        filtered["Order_Status"]
        .value_counts()
        .rename_axis("Status")
        .reset_index(name="Orders")
    )

    status_colors = {
        "Delivered": GREEN,
        "Shipped": BLUE,
        "Returned": GOLD,
        "Cancelled": RED
    }

    left, right = st.columns(2, gap="large")

    with left:

        fig = px.pie(
            status_data,
            names="Status",
            values="Orders",
            hole=0.58,
            title="Order Status Distribution",
            color="Status",
            color_discrete_map=status_colors
        )

        fig.update_traces(
            textposition="inside",
            textinfo="percent+label"
        )

        chart_style(fig, 440)

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    with right:

        fig = px.bar(
            status_data,
            x="Status",
            y="Orders",
            text="Orders",
            title="Orders by Status",
            color="Status",
            color_discrete_map=status_colors
        )

        fig.update_traces(
            textposition="outside"
        )

        chart_style(fig, 440)

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    col1, col2, col3, col4 = st.columns(4, gap="medium")

    with col1:
        st.metric(
            "Delivered",
            f"{delivered_orders:,}"
        )

    with col2:
        st.metric(
            "Shipped / In Transit",
            f"{shipped['Order_ID'].nunique():,}"
        )

    with col3:
        st.metric(
            "Returned",
            f"{returned['Order_ID'].nunique():,}"
        )

    with col4:
        st.metric(
            "Cancelled",
            f"{cancelled['Order_ID'].nunique():,}"
        )

    st.divider()

    section_heading(
        "Payment & Fulfillment",
        "Explore how customers pay and how orders are fulfilled."
    )

    left, right = st.columns(2, gap="large")

    with left:

        payment_data = (
            filtered["Payment_Method"]
            .value_counts()
            .rename_axis("Payment Method")
            .reset_index(name="Orders")
        )

        fig = px.bar(
            payment_data,
            x="Payment Method",
            y="Orders",
            title="Orders by Payment Method",
            color="Orders",
            color_continuous_scale=["#17375B", BLUE, "#8CC7FF"]
        )

        chart_style(fig, 440)

        st.plotly_chart(
            fig,
            use_container_width=True
        )

    with right:

        fulfillment_data = (
            filtered["Fulfillment"]
            .value_counts()
            .rename_axis("Fulfillment")
            .reset_index(name="Orders")
        )

        fig = px.bar(
            fulfillment_data,
            x="Fulfillment",
            y="Orders",
            title="Orders by Fulfillment Method",
            color="Orders",
            color_continuous_scale=["#633B18", ORANGE, GOLD]
        )

        chart_style(fig, 440)

        st.plotly_chart(
            fig,
            use_container_width=True
        )


# ============================================================
# TAB 4 — GEOGRAPHIC PERFORMANCE
# ============================================================

with geography_tab:

    section_heading(
        "Geographic Performance",
        "Compare completed business performance across Indian states."
    )

    if not delivered.empty:

        geography = (
            delivered.groupby("Ship_State")
            .agg(
                Sales=("Total_Sales_INR", "sum"),
                Profit=("Profit_INR", "sum"),
                Orders=("Order_ID", "nunique")
            )
            .reset_index()
            .sort_values("Sales", ascending=False)
        )

        fig = px.bar(
            geography.sort_values("Sales", ascending=True),
            x="Sales",
            y="Ship_State",
            orientation="h",
            title="Delivered Sales by State",
            color="Sales",
            color_continuous_scale=["#633B18", ORANGE, GOLD]
        )

        fig.update_xaxes(
            tickprefix="₹",
            tickformat="~s"
        )

        chart_style(fig, 540)

        st.plotly_chart(
            fig,
            use_container_width=True
        )

        st.markdown("### State-wise Performance")

        show_currency_table(
            geography,
            ["Sales", "Profit"]
        )

    else:

        st.info("No delivered orders for the selected geography.")


# ============================================================
# 12. FOOTER
# ============================================================

st.divider()

st.markdown("""
<div class="footer">
    <strong>AMAZON INDIA · SALES INTELLIGENCE</strong><br>
    Built with Python · Pandas · Plotly · Streamlit<br>
    Financial KPIs are based on delivered orders.
    Order-status metrics use all filtered orders.
</div>
""", unsafe_allow_html=True)
