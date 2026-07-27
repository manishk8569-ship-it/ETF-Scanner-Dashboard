"""
Interactive ETF Screener Dashboard (Streamlit)
================================================
Author: Manish Kumar Solanki

A live, browser-based version of the top-100 ETF screener. Reuses the data
pipeline from etf_top100.py (must sit in the same folder).

Run:
    pip3 install streamlit
    streamlit run etf_app.py

A browser tab opens automatically at http://localhost:8501.
Tick "Use demo data" in the sidebar to explore without internet.
"""

import pandas as pd
import streamlit as st

try:
    from etf_screener import (TICKERS, NAMES, CATEGORY, START, END, YTD_START,
                              download_prices, generate_demo_prices, compute_metrics)
except ImportError:
    st.error("app.py must be in the same folder as etf_screener.py. "
             "Run streamlit from inside the src/ folder.")
    st.stop()

st.set_page_config(page_title="ETF Screener Dashboard", layout="wide")

# ---------------------------------------------------------------------------
# Data loading (cached so the 184-ticker download runs once, not per click)
# ---------------------------------------------------------------------------

@st.cache_data(ttl=3600, show_spinner="Downloading market data (1-2 min on first run)...")
def load_data(demo: bool):
    prices = generate_demo_prices(TICKERS) if demo else download_prices(TICKERS, START, END)
    metrics, cum_curves, returns = compute_metrics(prices)
    cum_df = pd.DataFrame(cum_curves)
    return metrics, cum_df

# ---------------------------------------------------------------------------
# Sidebar controls
# ---------------------------------------------------------------------------

st.sidebar.title("Controls")
demo = st.sidebar.checkbox("Use demo data (no internet)", value=False)
metrics, cum_df = load_data(demo)

all_categories = sorted(metrics["Category"].unique())
chosen_cats = st.sidebar.multiselect("Categories", all_categories, default=all_categories)

rank_by = st.sidebar.selectbox("Rank by", ["YTD Return", "Sharpe (2y)", "Ann. Return (2y)"])
top_n = st.sidebar.slider("Show top N", min_value=10, max_value=len(metrics), value=50, step=10)

filtered = (metrics[metrics["Category"].isin(chosen_cats)]
            .sort_values(rank_by, ascending=False)
            .head(top_n)
            .reset_index(drop=True))
filtered["Rank"] = filtered.index + 1

# ---------------------------------------------------------------------------
# Main layout
# ---------------------------------------------------------------------------

st.title("ETF Screener Dashboard")
st.caption(f"{len(metrics)} liquid non-leveraged ETFs screened | ranked by {rank_by} | "
           f"period {START} to {END} | YTD from {YTD_START} | "
           f"data: {'DEMO (synthetic)' if demo else 'live (Yahoo Finance)'}")

if len(filtered) == 0:
    st.warning("No ETFs match the current filters.")
    st.stop()

# headline numbers
leader = filtered.iloc[0]
c1, c2, c3 = st.columns(3)
c1.metric("Leader", f"{leader['Ticker']}", leader["Name"])
c2.metric(f"Leader {rank_by}",
          f"{leader[rank_by]:.1%}" if rank_by != "Sharpe (2y)" else f"{leader[rank_by]:.2f}")
c3.metric("Funds shown", f"{len(filtered)}")

# ranked table (percent columns scaled for display)
display = filtered[["Rank", "Ticker", "Name", "Category", "YTD Return",
                    "Ann. Return (2y)", "Ann. Volatility", "Sharpe (2y)", "Max Drawdown"]].copy()
for col in ["YTD Return", "Ann. Return (2y)", "Ann. Volatility", "Max Drawdown"]:
    display[col] = display[col] * 100
st.dataframe(
    display,
    hide_index=True,
    use_container_width=True,
    column_config={
        "YTD Return": st.column_config.NumberColumn(format="%.1f%%"),
        "Ann. Return (2y)": st.column_config.NumberColumn(format="%.1f%%"),
        "Ann. Volatility": st.column_config.NumberColumn(format="%.1f%%"),
        "Max Drawdown": st.column_config.NumberColumn(format="%.1f%%"),
        "Sharpe (2y)": st.column_config.NumberColumn(format="%.2f"),
    },
)

# charts
left, right = st.columns(2)

with left:
    st.subheader(f"Top 20 by {rank_by}")
    bar_data = filtered.head(20).set_index("Ticker")[[rank_by]]
    st.bar_chart(bar_data, height=380)

with right:
    st.subheader("Risk vs Return")
    st.scatter_chart(filtered, x="Ann. Volatility", y="YTD Return",
                     color="Category", height=380)

# cumulative curves for selected funds
st.subheader("Cumulative return (growth of 1 unit)")
default_sel = filtered["Ticker"].head(5).tolist()
selected = st.multiselect("Select ETFs to plot", filtered["Ticker"].tolist(),
                          default=default_sel)
if selected:
    st.line_chart(cum_df[selected], height=420)

st.caption("Excludes leveraged/inverse products. In-sample, backward-looking analysis — "
           "past leadership is not a recommendation. Educational project, not investment advice.")
