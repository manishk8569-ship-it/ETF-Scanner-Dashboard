"""
Top-100 ETF Performance Screener & Dashboard
=============================================
Author: Manish Kumar Solanki

Screens a ~150-fund universe of liquid, NON-LEVERAGED ETFs (broad market,
sectors, countries, factors, commodities, thematics, fixed income, crypto
ETPs), ranks them empirically by 2026 year-to-date return from downloaded
market data, and builds an Excel dashboard for the top 100.

Why a screened universe instead of a copied "top 100" list: the literal
best-performing ETFs are dominated by 2x leveraged single-stock products
that no advisor would recommend, and no public source publishes a clean
ranked top-100 of investable funds. Ranking a defensible universe from
raw data is the methodology a real analyst would use.

Dashboard tabs:
  1. Top 100        — ranked table + top-20 YTD bar chart + risk/return scatter
  2. Top 10 Curves  — cumulative return lines for the 10 leaders
  3. Correlation    — heat-shaded matrix for the top 20
  4. Full Universe  — every screened fund with all metrics

Usage:
    python etf_screener.py            # live data via yfinance (takes ~1-2 min)
    python etf_screener.py --demo     # synthetic data, offline test

Requires: numpy, pandas, openpyxl, yfinance
"""

import argparse

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# UNIVERSE — ~150 liquid, non-leveraged ETFs, grouped by category.
# Deliberately excludes leveraged/inverse products and tiny niche funds.
# ---------------------------------------------------------------------------

UNIVERSE = {
    "Broad US Equity": {
        "SPY": "SPDR S&P 500", "VOO": "Vanguard S&P 500", "VTI": "Vanguard Total Market",
        "QQQ": "Invesco QQQ (Nasdaq-100)", "DIA": "SPDR Dow Jones", "IWM": "iShares Russell 2000",
        "MDY": "SPDR S&P MidCap 400", "RSP": "Invesco S&P 500 Equal Weight",
    },
    "US Sector": {
        "XLK": "Technology Select SPDR", "XLE": "Energy Select SPDR", "XLF": "Financial Select SPDR",
        "XLV": "Health Care Select SPDR", "XLI": "Industrial Select SPDR", "XLB": "Materials Select SPDR",
        "XLU": "Utilities Select SPDR", "XLY": "Consumer Discretionary SPDR", "XLP": "Consumer Staples SPDR",
        "XLC": "Communication Services SPDR", "XLRE": "Real Estate Select SPDR",
        "SMH": "VanEck Semiconductor", "SOXX": "iShares Semiconductor", "PSI": "Invesco Semiconductors",
        "XSD": "SPDR S&P Semiconductor", "IGV": "iShares Software", "XBI": "SPDR S&P Biotech",
        "IBB": "iShares Biotechnology", "IHI": "iShares Medical Devices", "ITA": "iShares Aerospace & Defense",
        "PPA": "Invesco Aerospace & Defense", "XAR": "SPDR Aerospace & Defense",
        "KRE": "SPDR Regional Banking", "KBE": "SPDR S&P Bank", "IAI": "iShares Broker-Dealers",
        "KIE": "SPDR Insurance", "XOP": "SPDR Oil & Gas E&P", "OIH": "VanEck Oil Services",
        "IEO": "iShares Oil & Gas E&P", "PXJ": "Invesco Oil & Gas Services", "FCG": "First Trust Natural Gas",
        "AMLP": "Alerian MLP", "XTL": "SPDR S&P Telecom", "XRT": "SPDR S&P Retail",
        "XHB": "SPDR Homebuilders", "ITB": "iShares Home Construction",
    },
    "International / Country": {
        "EFA": "iShares MSCI EAFE", "VEA": "Vanguard FTSE Developed", "IEFA": "iShares Core MSCI EAFE",
        "VWO": "Vanguard FTSE Emerging", "EEM": "iShares MSCI Emerging", "IEMG": "iShares Core MSCI EM",
        "VXUS": "Vanguard Total Intl", "ACWI": "iShares MSCI ACWI", "VT": "Vanguard Total World",
        "EWJ": "iShares Japan", "DXJ": "WisdomTree Japan Hedged", "EWY": "iShares South Korea",
        "EWT": "iShares Taiwan", "INDA": "iShares India", "EPI": "WisdomTree India Earnings",
        "FXI": "iShares China Large-Cap", "MCHI": "iShares MSCI China", "KWEB": "KraneShares China Internet",
        "CQQQ": "Invesco China Technology", "EWZ": "iShares Brazil", "FLBR": "Franklin FTSE Brazil",
        "EWW": "iShares Mexico", "ARGT": "Global X Argentina", "ECH": "iShares Chile",
        "EWG": "iShares Germany", "EWU": "iShares United Kingdom", "EWQ": "iShares France",
        "EWI": "iShares Italy", "EWP": "iShares Spain", "EWL": "iShares Switzerland",
        "EWN": "iShares Netherlands", "EWD": "iShares Sweden", "EWC": "iShares Canada",
        "EWA": "iShares Australia", "EWS": "iShares Singapore", "EWM": "iShares Malaysia",
        "EWH": "iShares Hong Kong", "GREK": "Global X Greece", "TUR": "iShares Turkey",
        "EPOL": "iShares Poland", "EIDO": "iShares Indonesia", "THD": "iShares Thailand",
        "VNM": "VanEck Vietnam", "EZA": "iShares South Africa", "EIS": "iShares Israel",
        "KSA": "iShares Saudi Arabia", "EMEQ": "Nomura Focused EM Equity",
    },
    "Factor / Dividend": {
        "VUG": "Vanguard Growth", "VTV": "Vanguard Value", "IWF": "iShares Russell 1000 Growth",
        "IWD": "iShares Russell 1000 Value", "MTUM": "iShares Momentum Factor",
        "SPMO": "Invesco S&P 500 Momentum", "QUAL": "iShares Quality Factor",
        "VLUE": "iShares Value Factor", "USMV": "iShares Min Volatility",
        "SPLV": "Invesco Low Volatility", "SPHB": "Invesco S&P 500 High Beta",
        "SCHD": "Schwab US Dividend Equity", "VYM": "Vanguard High Dividend",
        "DVY": "iShares Select Dividend", "HDV": "iShares Core High Dividend",
        "COWZ": "Pacer US Cash Cows 100", "MOAT": "VanEck Morningstar Wide Moat",
    },
    "Commodity / Metals & Miners": {
        "GLD": "SPDR Gold Shares", "IAU": "iShares Gold Trust", "SLV": "iShares Silver Trust",
        "GDX": "VanEck Gold Miners", "GDXJ": "VanEck Junior Gold Miners", "SIL": "Global X Silver Miners",
        "PPLT": "abrdn Platinum", "PALL": "abrdn Palladium", "CPER": "US Copper Index",
        "COPX": "Global X Copper Miners", "URA": "Global X Uranium", "URNM": "Sprott Uranium Miners",
        "NLR": "VanEck Uranium & Nuclear", "LIT": "Global X Lithium & Battery",
        "REMX": "VanEck Rare Earth", "XME": "SPDR Metals & Mining", "PICK": "iShares Global Metals & Mining",
        "SLX": "VanEck Steel", "MOO": "VanEck Agribusiness",
        "USO": "US Oil Fund", "BNO": "US Brent Oil Fund", "UNG": "US Natural Gas Fund",
        "UGA": "US Gasoline Fund", "DBE": "Invesco DB Energy", "DBO": "Invesco DB Oil",
        "DBC": "Invesco DB Commodity", "PDBC": "Invesco Optimum Yield Commodity",
        "GSG": "iShares S&P GSCI Commodity", "DBA": "Invesco DB Agriculture",
    },
    "Thematic": {
        "ARKK": "ARK Innovation", "ARKW": "ARK Next Gen Internet", "ARKG": "ARK Genomic Revolution",
        "ARKQ": "ARK Autonomous Tech & Robotics", "ARKF": "ARK Fintech Innovation",
        "BOTZ": "Global X Robotics & AI", "ROBO": "ROBO Global Robotics", "AIQ": "Global X AI & Technology",
        "IRBO": "iShares Robotics & AI", "HACK": "Amplify Cybersecurity", "CIBR": "First Trust Cybersecurity",
        "BUG": "Global X Cybersecurity", "SKYY": "First Trust Cloud Computing", "WCLD": "WisdomTree Cloud",
        "FDN": "First Trust Dow Jones Internet", "TAN": "Invesco Solar", "ICLN": "iShares Clean Energy",
        "FAN": "First Trust Wind Energy", "PHO": "Invesco Water Resources", "PAVE": "Global X US Infrastructure",
        "JETS": "US Global Jets", "ESPO": "VanEck Video Gaming & eSports", "BETZ": "Roundhill Sports Betting",
        "UFO": "Procure Space", "TINY": "ProShares Nanotechnology", "BLOK": "Amplify Blockchain",
        "BITQ": "Bitwise Crypto Innovators", "IBIT": "iShares Bitcoin Trust", "FBTC": "Fidelity Bitcoin Fund",
        "ETHA": "iShares Ethereum Trust", "BWET": "Breakwave Tanker Shipping", "BDRY": "Breakwave Dry Bulk",
        "BOAT": "SonicShares Global Shipping",
    },
    "Fixed Income / Real Estate": {
        "TLT": "iShares 20+ Yr Treasury", "IEF": "iShares 7-10 Yr Treasury", "SHY": "iShares 1-3 Yr Treasury",
        "AGG": "iShares Core US Aggregate", "BND": "Vanguard Total Bond", "LQD": "iShares IG Corporate",
        "HYG": "iShares High Yield", "EMB": "iShares EM Bonds", "TIP": "iShares TIPS",
        "MUB": "iShares Muni Bond", "PFF": "iShares Preferred", "CWB": "SPDR Convertible Securities",
        "VNQ": "Vanguard Real Estate", "IYR": "iShares US Real Estate",
    },
}

# Flatten
NAMES = {t: n for cat in UNIVERSE.values() for t, n in cat.items()}
CATEGORY = {t: cat_name for cat_name, cat in UNIVERSE.items() for t in cat}
TICKERS = list(NAMES.keys())

START = "2024-07-01"
END = "2026-07-28"
YTD_START = "2026-01-01"
RISK_FREE_RATE = 0.02
TRADING_DAYS = 252
TOP_N = 100


# ---------------------------------------------------------------------------
# DATA
# ---------------------------------------------------------------------------

def download_prices(tickers, start, end):
    """Batch download, resilient to individual ticker failures."""
    import yfinance as yf
    print(f"Downloading {len(tickers)} ETFs (this can take a minute)...")
    data = yf.download(tickers, start=start, end=end, auto_adjust=True, progress=True)
    prices = data["Close"] if isinstance(data.columns, pd.MultiIndex) else data

    missing = [t for t in tickers if t not in prices.columns or prices[t].isna().all()]
    if missing:
        print(f"Retrying {len(missing)} failed tickers individually...")
        for t in missing:
            try:
                retry = yf.download(t, start=start, end=end, auto_adjust=True, progress=False)
                if not retry.empty:
                    prices[t] = retry["Close"]
            except Exception:
                pass

    still_missing = [t for t in tickers if t not in prices.columns or prices[t].isna().all()]
    if still_missing:
        print(f"Dropping {len(still_missing)} tickers with no data: {still_missing}")
        prices = prices.drop(columns=[t for t in still_missing if t in prices.columns])

    # forward-fill holidays per market, then drop rows where everything is NaN
    return prices.ffill().dropna(how="all")


def generate_demo_prices(tickers, n_days=520, seed=11):
    """Synthetic paths for offline testing — NOT real market data."""
    rng = np.random.default_rng(seed)
    market = rng.normal(0.0005, 0.010, n_days)
    dates = pd.bdate_range(end=END, periods=n_days)
    data = {}
    for t in tickers:
        beta = rng.uniform(0.3, 1.9)
        drift = rng.uniform(-0.0003, 0.0015)
        idio = rng.normal(0, rng.uniform(0.006, 0.024), n_days)
        data[t] = 100 * np.cumprod(1 + drift + beta * market + idio)
    return pd.DataFrame(data, index=dates)


# ---------------------------------------------------------------------------
# METRICS
# ---------------------------------------------------------------------------

def max_drawdown(cum):
    return float((cum / cum.cummax() - 1).min())


def compute_metrics(prices):
    returns = prices.pct_change().dropna(how="all")
    rows, cum_curves = [], {}
    for t in prices.columns:
        p = prices[t].dropna()
        if len(p) < 100:            # require a reasonable history
            continue
        r = p.pct_change().dropna()
        cum = (1 + r).cumprod()
        cum_curves[t] = cum

        ytd_p = p[p.index >= YTD_START]
        if len(ytd_p) < 20:         # require real 2026 trading history
            continue
        ytd = float(ytd_p.iloc[-1] / ytd_p.iloc[0] - 1)

        ann_ret = r.mean() * TRADING_DAYS
        ann_vol = r.std() * np.sqrt(TRADING_DAYS)
        rows.append({
            "Ticker": t,
            "Name": NAMES.get(t, t),
            "Category": CATEGORY.get(t, ""),
            "YTD Return": ytd,
            "Ann. Return (2y)": ann_ret,
            "Ann. Volatility": ann_vol,
            "Sharpe (2y)": (ann_ret - RISK_FREE_RATE) / ann_vol if ann_vol > 0 else np.nan,
            "Max Drawdown": max_drawdown(cum),
        })
    metrics = (pd.DataFrame(rows)
               .sort_values("YTD Return", ascending=False)
               .reset_index(drop=True))
    metrics.insert(0, "Rank", metrics.index + 1)
    return metrics, cum_curves, returns


# ---------------------------------------------------------------------------
# EXCEL DASHBOARD
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(size=16, bold=True, color="1F4E78")
SUBTLE_FONT = Font(size=9, italic=True, color="808080")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
PCT = "0.0%"

COLS = ["Rank", "Ticker", "Name", "Category", "YTD Return",
        "Ann. Return (2y)", "Ann. Volatility", "Sharpe (2y)", "Max Drawdown"]
PCT_COLS = {"YTD Return", "Ann. Return (2y)", "Ann. Volatility", "Max Drawdown"}


def style_header(ws, row, first_col, ncols):
    for c in range(first_col, first_col + ncols):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER


def write_table(ws, df, start_row, start_col=2):
    for j, h in enumerate(df.columns, start=start_col):
        ws.cell(row=start_row, column=j, value=h)
    style_header(ws, start_row, start_col, len(df.columns))
    for i, (_, row) in enumerate(df.iterrows(), start=start_row + 1):
        for j, col in enumerate(df.columns, start=start_col):
            v = row[col]
            if isinstance(v, (float, np.floating)):
                v = round(float(v), 4)
            cell = ws.cell(row=i, column=j, value=v)
            cell.border = BORDER
            if col in PCT_COLS:
                cell.number_format = PCT
            elif col == "Sharpe (2y)":
                cell.number_format = "0.00"
    return start_row + len(df)


def build_dashboard(metrics, cum_curves, returns, path="etf_top100_dashboard.xlsx",
                    data_source="LIVE (Yahoo Finance)"):
    top100 = metrics.head(TOP_N)
    top20 = metrics.head(20)
    top10_tickers = metrics.head(10)["Ticker"].tolist()

    wb = Workbook()

    # ---------------- Tab 1: Top 100 -----------------------------------
    ws = wb.active
    ws.title = "Top 100"
    ws["B2"] = f"Top {len(top100)} ETFs of 2026 — Screened Universe, Ranked by YTD Return"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = (f"Universe: {len(TICKERS)} liquid non-leveraged ETFs | Survivors ranked: {len(metrics)} | "
                f"Period: {START} to {END} | YTD from {YTD_START} | Source: {data_source}")
    ws["B3"].font = SUBTLE_FONT

    last_row = write_table(ws, top100[COLS], start_row=5)

    widths = [7, 8, 34, 24, 12, 15, 15, 11, 14]
    for col_idx, w in enumerate(widths, start=2):
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.freeze_panes = "A6"

    # top-20 YTD bar chart
    bar = BarChart()
    bar.title = "Top 20 by YTD Return"
    bar.y_axis.numFmt = "0%"
    bar.style = 10
    bar.add_data(Reference(ws, min_col=6, min_row=5, max_row=5 + 20), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=3, min_row=6, max_row=5 + 20))
    bar.height, bar.width = 10, 20
    ws.add_chart(bar, "K5")

    # risk-return scatter for the whole top 100
    scatter = ScatterChart()
    scatter.title = "Risk vs Return — Top 100"
    scatter.x_axis.title = "Ann. Volatility"
    scatter.y_axis.title = "YTD Return"
    scatter.x_axis.numFmt = "0%"
    scatter.y_axis.numFmt = "0%"
    xref = Reference(ws, min_col=8, min_row=6, max_row=5 + len(top100))
    yref = Reference(ws, min_col=6, min_row=6, max_row=5 + len(top100))
    s = Series(yref, xref, title="ETFs")
    s.marker.symbol = "circle"
    s.graphicalProperties.line.noFill = True
    scatter.series.append(s)
    scatter.height, scatter.width = 10, 20
    ws.add_chart(scatter, "K26")

    # ---------------- Tab 2: Top 10 cumulative curves --------------------
    ws2 = wb.create_sheet("Top 10 Curves")
    cum_df = pd.DataFrame({t: cum_curves[t] for t in top10_tickers}).dropna()
    ws2.cell(row=1, column=1, value="Date")
    for j, t in enumerate(cum_df.columns, start=2):
        ws2.cell(row=1, column=j, value=t)
    style_header(ws2, 1, 1, len(cum_df.columns) + 1)
    for i, (date, row) in enumerate(cum_df.iterrows(), start=2):
        ws2.cell(row=i, column=1, value=date.strftime("%Y-%m-%d"))
        for j, t in enumerate(cum_df.columns, start=2):
            ws2.cell(row=i, column=j, value=round(float(row[t]), 4))
    ws2.column_dimensions["A"].width = 12

    line = LineChart()
    line.title = "Cumulative Return — Top 10 ETFs (growth of 1 unit)"
    n_rows = len(cum_df)
    line.add_data(Reference(ws2, min_col=2, max_col=len(cum_df.columns) + 1,
                            min_row=1, max_row=n_rows + 1), titles_from_data=True)
    line.height, line.width = 12, 26
    ws2.add_chart(line, f"A{n_rows + 4}")

    # ---------------- Tab 3: Correlation (Top 20) ------------------------
    ws3 = wb.create_sheet("Correlation Top 20")
    top20_tickers = top20["Ticker"].tolist()
    corr = returns[top20_tickers].corr().round(2)
    ws3.cell(row=1, column=1, value="Ticker")
    for j, t in enumerate(corr.columns, start=2):
        ws3.cell(row=1, column=j, value=t)
    style_header(ws3, 1, 1, len(corr.columns) + 1)
    for i, (t, row) in enumerate(corr.iterrows(), start=2):
        ws3.cell(row=i, column=1, value=t).font = Font(bold=True)
        for j, t2 in enumerate(corr.columns, start=2):
            cell = ws3.cell(row=i, column=j, value=float(row[t2]))
            cell.number_format = "0.00"
            shade = int(255 - (row[t2] + 1) / 2 * 120)
            cell.fill = PatternFill("solid", fgColor=f"{shade:02X}{shade:02X}FF")
    for col in range(1, len(corr.columns) + 2):
        ws3.column_dimensions[get_column_letter(col)].width = 7

    # ---------------- Tab 4: Full universe -------------------------------
    ws4 = wb.create_sheet("Full Universe")
    ws4["B2"] = f"All {len(metrics)} screened ETFs, ranked by YTD return"
    ws4["B2"].font = TITLE_FONT
    write_table(ws4, metrics[COLS], start_row=4)
    for col_idx, w in enumerate(widths, start=2):
        ws4.column_dimensions[get_column_letter(col_idx)].width = w
    ws4.freeze_panes = "A5"

    wb.save(path)
    print(f"Saved {path}")


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--demo", action="store_true")
    args = parser.parse_args()

    if args.demo:
        print("DEMO MODE: synthetic data, not real market history.")
        prices = generate_demo_prices(TICKERS)
        source = "DEMO (synthetic)"
    else:
        prices = download_prices(TICKERS, START, END)
        source = "LIVE (Yahoo Finance)"

    metrics, cum_curves, returns = compute_metrics(prices)

    print(f"\n=== Top 15 of {len(metrics)} ranked ETFs (by 2026 YTD) ===")
    print(metrics.head(15)[["Rank", "Ticker", "Name", "YTD Return", "Sharpe (2y)"]]
          .to_string(index=False))

    build_dashboard(metrics, cum_curves, returns, data_source=source)


if __name__ == "__main__":
    main()
