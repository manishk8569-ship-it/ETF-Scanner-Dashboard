# ETF Screener & Performance Dashboard

A Python tool that screens a universe of ~180 liquid, non-leveraged ETFs, ranks them by year-to-date return using live market data, and computes risk-adjusted performance metrics. Results are delivered two ways: a formatted **Excel dashboard** and an interactive **Streamlit web app**.

Built as a learning project to practice the kind of fund-screening and performance analysis used in asset and wealth management. Developed with AI assistance and reviewed end to end.

![Excel dashboard](docs/excel_dashboard.png)

## What it does

- Screens a curated universe of ~180 ETFs across seven categories (broad market, US sectors, country/regional, factor & dividend, commodities & miners, thematic, and fixed income / real estate)
- Downloads adjusted daily prices via `yfinance`, resilient to individual ticker failures
- Ranks funds empirically by 2026 year-to-date return — no hardcoded "top list"
- Computes per fund: annualized return, annualized volatility, Sharpe ratio, maximum drawdown, and a cross-fund correlation matrix
- Excludes leveraged and inverse products by design (see note below)

## Why exclude leveraged ETFs?

The literal highest-returning ETFs of 2026 are dominated by 2x leveraged single-stock products and thinly-traded futures strategies. These reset daily, decay over time, and are not something an advisor would recommend for a client portfolio. Screening for a genuinely *investable* universe — deciding what to leave out — is the core analytical judgment in this project, not the ranking itself.

## Two outputs

### 1. Excel dashboard (`etf_screener.py`)

```bash
pip install -r requirements.txt
cd src
python etf_screener.py          # live data (takes ~1-2 min)
python etf_screener.py --demo   # synthetic data, no internet needed
```

Produces `etf_top100_dashboard.xlsx` with four tabs: ranked top 100 (with bar chart and risk/return scatter), top-10 cumulative return curves, a correlation heat-map of the top 20, and the full screened universe.

### 2. Interactive Streamlit app (`app.py`)

```bash
cd src
streamlit run app.py
```

Opens a browser dashboard with sidebar filters (category, ranking metric, top-N), a sortable table, a top-20 bar chart, a risk-vs-return scatter colored by category, and a cumulative-return chart with selectable funds. Tick "Use demo data" in the sidebar to explore offline.

## Metrics, briefly

| Metric | Meaning |
|---|---|
| Annualized return | Mean daily return × 252 |
| Annualized volatility | Std. dev. of daily returns × √252 |
| Sharpe ratio | (Annual return − risk-free rate) ÷ annual volatility; return per unit of risk |
| Maximum drawdown | Largest peak-to-trough decline over the period |

## Honest limitations

- **In-sample and backward-looking.** These are historical returns; past leadership rotates and is not a buy signal.
- **Universe-bound.** A fund outside the screened list can't appear, however well it performed.
- **Survivorship.** Delisted funds aren't in the data.
- **Educational project, not investment advice.**

## Tech stack

Python · pandas · NumPy · yfinance · openpyxl · Streamlit

## Project structure

```
etf-screener-dashboard/
├── README.md
├── requirements.txt
├── LICENSE
├── src/
│   ├── etf_screener.py   # data pipeline + Excel dashboard
│   └── app.py            # Streamlit interactive dashboard
└── docs/
    └── excel_dashboard.png
```

## Author

Manish Kumar Solanki — M.Sc. International Business & Finance, ISM Munich.
