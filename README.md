# SupplyChain IQ: Smart Supply Chain Intelligence

**Live dashboard: https://jpoojaj.github.io/supplychain-iq-dashboard/**

![SupplyChain IQ dashboard](docs/dashboard.png)

A supply chain analytics project on the DataCo dataset: **180,519 order lines, $36.78M in sales, $3.97M profit, January 2015 to January 2018.** It combines an interactive dashboard, an Excel dashboard and a late-delivery prediction model.

## Highlights
- **Interactive dashboard** with filters for market, year and shipping mode, eight KPI cards, trend and mix charts.
- **Delivery performance.** Late delivery rate, average delay, scheduled vs real shipping days and a late-by-shipping-mode breakdown.
- **Mode by region heatmap** of late-delivery risk, with a risk scorer for any mode and region pair.
- **Late-delivery prediction model.** Gradient boosting with ROC-AUC 0.787, 85.4% precision, with permutation feature importance (shipping mode is the strongest driver).
- **Operational-risk ranking.** Orders ranked by probability of being late times order value.
- **Profit view.** Top product categories by profit and margin.

## What is inside
| Path | Contents |
|---|---|
| `index.html` | Interactive dashboard (same file as `html/SupplyChain_IQ_Dashboard.html`) |
| `excel/SupplyChain_IQ_Dashboard.xlsx` | Excel version of the dashboard |
| `python/` | `prep.py` (data prep), `model.py` (model), `build_xlsx.py`, `build_html.py` (builders) |

## Run it
Open `index.html` in any browser, or visit the live link above.

To rebuild, download the DataCo Supply Chain dataset from Kaggle into `data/DataCoSupplyChainDataset.csv`, then run `prep.py`, `model.py`, `build_xlsx.py` and `build_html.py` in `python/`.

## Tech
Python (pandas, scikit-learn), Excel, vanilla JavaScript dashboard.

## Data
DataCo Smart Supply Chain dataset (Kaggle).
