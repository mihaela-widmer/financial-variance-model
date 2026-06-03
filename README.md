# Financial Performance Model — Variance Analysis 💹

A Python financial modelling project demonstrating **Budget vs Actual variance analysis** across four business units over a full fiscal year.

## What this project does

- Builds a complete revenue and cost model for 4 business units × 12 months
- Calculates **gross profit variance** (favourable / unfavourable) per month and quarter
- Flags underperforming segments automatically
- Exports a **formatted Excel report** with colour-coded variance cells
- Produces an executive-level multi-panel dashboard

## Variance methodology

```
Revenue Variance  = Actual Revenue  − Budget Revenue
Cost Variance     = Budget Cost     − Actual Cost      (positive = favourable)
GP Variance       = Actual GP       − Budget GP
GP Var %          = GP Variance / Budget GP × 100
```

## Dashboard panels

| Panel | What it shows |
|-------|--------------|
| Revenue Budget vs Actual | Monthly grouped bar chart — all BUs combined |
| GP Variance by BU | Annual horizontal bar — FAV/UNF colour coded |
| Monthly GP trend | Line chart per BU — actual vs budget |
| Quarterly Variance | Waterfall-style quarterly variance bars |

## Excel output

- **Sheet 1 — Variance Detail:** Full monthly breakdown, colour-coded FAV/UNF rows
- **Sheet 2 — Annual Summary:** Per-BU annual totals with variance %

## Tech stack

```
Python 3.10+
pandas       — DataFrame modelling, groupby, aggregation
numpy        — random simulation, scenario modelling
matplotlib   — multi-panel dashboard, custom dark finance theme
openpyxl     — Excel export with conditional formatting
```

## How to run

```bash
pip install pandas numpy matplotlib openpyxl
python financial_model.py
```

Outputs:
- `financial_model_dashboard.png`
- `financial_variance_model.xlsx`

## Sample output

![Financial Dashboard](financial_model_dashboard.png)

## Skills demonstrated

- **Financial modelling** — revenue/cost/GP model with variance analysis
- **Python automation** — full pipeline from raw data to formatted Excel report
- **Data visualisation** — executive-level multi-panel dashboard
- **Business insight** — identifying FAV/UNF segments, quarterly trend analysis

---
*Author: Mihaela Widmer · MSc Mathematics & Computer Science · BWL Institut Basel*
