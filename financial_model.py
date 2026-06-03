"""
Financial Performance Model — Variance Analysis
================================================
Author: Mihaela Widmer
Tools: Python · pandas · numpy · matplotlib · openpyxl

What this project demonstrates:
- Budget vs Actual variance analysis (core finance skill)
- Revenue and cost modelling across business units
- Month-over-month trend analysis
- Automated variance flagging (favourable / unfavourable)
- Export to Excel with formatted sheets
- Executive-level visualisation
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.gridspec as gridspec
import matplotlib.ticker as mticker
import warnings; warnings.filterwarnings("ignore")

# ── 1. BUILD THE FINANCIAL MODEL ─────────────────────────────────────────────

np.random.seed(7)

months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

business_units = ["EMEA", "LATAM", "APAC", "North America"]

# Budget assumptions (CHF thousands)
budget_revenue = {
    "EMEA":          [420, 435, 460, 480, 495, 510, 520, 515, 540, 560, 580, 620],
    "LATAM":         [180, 185, 195, 200, 210, 215, 220, 218, 225, 235, 245, 265],
    "APAC":          [310, 320, 340, 355, 365, 380, 390, 385, 400, 420, 440, 475],
    "North America": [550, 560, 590, 610, 625, 645, 660, 650, 680, 705, 730, 790],
}

# Simulate actual revenue (budget + variance with seasonal noise)
def simulate_actual(budget_list, volatility=0.07, trend=0.02):
    actuals = []
    for i, b in enumerate(budget_list):
        seasonal_factor = 1 + 0.03 * np.sin(2 * np.pi * i / 12)
        noise = np.random.normal(trend, volatility)
        actuals.append(round(b * (1 + noise) * seasonal_factor, 1))
    return actuals

actual_revenue = {bu: simulate_actual(budget_revenue[bu]) for bu in business_units}

# Cost model: fixed + variable component
budget_costs = {bu: [round(r * 0.62, 1) for r in budget_revenue[bu]] for bu in business_units}
actual_costs = {bu: simulate_actual(budget_costs[bu], volatility=0.05, trend=0.01) for bu in business_units}

# ── 2. BUILD DATAFRAMES ───────────────────────────────────────────────────────

rows = []
for bu in business_units:
    for i, month in enumerate(months):
        bud_rev  = budget_revenue[bu][i]
        act_rev  = actual_revenue[bu][i]
        bud_cost = budget_costs[bu][i]
        act_cost = actual_costs[bu][i]

        bud_gp   = bud_rev - bud_cost
        act_gp   = act_rev - act_cost
        rev_var  = act_rev - bud_rev
        cost_var = bud_cost - act_cost   # positive = favourable (spent less)
        gp_var   = act_gp - bud_gp

        rows.append({
            "month":           month,
            "month_num":       i + 1,
            "business_unit":   bu,
            "budget_revenue":  bud_rev,
            "actual_revenue":  act_rev,
            "revenue_variance":rev_var,
            "rev_var_pct":     round((rev_var / bud_rev) * 100, 1),
            "budget_cost":     bud_cost,
            "actual_cost":     act_cost,
            "cost_variance":   cost_var,
            "budget_gp":       bud_gp,
            "actual_gp":       act_gp,
            "gp_variance":     gp_var,
            "gp_var_pct":      round((gp_var / bud_gp) * 100, 1),
            "flag":            "✓ FAV" if gp_var >= 0 else "✗ UNF",
        })

df = pd.DataFrame(rows)

# ── 3. SUMMARY ANALYSIS ───────────────────────────────────────────────────────

print("=" * 65)
print("ANNUAL VARIANCE SUMMARY (CHF thousands)")
print("=" * 65)

summary = df.groupby("business_unit").agg(
    Budget_Rev  =("budget_revenue", "sum"),
    Actual_Rev  =("actual_revenue", "sum"),
    Rev_Var     =("revenue_variance", "sum"),
    Budget_GP   =("budget_gp", "sum"),
    Actual_GP   =("actual_gp", "sum"),
    GP_Var      =("gp_variance", "sum"),
).round(0)

summary["GP_Var_%"] = ((summary["GP_Var"] / summary["Budget_GP"]) * 100).round(1)
print(summary.to_string())

total_rev_var = df["revenue_variance"].sum()
total_gp_var  = df["gp_variance"].sum()
print(f"\nTotal Revenue Variance: CHF {total_rev_var:,.0f}k  "
      f"({'FAV' if total_rev_var >= 0 else 'UNF'})")
print(f"Total GP Variance:       CHF {total_gp_var:,.0f}k  "
      f"({'FAV' if total_gp_var >= 0 else 'UNF'})")

# ── 4. EXPORT TO EXCEL ────────────────────────────────────────────────────────

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()

    # Sheet 1 — Full variance detail
    ws1 = wb.active
    ws1.title = "Variance Detail"

    header_fill  = PatternFill("solid", fgColor="1F3864")
    fav_fill     = PatternFill("solid", fgColor="C6EFCE")
    unf_fill     = PatternFill("solid", fgColor="FFC7CE")
    alt_fill     = PatternFill("solid", fgColor="EEF2FF")
    bold_white   = Font(bold=True, color="FFFFFF")
    thin_border  = Border(
        left  =Side(style="thin"),
        right =Side(style="thin"),
        top   =Side(style="thin"),
        bottom=Side(style="thin"),
    )

    cols = ["Month", "Business Unit", "Budget Rev", "Actual Rev", "Rev Var", "Rev Var %",
            "Budget Cost", "Actual Cost", "Cost Var", "Budget GP", "Actual GP", "GP Var", "GP Var %", "Flag"]
    col_keys = ["month", "business_unit", "budget_revenue", "actual_revenue", "revenue_variance",
                "rev_var_pct", "budget_cost", "actual_cost", "cost_variance",
                "budget_gp", "actual_gp", "gp_variance", "gp_var_pct", "flag"]

    for c, header in enumerate(cols, 1):
        cell = ws1.cell(row=1, column=c, value=header)
        cell.fill    = header_fill
        cell.font    = bold_white
        cell.alignment = Alignment(horizontal="center")

    for r, row in df.iterrows():
        for c, key in enumerate(col_keys, 1):
            cell = ws1.cell(row=r + 2, column=c, value=row[key])
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center")
            if key in ["budget_revenue","actual_revenue","revenue_variance",
                       "budget_cost","actual_cost","cost_variance",
                       "budget_gp","actual_gp","gp_variance"]:
                cell.number_format = '#,##0.0'
            if key == "flag":
                cell.fill = fav_fill if row["flag"].startswith("✓") else unf_fill
            elif (r % 2 == 0) and key not in ["flag"]:
                cell.fill = alt_fill

    for i, col in enumerate(cols, 1):
        ws1.column_dimensions[get_column_letter(i)].width = 14

    # Sheet 2 — Annual summary
    ws2 = wb.create_sheet("Annual Summary")
    sum_cols = ["Business Unit", "Budget Rev", "Actual Rev", "Rev Var",
                "Budget GP", "Actual GP", "GP Var", "GP Var %"]
    for c, h in enumerate(sum_cols, 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.fill  = header_fill
        cell.font  = bold_white
        cell.alignment = Alignment(horizontal="center")

    for r, (bu, row) in enumerate(summary.iterrows(), 2):
        ws2.cell(row=r, column=1, value=bu)
        vals = [row["Budget_Rev"], row["Actual_Rev"], row["Rev_Var"],
                row["Budget_GP"], row["Actual_GP"], row["GP_Var"], row["GP_Var_%"]]
        for c, v in enumerate(vals, 2):
            cell = ws2.cell(row=r, column=c, value=v)
            cell.number_format = '#,##0' if c < 9 else '0.0'
            cell.alignment = Alignment(horizontal="center")
            if c == 4:
                cell.fill = fav_fill if v >= 0 else unf_fill

    for i in range(1, 9):
        ws2.column_dimensions[get_column_letter(i)].width = 16

    wb.save("financial_variance_model.xlsx")
    print("\nExcel file saved → financial_variance_model.xlsx")
except ImportError:
    print("\nNote: openpyxl not installed — skipping Excel export")

# ── 5. VISUALISATION ─────────────────────────────────────────────────────────

DARK   = "#0f172a"
PANEL  = "#1e293b"
ACCENT = "#22d3ee"   # cyan — finance
RED    = "#f43f5e"
GREEN  = "#4ade80"
AMBER  = "#fbbf24"
TEXT   = "#f1f5f9"
MUTED  = "#64748b"
COLORS = [ACCENT, "#818cf8", "#fb923c", "#a3e635"]

fig = plt.figure(figsize=(18, 11), facecolor=DARK)
fig.suptitle("Financial Performance Model — Budget vs Actual (FY 2024)",
             fontsize=18, color=TEXT, fontweight="bold", y=0.97)

gs = gridspec.GridSpec(2, 3, figure=fig, hspace=0.45, wspace=0.38,
                       left=0.07, right=0.97, top=0.92, bottom=0.08)

# ── Panel A: Total Revenue — Budget vs Actual by month ───────────────────────
ax1 = fig.add_subplot(gs[0, :2])
ax1.set_facecolor(PANEL)

total_bud = df.groupby("month_num")["budget_revenue"].sum()
total_act = df.groupby("month_num")["actual_revenue"].sum()
x = np.arange(12)
w = 0.38
ax1.bar(x - w/2, total_bud, w, color=MUTED,  alpha=0.8, label="Budget", edgecolor="none")
ax1.bar(x + w/2, total_act, w, color=ACCENT, alpha=0.9, label="Actual", edgecolor="none")
ax1.set_xticks(x)
ax1.set_xticklabels(months, color=MUTED, fontsize=9)
ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"{v/1000:.1f}M"))
ax1.set_ylabel("Revenue (CHF)", color=MUTED, fontsize=10)
ax1.set_title("Total Revenue: Budget vs Actual (all BUs)", color=TEXT, fontsize=13, pad=10)
ax1.legend(facecolor=DARK, labelcolor=TEXT, edgecolor=MUTED, fontsize=9)
ax1.tick_params(colors=MUTED)
for spine in ax1.spines.values():
    spine.set_visible(False)

# ── Panel B: GP Variance by BU ───────────────────────────────────────────────
ax2 = fig.add_subplot(gs[0, 2])
ax2.set_facecolor(PANEL)
bu_var = df.groupby("business_unit")["gp_variance"].sum().sort_values()
bar_colors = [GREEN if v >= 0 else RED for v in bu_var.values]
ax2.barh(bu_var.index, bu_var.values, color=bar_colors, height=0.55, edgecolor="none")
ax2.axvline(0, color=MUTED, linewidth=0.8, linestyle="--")
ax2.set_xlabel("GP Variance (CHF k)", color=MUTED, fontsize=10)
ax2.set_title("Annual GP Variance by BU", color=TEXT, fontsize=13, pad=10)
ax2.tick_params(colors=MUTED)
for spine in ax2.spines.values():
    spine.set_visible(False)
for i, v in enumerate(bu_var.values):
    ax2.text(v + (5 if v >= 0 else -5), i,
             f"{v:+.0f}k", va="center",
             ha="left" if v >= 0 else "right",
             color=TEXT, fontsize=9)

# ── Panel C: Monthly GP trend per BU ─────────────────────────────────────────
ax3 = fig.add_subplot(gs[1, :2])
ax3.set_facecolor(PANEL)
for i, bu in enumerate(business_units):
    sub = df[df["business_unit"] == bu].sort_values("month_num")
    ax3.plot(sub["month_num"], sub["actual_gp"], color=COLORS[i],
             linewidth=2.2, label=bu, marker="o", markersize=4)
    ax3.plot(sub["month_num"], sub["budget_gp"], color=COLORS[i],
             linewidth=1, linestyle="--", alpha=0.5)
ax3.set_xticks(range(1, 13))
ax3.set_xticklabels(months, color=MUTED, fontsize=9)
ax3.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"{v:.0f}k"))
ax3.set_ylabel("Gross Profit (CHF k)", color=MUTED, fontsize=10)
ax3.set_title("Monthly GP — Actual (solid) vs Budget (dashed)", color=TEXT, fontsize=13, pad=10)
ax3.legend(facecolor=DARK, labelcolor=TEXT, edgecolor=MUTED, fontsize=9, ncol=4,
           loc="upper left")
ax3.tick_params(colors=MUTED)
for spine in ax3.spines.values():
    spine.set_visible(False)

# ── Panel D: Variance waterfall (quarterly) ───────────────────────────────────
ax4 = fig.add_subplot(gs[1, 2])
ax4.set_facecolor(PANEL)
df["quarter"] = pd.cut(df["month_num"], bins=[0,3,6,9,12],
                        labels=["Q1","Q2","Q3","Q4"])
q_var = df.groupby("quarter", observed=True)["gp_variance"].sum()
q_colors = [GREEN if v >= 0 else RED for v in q_var.values]
ax4.bar(q_var.index, q_var.values, color=q_colors, width=0.55, edgecolor="none")
ax4.axhline(0, color=MUTED, linewidth=0.8)
ax4.set_ylabel("GP Variance (CHF k)", color=MUTED, fontsize=10)
ax4.set_title("Quarterly GP Variance", color=TEXT, fontsize=13, pad=10)
ax4.tick_params(colors=MUTED)
for spine in ax4.spines.values():
    spine.set_visible(False)
for i, (q, v) in enumerate(q_var.items()):
    ax4.text(i, v + (2 if v >= 0 else -4), f"{v:+.0f}k",
             ha="center", color=TEXT, fontsize=10, fontweight="bold")

plt.savefig("financial_model_dashboard.png", dpi=150,
            bbox_inches="tight", facecolor=DARK)
print("Chart saved → financial_model_dashboard.png")
plt.close()
