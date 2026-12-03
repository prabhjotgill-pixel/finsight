"""Executive summary: headline KPIs, monthly series and written observations."""

from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from .reports import inventory as inv_mod
from .reports import sales as sales_mod
from .utils import months_ago, safe_div, window_sum


@dataclass
class Summary:
    m: dict = field(default_factory=dict)          # raw numbers by key
    monthly: pd.DataFrame | None = None            # month, sales, cogs, gp, gp_pct
    bridge: pd.DataFrame | None = None             # revenue bridge steps
    insights: list[str] = field(default_factory=list)


def _f(x, default=np.nan) -> float:
    try:
        return float(x)
    except (TypeError, ValueError):
        return default


def monthly_series(data, max_months: int = 24) -> pd.DataFrame:
    s = data.sales.copy()
    s["_p"] = s["date"].dt.to_period("M")
    g = s.groupby("_p").agg(sales=("net_sales", "sum"), cogs=("cogs", "sum"),
                            customers=("customer", "nunique"))
    last = data.report_date.to_period("M")
    idx = pd.period_range(end=last, periods=max_months, freq="M")
    g = g.reindex(idx).fillna(0.0)
    g = g[g.index >= s["_p"].min()]
    g["gp"] = g["sales"] - g["cogs"]
    g["gp_pct"] = safe_div(g["gp"], g["sales"])
    g["month"] = [p.strftime("%b-%y") for p in g.index]
    g["month_start"] = [p.start_time for p in g.index]
    return g.reset_index(drop=True)


def revenue_bridge(growth_df: pd.DataFrame) -> pd.DataFrame:
    d = growth_df
    existing = d[~d["status"].isin(["New", "Lost"])]
    steps = [
        ("Prior 12 months", d["prior"].sum(), "total"),
        ("New customers", d.loc[d["status"] == "New", "change"].sum(), "delta"),
        ("Existing: growth", existing.loc[existing["change"] > 0, "change"].sum(), "delta"),
        ("Existing: decline", existing.loc[existing["change"] < 0, "change"].sum(), "delta"),
        ("Lost customers", d.loc[d["status"] == "Lost", "change"].sum(), "delta"),
        ("Latest 12 months", d["current"].sum(), "total"),
    ]
    return pd.DataFrame(steps, columns=["step", "value", "kind"])


def build(data, reports: dict) -> Summary:
    rd = data.report_date
    s = data.sales
    k = months_ago(s["date"], rd)
    cur = s[(k >= 0) & (k < 12)]
    pri = s[(k >= 12) & (k < 24)]
    have_prior = sales_mod.has_prior_year(data)

    m: dict = {}
    m["ttm_sales"] = _f(cur["net_sales"].sum())
    m["ttm_gp"] = _f(cur["gross_profit"].sum())
    m["ttm_gp_pct"] = _f(safe_div(m["ttm_gp"], m["ttm_sales"]))
    m["have_prior"] = have_prior
    if have_prior and pri["net_sales"].sum() > 0:
        m["prior_sales"] = _f(pri["net_sales"].sum())
        m["prior_gp_pct"] = _f(safe_div(pri["gross_profit"].sum(), pri["net_sales"].sum()))
        m["yoy_growth"] = m["ttm_sales"] / m["prior_sales"] - 1
        m["gp_pct_change_pts"] = (m["ttm_gp_pct"] - m["prior_gp_pct"]) * 100
    else:
        m["yoy_growth"] = m["gp_pct_change_pts"] = np.nan

    monthly = monthly_series(data)
    m["month_label"] = monthly["month"].iloc[-1]
    m["month_sales"] = _f(monthly["sales"].iloc[-1])
    m["mom"] = (m["month_sales"] / monthly["sales"].iloc[-2] - 1
                if len(monthly) >= 2 and monthly["sales"].iloc[-2] > 0 else np.nan)
    m["month_yoy"] = (m["month_sales"] / monthly["sales"].iloc[-13] - 1
                      if len(monthly) >= 13 and monthly["sales"].iloc[-13] > 0 else np.nan)

    # Margin leakage: items with negative gross profit over the latest 12 months.
    item_gp = reports["7"].df
    neg = item_gp[item_gp["gross_profit"] < 0]
    m["neg_items"] = len(neg)
    m["neg_gp"] = _f(neg["gross_profit"].sum())

    # Customers
    cust = reports["14"].df
    m["customers_ttm"] = len(cust)
    m["class_a_customers"] = int((cust["abc"] == "A").sum())
    m["top10_share"] = _f(cust["share"].head(10).sum())
    m["top_customer"] = cust["customer"].iloc[0] if len(cust) else ""
    m["top_customer_share"] = _f(cust["share"].iloc[0]) if len(cust) else np.nan
    recent3 = s[(k >= 0) & (k < 3) & (s["net_sales"] > 0)]
    m["active_customers"] = int(recent3["customer"].nunique())
    lapsed = reports["2A"].df
    m["lapsed_customers"] = len(lapsed)
    m["lapsed_sales"] = _f(lapsed["total"].sum())
    items = reports["15"].df
    m["class_a_items"] = int((items["abc"] == "A").sum())
    m["items_ttm"] = len(items)
    if "16" in reports:
        g = reports["16"].df
        m["new_customers"] = int((g["status"] == "New").sum())
        m["lost_customers"] = int((g["status"] == "Lost").sum())
        m["new_sales"] = _f(g.loc[g["status"] == "New", "current"].sum())
        m["lost_sales"] = _f(g.loc[g["status"] == "Lost", "prior"].sum())
    else:
        m["new_customers"] = m["lost_customers"] = np.nan
        m["new_sales"] = m["lost_sales"] = np.nan

    # Receivables
    ag = reports["1"].df
    m["ar_total"] = _f(ag["balance"].sum())
    m["ar_overdue"] = _f(ag["overdue"].sum())
    m["ar_overdue_pct"] = _f(safe_div(m["ar_overdue"], m["ar_total"]))
    over90 = ag[["b4", "b5", "b6", "b7"]].sum().sum()
    m["ar_over90"] = _f(over90)
    m["ar_over90_pct"] = _f(safe_div(over90, m["ar_total"]))
    m["ar_credit"] = _f(reports["1"].extra["credit_total"])
    s90 = window_sum(s, rd, 90, "net_sales")
    c90 = window_sum(s, rd, 90, "cogs")
    m["sales_90"] = s90
    m["dso"] = _f(safe_div(m["ar_total"], s90 / 90.0))
    inv = reports["1"].extra["invoices"]
    m["ar_avg_age"] = _f(safe_div((inv["alloc"] * inv["age"]).sum(), inv["alloc"].sum()))
    wt_terms = safe_div((ag["terms"] * ag["balance"]).sum(), ag["balance"].sum())
    m["avg_terms"] = _f(wt_terms)

    # Inventory
    m["stock_value"] = _f(data.inventory["value"].sum())
    m["dio"] = _f(safe_div(m["stock_value"], c90 / 90.0))
    t13 = reports["13"]
    if t13.extra["have_open"]:
        d = t13.df
        avg_total = d["average"].sum()
        m["turnover_annual"] = _f(safe_div(d["cogs"].sum(), avg_total) * 365.0 / t13.extra["days"])
    else:
        m["turnover_annual"] = np.nan
    shelf = reports["5"].df
    risk = shelf[shelf["category"].isin(inv_mod.AT_RISK) & (shelf["qty"] > 0)]
    m["expiry_risk_value"] = _f(risk["value"].sum())
    m["expired_value"] = _f(shelf.loc[(shelf["category"] == "Expired") & (shelf["qty"] > 0), "value"].sum())
    cover = reports["8"].df
    m["excess_value"] = _f(cover["excess_value"].sum())
    m["excess_items"] = int((cover["excess_value"] > 0).sum())
    m["dead_value"] = _f(cover.loc[cover["status"] == "No sales in 180 days", "stock_value"].clip(lower=0).sum())
    m["stockouts"] = int(((cover["status"] == "Out of stock") & (cover["sale_180"] > 0)).sum())

    # Working capital
    m["wc_tied"] = m["ar_total"] + max(m["stock_value"], 0)
    m["wc_pct_sales"] = _f(safe_div(m["wc_tied"], m["ttm_sales"]))
    m["ar_plus_inv_days"] = m["dso"] + m["dio"]

    summary = Summary(m=m, monthly=monthly)
    if "16" in reports:
        summary.bridge = revenue_bridge(reports["16"].df)
    summary.insights = _insights(data, reports, m)
    return summary


def _usd(x: float) -> str:
    sign = "-" if x < 0 else ""
    a = abs(x)
    if a >= 1e6:
        return f"{sign}${a / 1e6:,.1f}M"
    if a >= 1e3:
        return f"{sign}${a / 1e3:,.0f}K"
    return f"{sign}${a:,.0f}"


def _insights(data, reports: dict, m: dict) -> list[str]:
    out: list[str] = []
    rd = data.report_date
    if not np.isnan(m["yoy_growth"]):
        word = "grew" if m["yoy_growth"] >= 0 else "fell"
        line = (f"Net sales for the latest 12 months were {_usd(m['ttm_sales'])}, "
                f"which {word} {abs(m['yoy_growth']):.1%} on the prior 12 months.")
        if not np.isnan(m["gp_pct_change_pts"]):
            direction = "up" if m["gp_pct_change_pts"] >= 0 else "down"
            line += (f" Gross margin was {m['ttm_gp_pct']:.1%}, "
                     f"{direction} {abs(m['gp_pct_change_pts']):.1f} points.")
        out.append(line)
    else:
        out.append(f"Net sales for the latest 12 months were {_usd(m['ttm_sales'])} "
                   f"at a gross margin of {m['ttm_gp_pct']:.1%}.")

    out.append(
        f"The top 10 customers bring in {m['top10_share']:.0%} of sales, and "
        f"{m['class_a_customers']} of {m['customers_ttm']} customers make up "
        f"the first 80%. The largest, {m['top_customer']}, is "
        f"{m['top_customer_share']:.1%} of sales.")

    if m["ar_total"] > 0:
        ag = reports["1"].df
        worst = ag.sort_values("overdue", ascending=False).head(3)
        names = ", ".join(worst["customer"])
        out.append(
            f"Receivables are {_usd(m['ar_total'])} (DSO {m['dso']:.0f} days "
            f"against average terms of {m['avg_terms']:.0f}). "
            f"{_usd(m['ar_overdue'])} ({m['ar_overdue_pct']:.0%}) is past terms and "
            f"{m['ar_over90_pct']:.0%} is older than 90 days. "
            f"Largest past-due balances: {names}.")

    if m["lapsed_customers"]:
        out.append(
            f"{m['lapsed_customers']} customers that bought in the last 12 months "
            f"have stopped, carrying {_usd(m['lapsed_sales'])} of trailing sales.")

    if m["neg_items"]:
        out.append(
            f"{m['neg_items']} item(s) were sold below cost, losing "
            f"{_usd(-m['neg_gp'])} of gross profit in the period.")

    out.append(
        f"Inventory is {_usd(m['stock_value'])} at cost ({m['dio']:.0f} days of "
        f"COGS). {_usd(m['excess_value'])} sits beyond 120 days of cover and "
        f"{_usd(m['expiry_risk_value'])} is expired or expires within 90 days.")

    out.append(
        f"Receivables plus inventory tie up {_usd(m['wc_tied'])}, "
        f"{m['wc_pct_sales']:.0%} of annual sales.")
    return out


# ---------------------------------------------------------------------------
# KPI catalogue shared by the app and the Excel export:
# (key in Summary.m, label, format, how it is calculated)
# ---------------------------------------------------------------------------
KPI_GROUPS = [
    ("Sales and margin", [
        ("ttm_sales", "Net sales, latest 12 months", "usd",
         "Net sales (after returns) for the 12 calendar months to the report month."),
        ("yoy_growth", "Growth on prior 12 months", "pct",
         "Latest 12 months divided by the 12 months before, less one."),
        ("ttm_gp", "Gross profit, latest 12 months", "usd",
         "Net sales less cost of goods sold."),
        ("ttm_gp_pct", "Gross margin", "pct", "Gross profit divided by net sales."),
        ("gp_pct_change_pts", "Margin change vs prior 12 months (points)", "pts",
         "Latest 12-month GP % less prior 12-month GP %, in percentage points."),
        ("month_sales", "Net sales, report month", "usd",
         "Net sales in the report month up to the report date."),
        ("mom", "Report month vs previous month", "pct", "Month-on-month change."),
        ("month_yoy", "Report month vs same month last year", "pct",
         "Year-on-year change for the report month."),
        ("neg_items", "Items sold below cost", "int",
         "Items with negative gross profit over the latest 12 months."),
        ("neg_gp", "Gross profit lost on those items", "usd",
         "Sum of the negative gross profit on those items."),
    ]),
    ("Customers", [
        ("customers_ttm", "Customers who bought, latest 12 months", "int",
         "Customers with net sales above zero in the latest 12 months."),
        ("active_customers", "Active customers, last 3 months", "int",
         "Customers with a sale in the report month or the two before."),
        ("new_customers", "New customers", "int",
         "No sales in the prior 12 months, sales in the latest 12."),
        ("lost_customers", "Lost customers", "int",
         "Sales in the prior 12 months, none in the latest 12."),
        ("lapsed_customers", "Customers who have stopped buying", "int",
         "Last purchase two or more months ago (Report 2A)."),
        ("lapsed_sales", "Trailing sales of those customers", "usd",
         "Their net sales over the latest 12 months."),
        ("top10_share", "Share of sales from top 10 customers", "pct",
         "Top 10 customers' net sales divided by total net sales."),
        ("class_a_customers", "Customers making up the first 80% of sales", "int",
         "Class A in the customer ABC analysis."),
    ]),
    ("Receivables", [
        ("ar_total", "Receivables outstanding", "usd",
         "Sum of positive customer closing balances."),
        ("dso", "Days sales outstanding (DSO)", "days",
         "Receivables divided by average daily net sales of the last 90 days."),
        ("avg_terms", "Average credit terms (balance-weighted)", "days",
         "Customer credit terms weighted by outstanding balance."),
        ("ar_overdue", "Past due", "usd",
         "Balance on invoices older than the customer's credit terms."),
        ("ar_overdue_pct", "Past due as % of receivables", "pct",
         "Past due divided by receivables outstanding."),
        ("ar_over90_pct", "Older than 90 days, % of receivables", "pct",
         "Balance aged over 90 days divided by receivables outstanding."),
        ("ar_avg_age", "Average age of outstanding invoices", "days",
         "Invoice age in days, weighted by the amount still outstanding."),
        ("ar_credit", "Customer credit balances (advances)", "usd",
         "Sum of negative closing balances, excluded from aging."),
    ]),
    ("Inventory", [
        ("stock_value", "Closing inventory at cost", "usd",
         "Quantity times unit cost across all lots."),
        ("dio", "Days inventory outstanding (DIO)", "days",
         "Inventory divided by average daily COGS of the last 90 days."),
        ("turnover_annual", "Inventory turnover, annualised", "ratio",
         "Report-month COGS over average stock, scaled to 365 days."),
        ("expiry_risk_value", "Stock expired or expiring within 90 days", "usd",
         "Cost of lots with positive stock and 90 days or less to expiry."),
        ("excess_value", "Stock beyond 120 days of cover", "usd",
         "Cost of stock above 120 days of sales at the 180-day run rate."),
        ("dead_value", "Stock with no sales in 180 days", "usd",
         "Cost of items with stock but no net sales for 180 days."),
        ("stockouts", "Items out of stock that are still selling", "int",
         "Zero or negative stock but sales in the last 180 days."),
    ]),
    ("Working capital", [
        ("wc_tied", "Capital tied up in receivables and inventory", "usd",
         "Receivables plus inventory at cost. Payables are not in the data."),
        ("wc_pct_sales", "As % of annual net sales", "pct",
         "Capital tied up divided by latest 12-month net sales."),
        ("ar_plus_inv_days", "DSO plus DIO", "days",
         "Days from stocking to collection, before any supplier credit."),
    ]),
]


def format_value(value, fmt: str) -> str:
    """Human-readable text for a KPI value."""
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return "n/a"
    if fmt == "usd":
        return _usd(float(value))
    if fmt == "pct":
        return f"{float(value):.1%}"
    if fmt == "pts":
        return f"{float(value):+.1f} pts"
    if fmt == "days":
        return f"{float(value):.0f} days"
    if fmt == "ratio":
        return f"{float(value):.1f}x"
    if fmt == "int":
        return f"{int(value):,}"
    return str(value)
