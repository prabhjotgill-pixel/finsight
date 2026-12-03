"""Reports 6, 7, 7A, 7B and 12 series - gross profit."""

from __future__ import annotations

import numpy as np
import pandas as pd

from ..spec import Col, Report
from ..utils import GP_BAND_LABELS, add_sno, gp_band, safe_div
from .sales import SECTION_CUST, SECTION_PROD, ttm_sales

SECTION_GP = "Profitability"
TOP_N = 50


def _gp_frame(ttm: pd.DataFrame, by: list[str]) -> pd.DataFrame:
    g = ttm.groupby(by).agg(units=("qty", "sum"), sales=("net_sales", "sum"),
                            cogs=("cogs", "sum"), gross_profit=("gross_profit", "sum"))
    g["gp_pct"] = safe_div(g["gross_profit"], g["sales"])
    g["band"] = gp_band(g["gp_pct"].to_numpy())
    g["gp_share"] = safe_div(g["gross_profit"], g["gross_profit"].sum())
    return g.reset_index()


# ---------------------------------------------------------------------------
# Report 6 - customers, Report 7 - items
# ---------------------------------------------------------------------------

def build_customer_gp(data) -> Report:
    rd = data.report_date
    df = _gp_frame(ttm_sales(data), ["customer"])
    cust = data.customers.set_index("customer")
    for col in ("segment", "account_manager", "state"):
        df[col] = df["customer"].map(cust[col]).fillna("Unassigned")
    df = df.sort_values("gross_profit", ascending=False)
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("customer", "Customer", "text", 36),
        Col("segment", "Segment", "text", 24),
        Col("account_manager", "Account Manager", "text", 18),
        Col("state", "State", "text", 16),
        Col("sales", "Net Sales", "usd", 15, total=True, cf="bar"),
        Col("cogs", "COGS", "usd", 15, total=True),
        Col("gross_profit", "Gross Profit", "usd", 15, total=True, cf="bar"),
        Col("gp_pct", "GP %", "pct", 9, align="center", cf="scale"),
        Col("gp_share", "% of Total GP", "pct", 13, align="center"),
        Col("band", "GP Band", "text", 11, align="center"),
    ]
    return Report(
        key="6", sheet="6 Customer Profitability",
        title=f"Customer profitability, twelve months to {rd:%b-%Y}",
        df=df, cols=cols, section=SECTION_GP, freeze_cols=2,
        desc="Net sales, gross profit and margin band for every customer",
        note="Gross profit = net sales less cost of goods sold, after returns.",
    )


def build_item_gp(data) -> Report:
    rd = data.report_date
    df = _gp_frame(ttm_sales(data), ["item", "department"])
    df["gp_per_unit"] = safe_div(df["gross_profit"], df["units"])
    df = df.sort_values("gross_profit", ascending=False)
    df = add_sno(df)
    return Report(
        key="7", sheet="7 Item Profitability",
        title=f"Item profitability, twelve months to {rd:%b-%Y}",
        df=df, cols=_item_gp_cols(), section=SECTION_GP, freeze_cols=2,
        desc="Units, net sales, gross profit and margin band for every item",
        note=("Items sold below cost show a negative GP %. The same table "
              "feeds the top and bottom 50 sheets."),
    )


def _item_gp_cols() -> list[Col]:
    return [
        Col("sno", "S No", "int", 6, align="center"),
        Col("item", "Item", "text", 40),
        Col("department", "Department", "text", 22),
        Col("units", "Units", "int", 11, total=True),
        Col("sales", "Net Sales", "usd", 15, total=True, cf="bar"),
        Col("cogs", "COGS", "usd", 15, total=True),
        Col("gross_profit", "Gross Profit", "usd", 15, total=True, cf="bar"),
        Col("gp_pct", "GP %", "pct", 9, align="center", cf="scale"),
        Col("gp_per_unit", "GP per Unit", "usd2", 12, align="center"),
        Col("band", "GP Band", "text", 11, align="center"),
    ]


def _extreme(data, rpt7: Report, ascending: bool) -> Report:
    rd = data.report_date
    df = (rpt7.df.drop(columns="sno")
          .sort_values("gross_profit", ascending=ascending, kind="stable")
          .head(TOP_N))
    df = add_sno(df)
    if ascending:
        key, sheet, what = "7B", "7B Bottom 50 Items", "Bottom 50 items by gross profit"
        desc = "The 50 items that earn the least gross profit, including losses"
    else:
        key, sheet, what = "7A", "7A Top 50 Items", "Top 50 items by gross profit"
        desc = "The 50 items that earn the most gross profit"
    return Report(
        key=key, sheet=sheet, title=f"{what}, twelve months to {rd:%b-%Y}",
        df=df, cols=_item_gp_cols(), section=SECTION_GP, freeze_cols=2,
        desc=desc,
        note=f"Combined gross profit of these {len(df)} items: ${df['gross_profit'].sum():,.0f}.",
    )


def build_top_items(data, rpt7: Report) -> Report:
    return _extreme(data, rpt7, ascending=False)


def build_bottom_items(data, rpt7: Report) -> Report:
    return _extreme(data, rpt7, ascending=True)


# ---------------------------------------------------------------------------
# Report 12 - monthly gross profit analysis, fiscal year to date
# ---------------------------------------------------------------------------

def fiscal_start(report_date: pd.Timestamp, fy_start_month: int) -> pd.Timestamp:
    year = report_date.year if report_date.month >= fy_start_month else report_date.year - 1
    return pd.Timestamp(year, fy_start_month, 1)


def fiscal_periods(data) -> list[pd.Period]:
    start = fiscal_start(data.report_date, data.fy_start_month)
    return list(pd.period_range(start, data.report_date, freq="M"))


_METRICS = [
    ("sales", "Net Sales", "usd", 14, True),
    ("sales_share", "% of Total Sales", "pct", 12, False),
    ("cogs", "COGS", "usd", 14, True),
    ("cogs_pct", "% COGS", "pct", 9, False),
    ("gp_pct", "% GP", "pct", 9, False),
    ("gp", "Gross Profit", "usd", 14, True),
    ("gp_share", "% of Total GP", "pct", 12, False),
]


def _gp_trend(data, by: list[str], lead: list[Col], key: str, sheet: str,
              title: str, desc: str, section: str = SECTION_GP) -> Report:
    periods = fiscal_periods(data)
    start = periods[0].start_time
    s = data.sales[(data.sales["date"] >= start)
                   & (data.sales["date"] <= data.report_date)].copy()
    s["_p"] = s["date"].dt.to_period("M")

    sales = (s.groupby(by + ["_p"])["net_sales"].sum().unstack("_p")
             .reindex(columns=periods).fillna(0.0))
    cogs = (s.groupby(by + ["_p"])["cogs"].sum().unstack("_p")
            .reindex(columns=periods).fillna(0.0))
    df = pd.DataFrame(index=sales.index)
    ytd_sales = sales.sum(axis=1)
    ytd_gp = ytd_sales - cogs.sum(axis=1)
    df["ytd_sales"] = ytd_sales
    df["ytd_gp"] = ytd_gp
    df["ytd_gp_pct"] = safe_div(ytd_gp, ytd_sales)

    for i, per in enumerate(periods):
        rev = sales[per].to_numpy(float)
        cg = cogs[per].to_numpy(float)
        gp = rev - cg
        df[f"p{i:02d}_sales"] = rev
        df[f"p{i:02d}_sales_share"] = safe_div(rev, rev.sum())
        df[f"p{i:02d}_cogs"] = cg
        df[f"p{i:02d}_cogs_pct"] = safe_div(cg, rev)
        df[f"p{i:02d}_gp_pct"] = safe_div(gp, rev)
        df[f"p{i:02d}_gp"] = gp
        df[f"p{i:02d}_gp_share"] = safe_div(gp, gp.sum())
    df = df.sort_values("ytd_sales", ascending=False).reset_index()
    df = add_sno(df)

    cols = [Col("sno", "S No", "int", 6, align="center"), *lead,
            Col("ytd_sales", "FY-to-Date Sales", "usd", 16, total=True, cf="bar"),
            Col("ytd_gp", "FY-to-Date GP", "usd", 15, total=True),
            Col("ytd_gp_pct", "FY-to-Date GP %", "pct", 12, align="center",
                cf="scale")]
    n_lead = len(cols)
    for i in range(len(periods)):
        for mk, head, fmt, width, tot in _METRICS:
            cols.append(Col(f"p{i:02d}_{mk}", head, fmt, width, total=tot,
                            align="center" if fmt == "pct" else None,
                            cf="scale" if mk == "gp_pct" else None))
    groups = [("Fiscal year to date", n_lead - 3, n_lead - 1)]
    for i, per in enumerate(periods):
        first = n_lead + i * len(_METRICS)
        groups.append((per.strftime("%b-%y"), first, first + len(_METRICS) - 1))

    return Report(
        key=key, sheet=sheet, title=title, df=df, cols=cols, section=section,
        header_groups=groups, freeze_cols=len(lead) + 1, desc=desc,
        note=(f"Fiscal year from {periods[0].start_time:%b-%Y} to "
              f"{data.report_date:%b-%Y}. Each month shows sales, COGS, GP and "
              "each row's share of that month's total."),
        extra={"periods": periods},
    )


def build_gp_customer(data) -> Report:
    p = fiscal_periods(data)
    return _gp_trend(
        data, ["customer"], [Col("customer", "Customer", "text", 36)],
        "12", "12 GP Trend by Customer",
        f"Monthly gross profit by customer, {p[0].strftime('%b-%y')} to "
        f"{p[-1].strftime('%b-%y')}",
        "Month-by-month sales, COGS and margin for each customer",
        section=SECTION_CUST)


def build_gp_department(data) -> Report:
    p = fiscal_periods(data)
    return _gp_trend(
        data, ["department"], [Col("department", "Department", "text", 26)],
        "12A", "12A GP Trend by Department",
        f"Monthly gross profit by department, {p[0].strftime('%b-%y')} to "
        f"{p[-1].strftime('%b-%y')}",
        "Month-by-month sales, COGS and margin for each department")


def build_gp_manager(data) -> Report:
    p = fiscal_periods(data)
    return _gp_trend(
        data, ["account_manager"],
        [Col("account_manager", "Account Manager", "text", 24)],
        "12B", "12B GP Trend by Manager",
        f"Monthly gross profit by account manager, {p[0].strftime('%b-%y')} to "
        f"{p[-1].strftime('%b-%y')}",
        "Month-by-month sales, COGS and margin for each account manager")


def build_gp_item(data) -> Report:
    p = fiscal_periods(data)
    return _gp_trend(
        data, ["item", "department"],
        [Col("item", "Item", "text", 38), Col("department", "Department", "text", 20)],
        "12C", "12C GP Trend by Item",
        f"Monthly gross profit by item, {p[0].strftime('%b-%y')} to "
        f"{p[-1].strftime('%b-%y')}",
        "Month-by-month sales, COGS and margin for each item",
        section=SECTION_PROD)
