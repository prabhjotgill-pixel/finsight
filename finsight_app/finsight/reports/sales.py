"""Reports 2, 2A, 3, 3A, 9, 10, 11, 14, 15 and 16 - sales analysis."""

from __future__ import annotations

import numpy as np
import pandas as pd

from ..spec import Col, Report
from ..utils import (add_sno, month_keys, month_labels, monthly_matrix,
                     months_ago, safe_div)

N = 12
SECTION_CUST = "Customers & sales"
SECTION_PROD = "Products"
SECTION_GEO = "Geography & mix"


def _month_cols(rd, width=11) -> list[Col]:
    return [Col(k, lab, "usd", width, total=True)
            for k, lab in zip(month_keys(N), month_labels(rd, N))]


def ttm_sales(data) -> pd.DataFrame:
    """Sale rows in the twelve calendar months ending in the report month."""
    k = months_ago(data.sales["date"], data.report_date)
    return data.sales[(k >= 0) & (k < N)]


def prior_ttm_sales(data) -> pd.DataFrame:
    k = months_ago(data.sales["date"], data.report_date)
    return data.sales[(k >= N) & (k < 2 * N)]


# ---------------------------------------------------------------------------
# Lapse detection shared by Reports 2A and 3A
# ---------------------------------------------------------------------------

BANDS = [(2, "Last bought 2 months ago"), (3, "Last bought 3 months ago"),
         (4, "Last bought 4 months ago"), (5, "Last bought 5+ months ago")]


def _last_positive_k(m: np.ndarray) -> np.ndarray:
    """Months since the last month with net sales above zero (0 = this month).

    Columns run oldest to newest. Rows with no positive month return -1.
    """
    pos = m > 0
    newest_first = pos[:, ::-1]
    has = newest_first.any(axis=1)
    return np.where(has, newest_first.argmax(axis=1), -1)


def _band_label(k: np.ndarray) -> np.ndarray:
    out = np.full(len(k), "", dtype=object)
    for months, label in BANDS:
        hit = (k == months) if months < 5 else (k >= 5)
        out = np.where(hit, label, out)
    return out


# ---------------------------------------------------------------------------
# Report 2 and 2A - customers
# ---------------------------------------------------------------------------

def build_customer_monthly(data) -> Report:
    rd = data.report_date
    mat = monthly_matrix(data.sales, ["customer"], "net_sales", rd, N)
    df = mat.copy()
    df["total"] = df[month_keys(N)].sum(axis=1)
    cust = data.customers.set_index("customer")
    df = df.join(cust[["account_manager", "state"]], how="left")
    df["account_manager"] = df["account_manager"].fillna("Unassigned")
    df["state"] = df["state"].fillna("Unknown")
    df = df.sort_values("total", ascending=False).reset_index()
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("customer", "Customer", "text", 36),
        Col("account_manager", "Account Manager", "text", 18),
        Col("state", "State", "text", 16),
        Col("total", "12-Month Total", "usd", 15, total=True, cf="bar"),
        *_month_cols(rd),
    ]
    return Report(
        key="2", sheet="2 Monthly Sales by Customer",
        title=f"Monthly net sales by customer, twelve months to {rd:%b-%Y}",
        df=df, cols=cols, section=SECTION_CUST, freeze_cols=2,
        desc="Net sales by customer and month, largest customer first",
        note=(f"Net sales (after returns) in USD. {month_labels(rd, N)[-1]} "
              f"covers sales up to {rd:%d-%b-%Y}."),
    )


def build_lapsed_customers(data, rpt2: Report) -> Report:
    rd = data.report_date
    df2 = rpt2.df
    m = df2[month_keys(N)].to_numpy(float)
    k = _last_positive_k(m)
    labels = month_labels(rd, N)
    band = _band_label(k)
    flat = pd.DataFrame({
        "customer": df2["customer"], "account_manager": df2["account_manager"],
        "state": df2["state"], "band": band, "months_since": k,
        "last_month": [labels[N - 1 - i] if i >= 0 else "" for i in k],
        "total": df2["total"],
        "avg_active": [row[row > 0].mean() if (row > 0).any() else 0.0 for row in m],
    })
    rec = data.receivables.set_index("customer")["balance"]
    flat["open_ar"] = flat["customer"].map(rec).fillna(0.0)
    flat = flat[flat["band"] != ""].copy()
    flat = flat.sort_values(["months_since", "total"], ascending=[True, False])
    flat = add_sno(flat)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("customer", "Customer", "text", 36),
        Col("account_manager", "Account Manager", "text", 18),
        Col("state", "State", "text", 16),
        Col("band", "Lapse Band", "text", 26),
        Col("last_month", "Last Purchase", "text", 13, align="center"),
        Col("months_since", "Months Since", "int", 11, align="center"),
        Col("total", "12-Month Sales", "usd", 15, total=True),
        Col("avg_active", "Avg Monthly Sale (Active Months)", "usd", 18, total=True),
        Col("open_ar", "Open Receivable", "usd", 15, total=True),
    ]
    return Report(
        key="2A", sheet="2A Lapsed Customers",
        title=f"Customers that have stopped buying, as on {rd:%d-%b-%Y}",
        df=flat, cols=cols, section=SECTION_CUST, freeze_cols=2,
        desc="Customers with sales in the last 12 months but none recently",
        note=("A month counts as a sale only when net sales are above zero. "
              "Customers who bought last month or this month are not listed."),
    )


# ---------------------------------------------------------------------------
# Report 3 and 3A - items
# ---------------------------------------------------------------------------

def build_item_monthly(data) -> Report:
    rd = data.report_date
    mat = monthly_matrix(data.sales, ["item"], "net_sales", rd, N)
    keys = month_keys(N)
    df = mat.copy()
    df["total"] = df[keys].sum(axis=1)
    recent = df[keys[-3:]].sum(axis=1).to_numpy()
    prior = df[keys[-6:-3]].sum(axis=1).to_numpy()
    df["qtr_growth"] = np.where(prior > 0, safe_div(recent, prior) - 1.0, np.nan)
    dept = data.sales.drop_duplicates("item").set_index("item")["department"]
    df["department"] = dept.reindex(df.index).fillna("Unclassified")
    df = df.sort_values("total", ascending=False).reset_index()
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("item", "Item", "text", 40),
        Col("department", "Department", "text", 22),
        Col("total", "12-Month Total", "usd", 15, total=True, cf="bar"),
        Col("qtr_growth", "Last 3M vs Prior 3M", "pct", 14, align="center",
            cf="neg"),
        *_month_cols(rd),
    ]
    return Report(
        key="3", sheet="3 Monthly Sales by Item",
        title=f"Monthly net sales by item, twelve months to {rd:%b-%Y}",
        df=df, cols=cols, section=SECTION_PROD, freeze_cols=2,
        desc="Net sales by item and month with a quarter-on-quarter trend",
        note=("Last 3M vs Prior 3M compares the latest three months with the "
              "three before; blank where the earlier quarter had no sales."),
    )


def build_lapsing_items(data, rpt3: Report) -> Report:
    rd = data.report_date
    df3 = rpt3.df
    m = df3[month_keys(N)].to_numpy(float)
    k = _last_positive_k(m)
    labels = month_labels(rd, N)
    band = _band_label(k)
    flat = pd.DataFrame({
        "item": df3["item"], "department": df3["department"], "band": band,
        "months_since": k,
        "last_month": [labels[N - 1 - i] if i >= 0 else "" for i in k],
        "total": df3["total"],
    })
    stock = data.inventory.groupby("item")["value"].sum()
    flat["stock_value"] = flat["item"].map(stock).fillna(0.0)
    flat = flat[flat["band"] != ""].copy()
    flat = flat.sort_values(["months_since", "total"], ascending=[True, False])
    flat = add_sno(flat)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("item", "Item", "text", 40),
        Col("department", "Department", "text", 22),
        Col("band", "Lapse Band", "text", 26),
        Col("last_month", "Last Sale", "text", 12, align="center"),
        Col("months_since", "Months Since", "int", 11, align="center"),
        Col("total", "12-Month Sales", "usd", 15, total=True),
        Col("stock_value", "Stock on Hand (Cost)", "usd", 17, total=True),
    ]
    return Report(
        key="3A", sheet="3A Lapsing Items",
        title=f"Items that have stopped selling, as on {rd:%d-%b-%Y}",
        df=flat, cols=cols, section=SECTION_PROD, freeze_cols=2,
        desc="Items sold in the last 12 months but not recently, with stock held",
        note="Stock on hand is valued at cost from the closing Inventory sheet.",
    )


# ---------------------------------------------------------------------------
# Reports 9, 10, 11 - state, department and city
# ---------------------------------------------------------------------------

def _mix(data, by: list[str], key: str, sheet: str, title: str,
         labels: list[tuple[str, str, str, int]], desc: str,
         section: str = SECTION_GEO) -> Report:
    rd = data.report_date
    ttm = ttm_sales(data)
    mat = monthly_matrix(data.sales, by, "net_sales", rd, N)
    gp = ttm.groupby(by)["gross_profit"].sum().rename("gross_profit")
    buyers = (ttm[ttm["net_sales"] > 0].groupby(by)["customer"].nunique()
              .rename("customers"))
    df = mat.join(gp, how="left").join(buyers, how="left").fillna(0.0)
    keys = month_keys(N)
    df["total"] = df[keys].sum(axis=1)
    df["share"] = safe_div(df["total"], df["total"].sum())
    df["gp_pct"] = safe_div(df["gross_profit"], df["total"])
    recent = df[keys[-3:]].sum(axis=1).to_numpy()
    prior = df[keys[-6:-3]].sum(axis=1).to_numpy()
    df["qtr_growth"] = np.where(prior > 0, safe_div(recent, prior) - 1.0, np.nan)
    df = df.sort_values("total", ascending=False).reset_index()
    df = add_sno(df)
    lead = [Col(k, h, "text", w) for k, h, _f, w in labels]
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        *lead,
        Col("total", "12-Month Sales", "usd", 15, total=True, cf="bar"),
        Col("share", "% of Total", "pct", 11, align="center"),
        Col("gross_profit", "Gross Profit", "usd", 14, total=True),
        Col("gp_pct", "GP %", "pct", 9, align="center", cf="scale"),
        Col("customers", "Customers", "int", 11, align="center", total=True),
        Col("qtr_growth", "Last 3M vs Prior 3M", "pct", 14, align="center",
            cf="neg"),
        *_month_cols(rd, 12),
    ]
    return Report(key=key, sheet=sheet, title=title, df=df, cols=cols,
                  section=section, freeze_cols=1 + len(lead), desc=desc,
                  note="Twelve calendar months to the report month, net of returns.")


def build_state(data) -> Report:
    rd = data.report_date
    return _mix(data, ["state"], "9", "9 Sales by State",
                f"Sales by state, twelve months to {rd:%b-%Y}",
                [("state", "State", "text", 22)],
                "Net sales, gross profit and growth by US state")


def build_department(data) -> Report:
    rd = data.report_date
    return _mix(data, ["department"], "10", "10 Sales by Department",
                f"Sales by department, twelve months to {rd:%b-%Y}",
                [("department", "Department", "text", 26)],
                "Net sales, gross profit and growth by department",
                section=SECTION_PROD)


def build_city(data) -> Report:
    rd = data.report_date
    rep = _mix(data, ["state", "city"], "11", "11 Sales by City",
               f"Sales by city, twelve months to {rd:%b-%Y}",
               [("state", "State", "text", 18), ("city", "City", "text", 18)],
               "Net sales, gross profit and growth by US city")
    return rep


# ---------------------------------------------------------------------------
# Reports 14, 15 - concentration (ABC) and 16 - customer growth bridge
# ---------------------------------------------------------------------------

def _abc(df: pd.DataFrame) -> pd.DataFrame:
    df = df.sort_values("sales", ascending=False).copy()
    total = df["sales"].clip(lower=0).sum()
    df["share"] = safe_div(df["sales"].clip(lower=0), total)
    df["cum_share"] = df["share"].cumsum()
    before = df["cum_share"] - df["share"]
    df["abc"] = np.select([before < 0.80, before < 0.95], ["A", "B"], "C")
    df["gp_pct"] = safe_div(df["gross_profit"], df["sales"])
    return df.reset_index(drop=True)


def build_customer_abc(data) -> Report:
    rd = data.report_date
    ttm = ttm_sales(data)
    g = ttm.groupby("customer").agg(sales=("net_sales", "sum"),
                                    gross_profit=("gross_profit", "sum"))
    g = g[g["sales"] > 0]
    df = _abc(g.reset_index())
    cust = data.customers.set_index("customer")
    df["segment"] = df["customer"].map(cust["segment"]).fillna("Unclassified")
    df["state"] = df["customer"].map(cust["state"]).fillna("Unknown")
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("customer", "Customer", "text", 36),
        Col("segment", "Segment", "text", 24),
        Col("state", "State", "text", 16),
        Col("sales", "12-Month Sales", "usd", 15, total=True, cf="bar"),
        Col("share", "% of Total", "pct", 11, align="center"),
        Col("cum_share", "Cumulative %", "pct", 13, align="center"),
        Col("abc", "Class", "text", 8, align="center"),
        Col("gross_profit", "Gross Profit", "usd", 14, total=True),
        Col("gp_pct", "GP %", "pct", 9, align="center", cf="scale"),
    ]
    return Report(
        key="14", sheet="14 Customer ABC",
        title=f"Customer concentration (ABC), twelve months to {rd:%b-%Y}",
        df=df, cols=cols, section=SECTION_CUST, freeze_cols=2,
        desc="Which customers make up 80% (A), the next 15% (B) and the tail (C)",
        note=("Class A customers account for the first 80% of sales, B the "
              "next 15%, C the final 5%."),
    )


def build_item_abc(data) -> Report:
    rd = data.report_date
    ttm = ttm_sales(data)
    g = ttm.groupby(["item", "department"]).agg(
        sales=("net_sales", "sum"), gross_profit=("gross_profit", "sum"),
        units=("qty", "sum"))
    g = g[g["sales"] > 0]
    df = _abc(g.reset_index())
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("item", "Item", "text", 40),
        Col("department", "Department", "text", 22),
        Col("units", "Units Sold", "int", 12, total=True),
        Col("sales", "12-Month Sales", "usd", 15, total=True, cf="bar"),
        Col("share", "% of Total", "pct", 11, align="center"),
        Col("cum_share", "Cumulative %", "pct", 13, align="center"),
        Col("abc", "Class", "text", 8, align="center"),
        Col("gross_profit", "Gross Profit", "usd", 14, total=True),
        Col("gp_pct", "GP %", "pct", 9, align="center", cf="scale"),
    ]
    return Report(
        key="15", sheet="15 Item ABC",
        title=f"Item concentration (ABC), twelve months to {rd:%b-%Y}",
        df=df, cols=cols, section=SECTION_PROD, freeze_cols=2,
        desc="Which items make up 80% (A), the next 15% (B) and the tail (C)",
        note="Same 80 / 15 / 5 split as the customer ABC.",
    )


def has_prior_year(data) -> bool:
    """True when the data reaches back to the start of the prior 12 months."""
    start = (data.report_date.to_period("M") - (2 * N - 1)).start_time
    return data.sales["date"].min() <= start + pd.Timedelta(days=31)


def build_customer_growth(data) -> Report | None:
    if not has_prior_year(data):
        return None
    rd = data.report_date
    cur = ttm_sales(data).groupby("customer")["net_sales"].sum()
    pri = prior_ttm_sales(data).groupby("customer")["net_sales"].sum()
    df = pd.concat([pri.rename("prior"), cur.rename("current")], axis=1).fillna(0.0)
    df = df[(df["prior"] > 0) | (df["current"] > 0)].copy()
    df["change"] = df["current"] - df["prior"]
    df["change_pct"] = np.where(df["prior"] > 0,
                                safe_div(df["change"], df["prior"]), np.nan)
    df["status"] = np.select(
        [(df["prior"] <= 0) & (df["current"] > 0),
         (df["prior"] > 0) & (df["current"] <= 0),
         df["change_pct"] >= 0.05, df["change_pct"] <= -0.05],
        ["New", "Lost", "Growing", "Declining"], "Stable")
    cust = data.customers.set_index("customer")
    df = df.join(cust[["account_manager", "state"]], how="left")
    df["account_manager"] = df["account_manager"].fillna("Unassigned")
    df["state"] = df["state"].fillna("Unknown")
    df = df.sort_values("change", ascending=False).reset_index()
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("customer", "Customer", "text", 36),
        Col("account_manager", "Account Manager", "text", 18),
        Col("state", "State", "text", 16),
        Col("prior", "Prior 12 Months", "usd", 16, total=True),
        Col("current", "Latest 12 Months", "usd", 16, total=True),
        Col("change", "Change", "usd", 14, total=True, cf="neg"),
        Col("change_pct", "Change %", "pct", 11, align="center", cf="neg"),
        Col("status", "Status", "text", 12, align="center"),
    ]
    return Report(
        key="16", sheet="16 Customer Growth Bridge",
        title=f"Customer revenue bridge, latest vs prior 12 months to {rd:%b-%Y}",
        df=df, cols=cols, section=SECTION_CUST, freeze_cols=2,
        desc="What moved revenue year on year: new, lost, growing, declining",
        note=("New = no sales in the prior 12 months. Lost = no sales in the "
              "latest 12 months. Growing / Declining = change of 5% or more."),
    )
