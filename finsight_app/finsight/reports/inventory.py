"""Reports 4, 5, 8, 13 and 13A - inventory."""

from __future__ import annotations

import numpy as np
import pandas as pd

from ..spec import Col, Report
from ..utils import add_sno, safe_div

SECTION = "Inventory"

WINDOW_KEYS = ["w1", "w2", "w3", "w4", "w5", "w6"]
WINDOW_HEADERS = ["Last 30 days", "31-60 days", "61-90 days", "91-120 days",
                  "121-150 days", "151-180 days"]

EXPIRY_ORDER = ["Expired", "Within 30 days", "31-60 days", "61-90 days",
                "91-180 days", "181-270 days", "Over 270 days",
                "No expiry tracked", "Negative stock"]
AT_RISK = ["Expired", "Within 30 days", "31-60 days", "61-90 days"]


def _item_base(data) -> pd.DataFrame:
    """One row per item: stock, plus net units sold in each 30-day window."""
    rd = data.report_date
    inv = data.inventory
    stock = inv.groupby("item").agg(
        department=("department", "first"), stock_qty=("qty", "sum"),
        stock_value=("value", "sum"))

    s = data.sales
    age = (rd - s["date"]).dt.days
    recent = s[(age >= 0) & (age < 180)].copy()
    recent["_w"] = (age[recent.index] // 30).astype(int)
    win = (recent.groupby(["item", "_w"])["qty"].sum().unstack("_w")
           .reindex(columns=range(6)).fillna(0.0))
    win.columns = WINDOW_KEYS

    df = stock.join(win, how="outer")
    dept = s.drop_duplicates("item").set_index("item")["department"]
    df["department"] = df["department"].fillna(dept.reindex(df.index))
    df["department"] = df["department"].fillna("Unclassified")
    df[["stock_qty", "stock_value"] + WINDOW_KEYS] = (
        df[["stock_qty", "stock_value"] + WINDOW_KEYS].fillna(0.0))
    df.index.name = "item"
    return df.reset_index()


# ---------------------------------------------------------------------------
# Report 4 - reorder levels
# ---------------------------------------------------------------------------

def build_reorder(data) -> Report:
    rd = data.report_date
    df = _item_base(data)
    q = df["stock_qty"].to_numpy(float)
    w1, w2, w3, w4 = (df[k].to_numpy(float) for k in WINDOW_KEYS[:4])
    last120 = w1 + w2 + w3 + w4
    df["stock_for"] = np.select(
        [q <= 0, last120 <= 0, q < w1, q < w1 + w2, q < w1 + w2 + w3,
         q < w1 + w2 + w3 + w4],
        ["No stock", "No sales in 120 days", "Under 30 days", "30-60 days",
         "60-90 days", "90-120 days"],
        default="Over 120 days")
    df["daily_90"] = (df["w1"] + df["w2"] + df["w3"]) / 90.0
    df = df.sort_values(["department", "item"], kind="stable")
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("item", "Item", "text", 40),
        Col("department", "Department", "text", 22),
        Col("stock_qty", "Stock Qty", "int", 11, total=True),
        Col("stock_value", "Stock Value (Cost)", "usd", 16, total=True),
        Col("stock_for", "Stock Lasts", "text", 20, align="center"),
        Col("daily_90", "Avg Daily Sale (90d)", "ratio", 15, align="center"),
        *[Col(k, h, "int", 12, total=True) for k, h in zip(WINDOW_KEYS, WINDOW_HEADERS)],
    ]
    return Report(
        key="4", sheet="4 Reorder Levels",
        title=f"Item-wise reorder levels as on {rd:%d-%b-%Y}",
        df=df, cols=cols, section=SECTION, freeze_cols=2,
        desc="How long current stock lasts at recent sales rates, item by item",
        note=("Window columns are net units sold in successive 30-day periods "
              "counting back from the report date. Stock Lasts compares stock "
              "with cumulative sales of the latest 30 / 60 / 90 / 120 days."),
    )


# ---------------------------------------------------------------------------
# Report 5 - shelf life
# ---------------------------------------------------------------------------

def build_shelf_life(data) -> Report:
    rd = data.report_date
    df = data.inventory[["item", "department", "lot", "qty", "unit_cost",
                         "value", "expiry"]].copy()
    d = (df["expiry"] - rd).dt.days
    df["days_left"] = d
    df["category"] = np.select(
        [df["qty"] < 0, df["expiry"].isna(), d < 0, d <= 30, d <= 60,
         d <= 90, d <= 180, d <= 270],
        ["Negative stock", "No expiry tracked", "Expired", "Within 30 days",
         "31-60 days", "61-90 days", "91-180 days", "181-270 days"],
        default="Over 270 days")
    df["_o"] = df["category"].map({c: i for i, c in enumerate(EXPIRY_ORDER)})
    df = df.sort_values(["_o", "expiry", "item"], kind="stable").drop(columns="_o")
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("item", "Item", "text", 40),
        Col("department", "Department", "text", 22),
        Col("lot", "Lot No", "text", 14, align="center"),
        Col("qty", "Quantity", "int", 11, total=True),
        Col("unit_cost", "Unit Cost", "usd2", 11),
        Col("value", "Value (Cost)", "usd", 14, total=True, cf="bar"),
        Col("expiry", "Expiry Date", "date", 12, align="center"),
        Col("days_left", "Days to Expiry", "int", 13, align="center"),
        Col("category", "Expiry Category", "text", 20, align="center"),
    ]
    return Report(
        key="5", sheet="5 Shelf-Life Risk",
        title=f"Expired and near-expiry stock as on {rd:%d-%b-%Y}",
        df=df, cols=cols, section=SECTION, freeze_cols=2,
        desc="Stock lots by time to expiry, with the value at risk",
        note=("Value is quantity times unit cost. Lots without an expiry date "
              "are shown as 'No expiry tracked'. At risk = expired or "
              "expiring within 90 days."),
    )


# ---------------------------------------------------------------------------
# Report 8 - stock cover
# ---------------------------------------------------------------------------

COVER_ORDER = ["Out of stock", "Under 30 days", "30-120 days",
               "Over 120 days", "No sales in 180 days"]


def build_cover(data) -> Report:
    rd = data.report_date
    df = _item_base(data)
    df["sale_180"] = df[WINDOW_KEYS].sum(axis=1)
    df["daily"] = df["sale_180"] / 180.0
    df["cover"] = np.where(df["daily"] > 0, safe_div(df["stock_qty"], df["daily"]), np.nan)
    cover = df["cover"].to_numpy(float)
    df["status"] = np.select(
        [df["stock_qty"] <= 0, df["daily"] <= 0, cover < 30, cover <= 120],
        ["Out of stock", "No sales in 180 days", "Under 30 days", "30-120 days"],
        default="Over 120 days")
    # Cost of stock above 120 days of cover (or all of it if nothing sells).
    held = df["stock_value"].clip(lower=0)
    excess_share = np.where(df["status"] == "No sales in 180 days", 1.0,
                            np.where(cover > 120, 1 - 120 / np.where(cover > 0, cover, 1), 0.0))
    df["excess_value"] = np.where(df["stock_qty"] > 0, held * excess_share, 0.0)
    df = df.sort_values("excess_value", ascending=False, kind="stable")
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("item", "Item", "text", 40),
        Col("department", "Department", "text", 22),
        Col("stock_qty", "Stock Qty", "int", 11, total=True),
        Col("stock_value", "Stock Value (Cost)", "usd", 16, total=True),
        Col("sale_180", "Net Units Sold (180d)", "int", 15, total=True),
        Col("cover", "Days of Cover", "int", 12, align="center"),
        Col("status", "Status", "text", 22, align="center"),
        Col("excess_value", "Value Above 120 Days Cover", "usd", 17, total=True, cf="bar"),
    ]
    return Report(
        key="8", sheet="8 Stock Cover",
        title=f"Stock cover on 180-day sales as on {rd:%d-%b-%Y}",
        df=df, cols=cols, section=SECTION, freeze_cols=2,
        desc="Days of cover per item and the cost tied up beyond 120 days",
        note=("Days of cover = stock quantity divided by average daily sales "
              "over the last 180 days. Excess value is the part of stock cost "
              "beyond 120 days of cover."),
    )


# ---------------------------------------------------------------------------
# Report 13 - inventory turnover
# ---------------------------------------------------------------------------

def build_turnover(data) -> Report:
    rd = data.report_date
    start = rd.to_period("M").start_time
    days = int(rd.day)
    s = data.sales[(data.sales["date"] >= start) & (data.sales["date"] <= rd)]
    month = s.groupby("item").agg(sales=("net_sales", "sum"), cogs=("cogs", "sum"),
                                  department=("department", "first"))
    close = data.inventory.groupby("item").agg(
        closing=("value", "sum"), department=("department", "first"))
    have_open = data.opening_inventory is not None
    if have_open:
        op = data.opening_inventory.groupby("item").agg(
            opening=("value", "sum"), department=("department", "first"))
    else:
        op = pd.DataFrame(columns=["opening", "department"])

    items = month.index.union(close.index).union(op.index)
    df = pd.DataFrame(index=items)
    df["department"] = (close["department"].reindex(items)
                        .fillna(op["department"].reindex(items))
                        .fillna(month["department"].reindex(items))
                        .fillna("Unclassified"))
    df["sales"] = month["sales"].reindex(items).fillna(0.0)
    df["cogs"] = month["cogs"].reindex(items).fillna(0.0)
    df["closing"] = close["closing"].reindex(items).fillna(0.0)
    if have_open:
        df["opening"] = op["opening"].reindex(items).fillna(0.0)
        df["average"] = (df["opening"] + df["closing"]) / 2.0
        avg = df["average"].to_numpy(float)
        valid = np.where(avg > 0, avg, np.nan)
        df["turnover"] = safe_div(df["cogs"], valid)
        df["annualised"] = df["turnover"] * 365.0 / days
        df["dio"] = safe_div(valid, df["cogs"]) * days
        df.loc[df["cogs"] <= 0, "dio"] = np.nan
    else:
        for c in ("opening", "average", "turnover", "annualised", "dio"):
            df[c] = np.nan
    df.index.name = "item"
    df = df.reset_index().sort_values(["department", "item"], kind="stable")
    df = add_sno(df)
    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("department", "Department", "text", 22),
        Col("item", "Item", "text", 40),
        Col("sales", "Net Sales (Month)", "usd", 16, total=True),
        Col("cogs", "COGS (Month)", "usd", 15, total=True),
        Col("opening", "Opening Stock", "usd", 15, total=have_open),
        Col("closing", "Closing Stock", "usd", 15, total=True),
        Col("average", "Average Stock", "usd", 15, total=have_open),
        Col("turnover", "Turnover (Month)", "ratio", 14, align="center"),
        Col("annualised", "Turnover (Annualised)", "ratio", 17, align="center"),
        Col("dio", "Days Inventory (DIO)", "int", 16, align="center"),
    ]
    note = (f"Turnover = COGS for {start:%d-%b} to {rd:%d-%b-%Y} divided by "
            "average of opening and closing stock at cost; annualised over 365 "
            "days. Items with no average stock or no COGS are left blank.")
    if not have_open:
        note = "No opening stock was supplied, so turnover cannot be computed."
    return Report(
        key="13", sheet="13 Inventory Turnover",
        title=f"Inventory turnover for {rd:%b-%Y}",
        df=df, cols=cols, section=SECTION, freeze_cols=3,
        desc="COGS against average stock, annualised, with days inventory",
        note=note, extra={"have_open": have_open, "days": days},
    )


def build_observations(data, turnover: Report) -> Report:
    df = turnover.df
    have_open = turnover.extra["have_open"]
    obs: list[str] = []
    if not have_open:
        obs.append("No opening stock supplied: turnover ratios are unavailable.")
    neg = df[df["closing"] < 0]
    if len(neg):
        obs.append(f"{len(neg):,} item(s) show negative closing stock value "
                   f"(${neg['closing'].sum():,.0f}); review the stock ledger.")
    if have_open:
        nz = df[df["opening"] < 0]
        if len(nz):
            obs.append(f"{len(nz):,} item(s) show negative opening stock value.")
        unavailable = df[(df["average"].isna()) | (df["average"] <= 0)]
        sold = unavailable[unavailable["cogs"] > 0]
        if len(sold):
            obs.append(f"{len(sold):,} item(s) sold in the month but carry no "
                       "positive average stock, so their turnover is blank.")
    held = df[(df["cogs"] == 0) & ((df["closing"] > 0) | (df["opening"].fillna(0) > 0))]
    if len(held):
        obs.append(f"{len(held):,} item(s) carry stock of "
                   f"${held['closing'].clip(lower=0).sum():,.0f} at cost but "
                   "had no sales in the report month.")
    nostock = df[(df["cogs"] > 0) & (df["closing"] <= 0)]
    if len(nostock):
        obs.append(f"{len(nostock):,} item(s) sold in the month with zero or "
                   "negative closing stock, which points to late purchase "
                   "entries or stock adjustments.")
    exp = data.inventory
    expired = exp[(exp["expiry"].notna()) & (exp["expiry"] < data.report_date)
                  & (exp["qty"] > 0)]
    if len(expired):
        obs.append(f"{len(expired):,} lot(s) are past expiry, with stock at "
                   f"cost of ${expired['value'].sum():,.0f}.")
    if have_open:
        slow = df[(df["annualised"] < 4) & (df["cogs"] > 0)]
        if len(slow):
            obs.append(f"{len(slow):,} item(s) turn fewer than 4 times a year "
                       "on an annualised basis.")
    if not obs:
        obs.append("No inventory exceptions found for the report month.")
    out = pd.DataFrame({"sno": np.arange(1, len(obs) + 1), "observation": obs})
    return Report(
        key="13A", sheet="13A Observations",
        title="Observations on inventory turnover",
        df=out, section=SECTION, show_totals=False, freeze_cols=0,
        cols=[Col("sno", "S No", "int", 8, align="center"),
              Col("observation", "Observation", "text", 120)],
        desc="Exceptions found in the inventory data for the report month",
    )
