"""Report 1 - Receivables aging."""

from __future__ import annotations

import numpy as np
import pandas as pd

from ..constants import AGING_BUCKETS
from ..spec import Col, Report
from ..utils import add_sno, safe_div

EDGES = [30, 60, 90, 120, 150, 180]
BUCKET_KEYS = [f"b{i}" for i in range(1, 8)]
SECTION = "Receivables"


def allocate_invoices(data) -> pd.DataFrame:
    """Match each customer's closing balance to its newest invoices first.

    A closing balance is assumed to be made up of the most recent invoices
    (first in, first out settlement). Whatever the invoices cannot explain is
    carried in the oldest bucket. Returns one row per (customer, invoice) that
    carries part of the balance, with the age in days and the days past due.
    """
    rd = data.report_date
    bal = data.receivables[data.receivables["balance"] > 0]
    inv = (data.sales.groupby(["customer", "invoice_no"], sort=False)
           .agg(date=("date", "min"), value=("net_sales", "sum"),
                terms=("terms", "first"))
           .reset_index())
    inv = inv[inv["value"] > 0]
    inv = inv.sort_values(["customer", "date"], ascending=[True, False],
                          kind="stable")
    inv["before"] = inv.groupby("customer")["value"].cumsum() - inv["value"]
    inv = inv.merge(bal, on="customer", how="inner")
    inv["alloc"] = np.minimum(inv["value"],
                              np.maximum(inv["balance"] - inv["before"], 0.0))
    inv = inv[inv["alloc"] > 0].copy()
    inv["age"] = (rd - inv["date"]).dt.days
    inv["past_due"] = (inv["age"] - inv["terms"]).clip(lower=0)
    return inv[["customer", "invoice_no", "date", "alloc", "age", "terms",
                "past_due"]]


def build(data) -> Report:
    rd = data.report_date
    bal = data.receivables[data.receivables["balance"] > 0].copy()
    credit_total = float(
        data.receivables.loc[data.receivables["balance"] < 0, "balance"].sum())
    inv = allocate_invoices(data)

    inv["bucket"] = np.searchsorted(EDGES, inv["age"].to_numpy(), side="left")
    piv = (inv.pivot_table(index="customer", columns="bucket", values="alloc",
                           aggfunc="sum", fill_value=0.0)
           .reindex(columns=range(7), fill_value=0.0))
    piv.columns = BUCKET_KEYS

    df = bal.set_index("customer").join(piv).fillna(0.0)
    # Balance that no invoice explains is treated as the oldest debt.
    unexplained = (df["balance"] - df[BUCKET_KEYS].sum(axis=1)).clip(lower=0)
    df["b7"] = df["b7"] + unexplained

    overdue_inv = inv.assign(over=np.where(inv["past_due"] > 0, inv["alloc"], 0.0))
    over = overdue_inv.groupby("customer")["over"].sum()
    df["overdue"] = over.reindex(df.index).fillna(0.0) + unexplained
    df["overdue_pct"] = safe_div(df["overdue"], df["balance"])
    wt = inv.assign(w=inv["alloc"] * inv["age"]).groupby("customer")[["w", "alloc"]].sum()
    df["avg_age"] = safe_div(wt["w"].reindex(df.index), wt["alloc"].reindex(df.index))

    cust = data.customers.set_index("customer")
    df = df.join(cust[["account_manager", "state", "terms"]], how="left")
    df["account_manager"] = df["account_manager"].fillna("Unassigned")
    df["state"] = df["state"].fillna("Unknown")
    df["terms"] = df["terms"].fillna(30)
    df = df.sort_values("balance", ascending=False).reset_index()
    df = add_sno(df)

    cols = [
        Col("sno", "S No", "int", 6, align="center"),
        Col("customer", "Customer", "text", 36),
        Col("account_manager", "Account Manager", "text", 18),
        Col("state", "State", "text", 16),
        Col("terms", "Terms (Days)", "int", 10, align="center"),
        Col("balance", "Closing Balance", "usd", 15, total=True, cf="bar"),
        *[Col(k, f"{h} days", "usd", 13, total=True)
          for k, h in zip(BUCKET_KEYS, AGING_BUCKETS)],
        Col("overdue", "Past Due", "usd", 14, total=True, cf="bar"),
        Col("overdue_pct", "% Past Due", "pct", 11, align="center", cf="scale"),
        Col("avg_age", "Avg Invoice Age (Days)", "int", 13, align="center"),
    ]
    return Report(
        key="1", sheet="1 Receivables Aging",
        title=f"Receivables aging as on {rd:%d-%b-%Y}",
        df=df, cols=cols, section=SECTION, freeze_cols=2,
        desc="Who owes what, how old it is, and how much is past credit terms",
        note=("Closing balance is matched to each customer's newest invoices "
              "first. Past Due = invoice age beyond the customer's credit "
              "terms. Customers with a credit balance are excluded "
              f"(${-credit_total:,.0f} in total)."),
        extra={"invoices": inv, "credit_total": credit_total},
    )
