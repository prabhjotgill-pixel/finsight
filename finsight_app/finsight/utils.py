"""Small helpers shared by the report modules."""

from __future__ import annotations

import numpy as np
import pandas as pd


def months_ago(dates: pd.Series, report_date: pd.Timestamp) -> pd.Series:
    """Calendar months between each date and the report month (0 = same month)."""
    now = report_date.year * 12 + report_date.month
    return now - (dates.dt.year * 12 + dates.dt.month)


def month_labels(report_date: pd.Timestamp, n: int) -> list[str]:
    """Oldest to newest, e.g. ['Nov-25', ..., 'Oct-26']."""
    periods = pd.period_range(end=report_date.to_period("M"), periods=n, freq="M")
    return [p.strftime("%b-%y") for p in periods]


def month_keys(n: int) -> list[str]:
    return [f"m{j:02d}" for j in range(n)]


def monthly_matrix(df: pd.DataFrame, by: list[str], value: str,
                   report_date: pd.Timestamp, n: int = 12) -> pd.DataFrame:
    """Sum of `value` by key and month, columns oldest to newest (m00..)."""
    k = months_ago(df["date"], report_date)
    sub = df.loc[(k >= 0) & (k < n), by + [value]].copy()
    sub["_k"] = k[(k >= 0) & (k < n)]
    out = (sub.groupby(by + ["_k"])[value].sum().unstack("_k")
           .reindex(columns=range(n - 1, -1, -1)).fillna(0.0))
    out.columns = month_keys(n)
    return out


def safe_div(num, den):
    n = np.asarray(num, dtype=float)
    d = np.asarray(den, dtype=float)
    with np.errstate(divide="ignore", invalid="ignore"):
        return np.where(d != 0, n / d, np.nan)


def first_nonblank(series: pd.Series) -> str:
    for v in series:
        t = str(v).strip()
        if t:
            return t
    return ""


def sort_key(s) -> str:
    return str(s).replace("-", "").replace("'", "").casefold()


def add_sno(df: pd.DataFrame) -> pd.DataFrame:
    df = df.reset_index(drop=True)
    df.insert(0, "sno", np.arange(1, len(df) + 1))
    return df


GP_BANDS = [
    (-np.inf, 0.00, "Below 0%"),
    (0.00, 0.10, "0-10%"),
    (0.10, 0.20, "10-20%"),
    (0.20, 0.30, "20-30%"),
    (0.30, 0.40, "30-40%"),
    (0.40, 0.50, "40-50%"),
    (0.50, np.inf, "50%+"),
]
GP_BAND_LABELS = [b[2] for b in GP_BANDS]


def gp_band(pct: np.ndarray) -> np.ndarray:
    """Label a GP% with its band; lower bound inclusive, upper exclusive."""
    pct = np.asarray(pct, dtype=float)
    out = np.full(len(pct), "No sales", dtype=object)
    for lo, hi, label in GP_BANDS:
        out = np.where((pct >= lo) & (pct < hi), label, out)
    return np.where(np.isnan(pct), "No sales", out)


def window_sum(df: pd.DataFrame, report_date: pd.Timestamp, days: int,
               value: str) -> float:
    lo = report_date - pd.Timedelta(days=days - 1)
    m = (df["date"] >= lo) & (df["date"] <= report_date)
    return float(df.loc[m, value].sum())
