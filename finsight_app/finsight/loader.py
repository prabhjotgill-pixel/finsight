"""
FinSight - loader.py
====================
Reads the uploaded workbook, checks it, and returns clean DataFrames.

Expected sheets (names and column headings are matched ignoring case and
extra spaces):

    Company            Setting | Value
                       rows: Company Name, Report Date, Currency,
                             Fiscal Year Start Month, Opening Stock Date
    Customers          Customer | Segment | Account Manager | City | State |
                       Credit Terms (Days)
    Sales              Invoice No | Invoice Date | Customer | Item |
                       Department | Quantity | Net Sales | COGS
    Receivables        Customer | Closing Balance
    Inventory          Item | Department | Lot No | Quantity | Unit Cost |
                       Expiry Date
    Opening Inventory  Item | Department | Quantity | Unit Cost     (optional)

Problems that stop the analysis raise DataError with a plain-language list.
Problems that can be worked around are collected in FinData.warnings.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from .constants import ABBR_TO_STATE, US_STATE_ABBR

REQUIRED_SHEETS = {
    "Company": ["Setting", "Value"],
    "Customers": ["Customer", "Segment", "Account Manager", "City", "State",
                  "Credit Terms (Days)"],
    "Sales": ["Invoice No", "Invoice Date", "Customer", "Item", "Department",
              "Quantity", "Net Sales", "COGS"],
    "Receivables": ["Customer", "Closing Balance"],
    "Inventory": ["Item", "Department", "Lot No", "Quantity", "Unit Cost",
                  "Expiry Date"],
}
OPTIONAL_SHEETS = {
    "Opening Inventory": ["Item", "Department", "Quantity", "Unit Cost"],
}

RENAME = {
    "Customers": {"Customer": "customer", "Segment": "segment",
                  "Account Manager": "account_manager", "City": "city",
                  "State": "state", "Credit Terms (Days)": "terms"},
    "Sales": {"Invoice No": "invoice_no", "Invoice Date": "date",
              "Customer": "customer", "Item": "item",
              "Department": "department", "Quantity": "qty",
              "Net Sales": "net_sales", "COGS": "cogs"},
    "Receivables": {"Customer": "customer", "Closing Balance": "balance"},
    "Inventory": {"Item": "item", "Department": "department",
                  "Lot No": "lot", "Quantity": "qty", "Unit Cost": "unit_cost",
                  "Expiry Date": "expiry"},
    "Opening Inventory": {"Item": "item", "Department": "department",
                          "Quantity": "qty", "Unit Cost": "unit_cost"},
}
NUMERIC = {"qty", "net_sales", "cogs", "balance", "unit_cost", "terms"}
DEFAULT_TERMS = 30


class DataError(Exception):
    """The workbook cannot be analysed. .problems lists what to fix."""

    def __init__(self, problems: list[str]):
        super().__init__("; ".join(problems))
        self.problems = problems


@dataclass
class FinData:
    company_name: str
    report_date: pd.Timestamp
    currency: str
    fy_start_month: int
    opening_date: pd.Timestamp | None
    customers: pd.DataFrame
    sales: pd.DataFrame
    receivables: pd.DataFrame
    inventory: pd.DataFrame
    opening_inventory: pd.DataFrame | None
    warnings: list[str] = field(default_factory=list)
    stats: dict = field(default_factory=dict)


def _norm(text) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip().casefold()


def _clean_text(series: pd.Series) -> pd.Series:
    out = series.fillna("").astype(str).str.strip()
    # Spreadsheet exports sometimes carry control characters.
    return out.str.replace(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", regex=True)


def _read_sheet(xl: pd.ExcelFile, wanted: str, columns: list[str],
                problems: list[str], required: bool) -> pd.DataFrame | None:
    by_norm = {_norm(n): n for n in xl.sheet_names}
    actual = by_norm.get(_norm(wanted))
    if actual is None:
        if required:
            problems.append(
                f"Sheet '{wanted}' is missing. Sheets found: "
                f"{', '.join(xl.sheet_names)}.")
        return None
    df = xl.parse(actual)
    header = {_norm(c): c for c in df.columns}
    missing = [c for c in columns if _norm(c) not in header]
    if missing:
        problems.append(
            f"Sheet '{wanted}' is missing column(s): {', '.join(missing)}. "
            f"Columns found: {', '.join(str(c) for c in df.columns)}.")
        return None
    df = df[[header[_norm(c)] for c in columns]].copy()
    df.columns = columns
    return df.rename(columns=RENAME.get(wanted, {}))


_SLASH_DATE = re.compile(r"^\s*(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})")


def _parse_dates(series: pd.Series) -> pd.Series:
    """Parse dates, telling day-first from month-first text where the data
    makes it clear (a first part above 12 means day-first, a second part above
    12 means month-first). Ambiguous text is read month-first, the US style."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return series.dt.normalize()
    text = series.dropna().astype(str)
    parts = text.str.extract(_SLASH_DATE).dropna()
    dayfirst = False
    if not parts.empty:
        first = pd.to_numeric(parts[0], errors="coerce")
        second = pd.to_numeric(parts[1], errors="coerce")
        if (first > 12).any() and not (second > 12).any():
            dayfirst = True
    return pd.to_datetime(series, errors="coerce", dayfirst=dayfirst,
                          format="mixed").dt.normalize()


def _coerce(df: pd.DataFrame) -> pd.DataFrame:
    for col in df.columns:
        if col in NUMERIC:
            df[col] = pd.to_numeric(df[col], errors="coerce")
        elif col in ("date", "expiry"):
            df[col] = _parse_dates(df[col])
        else:
            df[col] = _clean_text(df[col])
    return df


def _company_settings(df: pd.DataFrame, problems: list[str],
                      warnings: list[str]) -> dict:
    df = df.copy()
    df["Setting"] = df["Setting"].map(_norm)
    lookup = dict(zip(df["Setting"], df["Value"]))

    name = str(lookup.get("company name", "") or "").strip()
    if not name:
        warnings.append("Company Name is blank on the Company sheet.")
        name = "Company"

    raw_date = lookup.get("report date")
    report_date = pd.to_datetime(raw_date, errors="coerce")
    if pd.isna(report_date):
        problems.append(
            "Company sheet: 'Report Date' is missing or is not a valid date.")

    fy = lookup.get("fiscal year start month")
    try:
        fy = int(fy)
        if not 1 <= fy <= 12:
            raise ValueError
    except (TypeError, ValueError):
        warnings.append("Fiscal Year Start Month is missing or invalid; "
                        "January was used.")
        fy = 1

    opening = pd.to_datetime(lookup.get("opening stock date"), errors="coerce")
    currency = str(lookup.get("currency", "USD") or "USD").strip() or "USD"
    return dict(name=name, report_date=report_date, fy=fy,
                opening=None if pd.isna(opening) else opening.normalize(),
                currency=currency)


def load_workbook_bytes(content: bytes) -> FinData:
    try:
        xl = pd.ExcelFile(io.BytesIO(content), engine="openpyxl")
    except Exception as exc:  # corrupt file, wrong format, password ...
        raise DataError([
            "The file could not be opened as an .xlsx workbook "
            f"({type(exc).__name__}). Upload the Excel file as downloaded."
        ]) from exc

    problems: list[str] = []
    warnings: list[str] = []

    raw = {name: _read_sheet(xl, name, cols, problems, True)
           for name, cols in REQUIRED_SHEETS.items()}
    opening_raw = _read_sheet(xl, "Opening Inventory",
                              OPTIONAL_SHEETS["Opening Inventory"],
                              problems, False)
    if problems:
        raise DataError(problems)

    settings = _company_settings(raw["Company"], problems, warnings)
    if problems:
        raise DataError(problems)
    report_date = pd.Timestamp(settings["report_date"]).normalize()

    # --- customers ------------------------------------------------------
    customers = _coerce(raw["Customers"])
    customers = customers[customers["customer"] != ""].copy()
    customers["_key"] = customers["customer"].str.casefold()
    dup = int(customers["_key"].duplicated().sum())
    if dup:
        warnings.append(f"Customers: {dup:,} duplicate customer name(s) "
                        "ignored (first entry kept).")
        customers = customers.drop_duplicates("_key")
    customers["terms"] = customers["terms"].fillna(DEFAULT_TERMS)
    for col, default in (("segment", "Unclassified"),
                         ("account_manager", "Unassigned"),
                         ("city", "Unknown"), ("state", "Unknown")):
        customers.loc[customers[col] == "", col] = default
    # Accept two-letter state codes, store full state names.
    customers["state"] = customers["state"].map(
        lambda s: ABBR_TO_STATE.get(s.upper(), s) if len(s) == 2 else s)
    not_us = sorted(set(customers["state"]) - set(US_STATE_ABBR) - {"Unknown"})
    if not_us:
        warnings.append("Customers: state value(s) not recognised as US "
                        f"states: {', '.join(not_us[:5])}.")
    canon = dict(zip(customers["_key"], customers["customer"]))

    def canonical(series: pd.Series) -> pd.Series:
        return series.str.casefold().map(canon).fillna(series)

    # --- sales ----------------------------------------------------------
    sales = _coerce(raw["Sales"])
    n0 = len(sales)
    bad = sales["date"].isna() | (sales["customer"] == "") | (sales["item"] == "")
    if bad.any():
        warnings.append(f"Sales: {int(bad.sum()):,} of {n0:,} rows skipped "
                        "(blank customer or item, or unreadable date).")
    sales = sales[~bad].copy()
    for col in ("qty", "net_sales", "cogs"):
        sales[col] = sales[col].fillna(0.0)
    future = sales["date"] > report_date
    if future.any():
        warnings.append(f"Sales: {int(future.sum()):,} row(s) dated after the "
                        f"report date ({report_date:%d-%b-%Y}) were excluded.")
        sales = sales[~future].copy()
    sales["customer"] = canonical(sales["customer"])
    sales.loc[sales["department"] == "", "department"] = "Unclassified"
    sales["gross_profit"] = sales["net_sales"] - sales["cogs"]

    attrs = customers.set_index("customer")[
        ["segment", "account_manager", "city", "state", "terms"]]
    sales = sales.join(attrs, on="customer")
    unmapped = sales["segment"].isna()
    if unmapped.any():
        names = sales.loc[unmapped, "customer"].nunique()
        warnings.append(f"Sales: {names:,} customer(s) are not on the "
                        "Customers sheet; shown with state 'Unknown'.")
    sales["segment"] = sales["segment"].fillna("Unclassified")
    sales["account_manager"] = sales["account_manager"].fillna("Unassigned")
    sales["city"] = sales["city"].fillna("Unknown")
    sales["state"] = sales["state"].fillna("Unknown")
    sales["terms"] = sales["terms"].fillna(DEFAULT_TERMS)
    sales = sales.reset_index(drop=True)
    if sales.empty:
        raise DataError(["The Sales sheet has no usable rows on or before the "
                         "report date."])

    # --- receivables ----------------------------------------------------
    rec = _coerce(raw["Receivables"])
    rec = rec[rec["customer"] != ""].copy()
    rec["customer"] = canonical(rec["customer"])
    rec["balance"] = rec["balance"].fillna(0.0)
    rec = rec.groupby("customer", sort=False, as_index=False)["balance"].sum()
    not_in_master = ~rec["customer"].isin(customers["customer"])
    if not_in_master.any():
        warnings.append(f"Receivables: {int(not_in_master.sum()):,} "
                        "customer(s) are not on the Customers sheet.")

    # --- inventory ------------------------------------------------------
    inv = _coerce(raw["Inventory"])
    inv = inv[inv["item"] != ""].copy()
    inv["qty"] = inv["qty"].fillna(0.0)
    inv["unit_cost"] = inv["unit_cost"].fillna(0.0)
    inv.loc[inv["department"] == "", "department"] = "Unclassified"
    inv["value"] = inv["qty"] * inv["unit_cost"]
    inv = inv.reset_index(drop=True)

    opening = None
    if opening_raw is not None:
        opening = _coerce(opening_raw)
        opening = opening[opening["item"] != ""].copy()
        opening["qty"] = opening["qty"].fillna(0.0)
        opening["unit_cost"] = opening["unit_cost"].fillna(0.0)
        opening.loc[opening["department"] == "", "department"] = "Unclassified"
        opening["value"] = opening["qty"] * opening["unit_cost"]
        opening = opening.reset_index(drop=True)
        if settings["opening"] is None:
            warnings.append("Opening Stock Date is missing on the Company "
                            "sheet; the previous month-end was assumed.")
    else:
        warnings.append("No 'Opening Inventory' sheet found; inventory "
                        "turnover reports are limited to closing stock.")
    opening_date = settings["opening"]
    if opening is not None and opening_date is None:
        opening_date = report_date.to_period("M").start_time - pd.Timedelta(days=1)

    stats = {
        "Customers": len(customers),
        "Sales rows": len(sales),
        "Invoices": int(sales.loc[sales["net_sales"] > 0, "invoice_no"].nunique()),
        "Items sold": int(sales["item"].nunique()),
        "Sales from": f"{sales['date'].min():%d-%b-%Y}",
        "Sales to": f"{sales['date'].max():%d-%b-%Y}",
    }
    return FinData(
        company_name=settings["name"], report_date=report_date,
        currency=settings["currency"], fy_start_month=settings["fy"],
        opening_date=opening_date,
        customers=customers.drop(columns="_key").reset_index(drop=True),
        sales=sales, receivables=rec, inventory=inv,
        opening_inventory=opening, warnings=warnings, stats=stats)
