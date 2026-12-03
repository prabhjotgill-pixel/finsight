"""Reconciliation and robustness tests. Run with:  pytest -q"""

import io

import numpy as np
import pandas as pd
import pytest

from finsight.exporter import build_workbook
from finsight.loader import DataError, load_workbook_bytes
from finsight.pipeline import run_all
from finsight.sample_data import sample_bytes


@pytest.fixture(scope="module")
def results():
    return run_all(load_workbook_bytes(sample_bytes()))


def _ttm(data):
    s, rd = data.sales, data.report_date
    k = (rd.year * 12 + rd.month) - (s["date"].dt.year * 12 + s["date"].dt.month)
    return s[(k >= 0) & (k < 12)]


def test_receivables_reconcile(results):
    d = results.data
    aging = results.reports["1"].df
    positive = d.receivables.loc[d.receivables["balance"] > 0, "balance"].sum()
    assert aging["balance"].sum() == pytest.approx(positive)
    buckets = aging[[f"b{i}" for i in range(1, 8)]].sum().sum()
    assert buckets == pytest.approx(aging["balance"].sum())


@pytest.mark.parametrize("key,col", [("2", "total"), ("6", "sales"),
                                     ("7", "sales"), ("9", "total"),
                                     ("10", "total"), ("11", "total"),
                                     ("3", "total")])
def test_sales_totals_agree(results, key, col):
    assert results.reports[key].df[col].sum() == pytest.approx(
        _ttm(results.data)["net_sales"].sum())


@pytest.mark.parametrize("key", ["12", "12A", "12B", "12C"])
def test_fiscal_ytd_totals(results, key):
    s = results.data.sales
    ytd = s[(s["date"] >= "2026-02-01") & (s["date"] <= results.data.report_date)]
    df = results.reports[key].df
    assert df["ytd_sales"].sum() == pytest.approx(ytd["net_sales"].sum())
    assert df["ytd_gp"].sum() == pytest.approx(ytd["gross_profit"].sum())


def test_inventory_values_agree(results):
    total = results.data.inventory["value"].sum()
    for key in ("4", "5", "8"):
        assert results.reports[key].df["stock_value" if key != "5" else "value"].sum() \
            == pytest.approx(total)


def test_revenue_bridge_reconciles(results):
    b = results.summary.bridge
    assert b["value"].iloc[0] + b["value"].iloc[1:5].sum() == pytest.approx(b["value"].iloc[5])


def test_export_has_index_and_back_buttons(results):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(build_workbook(results)))
    assert wb.sheetnames[0] == "Index"
    index_targets = {c.hyperlink.location for row in wb["Index"].iter_rows()
                     for c in row if c.hyperlink}
    for name in wb.sheetnames[1:]:
        assert f"'{name}'!A1" in index_targets
        assert wb[name]["A1"].hyperlink.location == "'Index'!A1"


def _pack(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as xw:
        for k, v in sheets.items():
            v.to_excel(xw, sheet_name=k, index=False)
    return buf.getvalue()


def _sheets():
    return pd.read_excel(io.BytesIO(sample_bytes()), sheet_name=None)


def test_missing_sheet_gives_clear_error():
    s = _sheets()
    del s["Receivables"]
    with pytest.raises(DataError) as err:
        load_workbook_bytes(_pack(s))
    assert "Receivables" in err.value.problems[0]


def test_missing_column_gives_clear_error():
    s = _sheets()
    s["Sales"] = s["Sales"].drop(columns=["COGS"])
    with pytest.raises(DataError) as err:
        load_workbook_bytes(_pack(s))
    assert "COGS" in err.value.problems[0]


def test_short_history_skips_bridge_only():
    s = _sheets()
    s["Sales"] = s["Sales"][s["Sales"]["Invoice Date"] >= "2026-03-01"]
    r = run_all(load_workbook_bytes(_pack(s)))
    assert "16" not in r.reports and "1" in r.reports


def test_no_opening_inventory_still_runs():
    s = _sheets()
    del s["Opening Inventory"]
    r = run_all(load_workbook_bytes(_pack(s)))
    assert np.isnan(r.summary.m["turnover_annual"])
