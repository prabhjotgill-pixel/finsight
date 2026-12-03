"""Run every report for one workbook."""

from __future__ import annotations

import time
from collections import OrderedDict
from dataclasses import dataclass, field

from . import kpis
from .loader import FinData
from .reports import inventory, profitability, receivables, sales
from .spec import Report


@dataclass
class Results:
    data: FinData
    reports: "OrderedDict[str, Report]"
    summary: kpis.Summary
    seconds: float = 0.0
    order: list[str] = field(default_factory=list)


def run_all(data: FinData) -> Results:
    t0 = time.time()
    r: dict[str, Report] = {}

    r["1"] = receivables.build(data)
    r["2"] = sales.build_customer_monthly(data)
    r["2A"] = sales.build_lapsed_customers(data, r["2"])
    r["3"] = sales.build_item_monthly(data)
    r["3A"] = sales.build_lapsing_items(data, r["3"])
    r["4"] = inventory.build_reorder(data)
    r["5"] = inventory.build_shelf_life(data)
    r["6"] = profitability.build_customer_gp(data)
    r["7"] = profitability.build_item_gp(data)
    r["7A"] = profitability.build_top_items(data, r["7"])
    r["7B"] = profitability.build_bottom_items(data, r["7"])
    r["8"] = inventory.build_cover(data)
    r["9"] = sales.build_state(data)
    r["10"] = sales.build_department(data)
    r["11"] = sales.build_city(data)
    r["12"] = profitability.build_gp_customer(data)
    r["12A"] = profitability.build_gp_department(data)
    r["12B"] = profitability.build_gp_manager(data)
    r["12C"] = profitability.build_gp_item(data)
    r["13"] = inventory.build_turnover(data)
    r["13A"] = inventory.build_observations(data, r["13"])
    r["14"] = sales.build_customer_abc(data)
    r["15"] = sales.build_item_abc(data)
    growth = sales.build_customer_growth(data)
    if growth is not None:
        r["16"] = growth

    summary = kpis.build(data, r)
    order = [k for k in REPORT_ORDER if k in r]
    ordered = {k: r[k] for k in order}
    return Results(data=data, reports=ordered, summary=summary,
                   seconds=time.time() - t0, order=order)


# Order used on the Index sheet and in the app.
REPORT_ORDER = [
    "1", "2", "2A", "14", "16", "6", "12",
    "3", "3A", "15", "7", "7A", "7B", "10", "12A", "12B", "12C",
    "4", "5", "8", "13", "13A",
    "9", "11",
]


SECTION_ORDER = ["Receivables", "Customers & sales", "Profitability",
                 "Products", "Inventory", "Geography & mix"]


def ordered_keys(reports: dict) -> list[str]:
    """Report keys grouped by section, keeping REPORT_ORDER inside a section."""
    pos = {k: i for i, k in enumerate(REPORT_ORDER)}
    return sorted(reports, key=lambda k: (
        SECTION_ORDER.index(reports[k].section)
        if reports[k].section in SECTION_ORDER else 99, pos.get(k, 99)))
