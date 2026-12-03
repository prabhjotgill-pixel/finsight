"""Report description objects shared by the analytics, charts and exporter."""

from __future__ import annotations

from dataclasses import dataclass, field

import pandas as pd


@dataclass
class Col:
    """One output column."""
    key: str                      # column name in the DataFrame
    header: str                   # heading shown in the app and in Excel
    fmt: str = "text"             # text | int | usd | usd2 | pct | ratio | date
    width: float = 12
    total: bool = False           # add a SUBTOTAL for this column in Excel
    align: str | None = None      # left | center | right
    cf: str | None = None         # Excel conditional format: bar | scale | neg


@dataclass
class Report:
    key: str                      # "1", "2A" ...
    sheet: str                    # Excel sheet name (31 characters at most)
    title: str
    df: pd.DataFrame
    cols: list[Col]
    section: str = ""             # grouping on the Index sheet
    desc: str = ""                # one-line description for the Index sheet
    note: str = ""                # basis of preparation, shown under the title
    header_groups: list[tuple[str, int, int]] | None = None
    show_totals: bool = True
    freeze_cols: int = 2
    extra: dict = field(default_factory=dict)   # side data for charts
