"""
FinSight - exporter.py
======================
Builds the combined Excel workbook:

    Index                a button to every sheet
    Executive Summary    KPIs, written observations and three native charts
    <one sheet per report>, each with a button back to the Index

Totals are live SUBTOTAL formulas, so they follow any filter the reader sets.
"""

from __future__ import annotations

import io
import math

import numpy as np
import pandas as pd
import xlsxwriter

from . import config, kpis
from .constants import AMBER, GREEN, INK, NAVY, PAPER, RED
from .pipeline import SECTION_ORDER, Results, ordered_keys
from .spec import Col, Report
from .utils import month_keys

FONT = "Arial"
INDEX = "Index"
SUMMARY = "Executive Summary"

NUM_FORMATS = {
    "usd": '"$"#,##0;[Red]-"$"#,##0;"-"',
    "usd2": '"$"#,##0.00;[Red]-"$"#,##0.00',
    "int": '#,##0;[Red]-#,##0;"-"',
    "pct": '0.0%;[Red]-0.0%',
    "ratio": '0.00',
    "date": "dd-mmm-yy",
    "text": "@",
}
SECTION_COLORS = {
    "Receivables": "#C8382E", "Customers & sales": "#0B6E4F",
    "Profitability": "#E09F3E", "Products": "#1F3A5F",
    "Inventory": "#3AA6A0", "Geography & mix": "#7C8DA5",
}


class _Formats:
    def __init__(self, wb: xlsxwriter.Workbook):
        self.wb = wb
        self._cache: dict = {}

    def get(self, **props):
        key = tuple(sorted(props.items()))
        if key not in self._cache:
            base = {"font_name": FONT, "font_size": 10, "valign": "vcenter"}
            base.update(props)
            self._cache[key] = self.wb.add_format(base)
        return self._cache[key]

    def cell(self, col: Col):
        props = {}
        if col.fmt in NUM_FORMATS and col.fmt != "text":
            props["num_format"] = NUM_FORMATS[col.fmt]
        align = col.align or ("left" if col.fmt == "text" else "right")
        props["align"] = align
        return self.get(**props)


def _clean_sheet_name(name: str) -> str:
    return name[:31]


def _nav_button(ws, f: _Formats, label: str, target: str, row=0, c0=0, c1=1):
    fmt = f.get(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="center",
                border=1, border_color=NAVY)
    if c1 > c0:
        ws.merge_range(row, c0, row, c1, label, fmt)
    ws.write_url(row, c0, f"internal:'{target}'!A1", fmt, string=label)


# ---------------------------------------------------------------------------
# Report sheet
# ---------------------------------------------------------------------------

def _write_report(wb, f: _Formats, rep: Report, results: Results) -> None:
    data = results.data
    ws = wb.add_worksheet(_clean_sheet_name(rep.sheet))
    ws.set_tab_color(SECTION_COLORS.get(rep.section, NAVY))
    ws.hide_gridlines(2)
    ws.set_default_row(16)

    _nav_button(ws, f, "◀ Index", INDEX, 0, 0, 1)
    ws.write(1, 0, rep.title, f.get(bold=True, font_size=14, font_color=INK))
    ws.write(2, 0, f"{data.company_name}   |   as on {data.report_date:%d-%b-%Y}",
             f.get(font_color="#5B6B7F"))
    if rep.note:
        ws.write(3, 0, rep.note, f.get(italic=True, font_color="#5B6B7F"))

    has_totals = rep.show_totals and any(c.total for c in rep.cols)
    row = 4
    total_row = None
    if has_totals:
        total_row = row
        row += 1
    group_row = None
    if rep.header_groups:
        group_row = row
        row += 1
    header_row = row
    first_data = header_row + 1
    n = len(rep.df)
    last_data = first_data + max(n, 1) - 1

    head_fmt = f.get(bold=True, font_color="#FFFFFF", bg_color=NAVY, border=1,
                     border_color="#FFFFFF", text_wrap=True, align="center")
    for c, col in enumerate(rep.cols):
        ws.set_column(c, c, col.width)
        ws.write(header_row, c, col.header, head_fmt)
    ws.set_row(header_row, 30)

    if group_row is not None:
        banner = f.get(bold=True, font_color="#FFFFFF", bg_color=GREEN,
                       align="center", border=1, border_color="#FFFFFF")
        grey = f.get(bg_color=PAPER)
        for c in range(len(rep.cols)):
            ws.write_blank(group_row, c, None, grey)
        for text, c0, c1 in rep.header_groups:
            if c1 > c0:
                ws.merge_range(group_row, c0, group_row, c1, text, banner)
            else:
                ws.write(group_row, c0, text, banner)

    # --- body ----------------------------------------------------------
    df = rep.df
    for c, col in enumerate(rep.cols):
        fmt = f.cell(col)
        if col.key not in df.columns:
            continue
        values = df[col.key].to_numpy(dtype=object)
        for r, v in enumerate(values):
            rr = first_data + r
            if v is None or (isinstance(v, float) and math.isnan(v)) or v is pd.NaT:
                continue
            if isinstance(v, (pd.Timestamp, np.datetime64)):
                if pd.isna(v):
                    continue
                ws.write_datetime(rr, c, pd.Timestamp(v).to_pydatetime(), fmt)
            elif isinstance(v, (int, float, np.integer, np.floating)):
                ws.write_number(rr, c, float(v), fmt)
            else:
                ws.write_string(rr, c, str(v), fmt)

    # --- totals (live SUBTOTAL formulas) ---------------------------------
    if has_totals and n > 0:
        label_col = next((i for i, c in enumerate(rep.cols)
                          if c.fmt == "text"), 1)
        tot_text = f.get(bold=True, bg_color=PAPER, top=1, bottom=1)
        ws.write(total_row, label_col, "Total", tot_text)
        for c, col in enumerate(rep.cols):
            if c == label_col:
                continue
            tfmt = f.get(bold=True, bg_color=PAPER, top=1, bottom=1,
                         align="right",
                         num_format=NUM_FORMATS.get(col.fmt, "General"))
            if col.total and col.key in df.columns:
                letter = xlsxwriter.utility.xl_col_to_name(c)
                cached = float(np.nansum(df[col.key].to_numpy(float)))
                ws.write_formula(
                    total_row, c,
                    f"=SUBTOTAL(109,{letter}{first_data + 1}:{letter}{last_data + 1})",
                    tfmt, cached)
            else:
                ws.write_blank(total_row, c, None, tfmt)

    # --- conditional formats ---------------------------------------------
    if n > 0:
        for c, col in enumerate(rep.cols):
            if not col.cf or col.key not in df.columns:
                continue
            if df[col.key].isna().all():
                continue
            rng = (first_data, c, last_data, c)
            if col.cf == "bar":
                ws.conditional_format(*rng, {
                    "type": "data_bar", "bar_solid": True,
                    "bar_color": "#9CCBB8", "bar_no_border": True})
            elif col.cf == "scale":
                ws.conditional_format(*rng, {
                    "type": "3_color_scale", "min_color": "#F4B6B1",
                    "mid_color": "#FFF4CC", "max_color": "#9CCBB8"})
            elif col.cf == "neg":
                ws.conditional_format(*rng, {
                    "type": "cell", "criteria": "<", "value": 0,
                    "format": f.get(font_color=RED)})
                ws.conditional_format(*rng, {
                    "type": "cell", "criteria": ">", "value": 0,
                    "format": f.get(font_color=GREEN)})

    # --- navigation / print ------------------------------------------------
    ws.freeze_panes(first_data, rep.freeze_cols)
    if n > 0:
        ws.autofilter(header_row, 0, last_data, len(rep.cols) - 1)
    if len(rep.cols) > 14:
        ws.set_zoom(85)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(header_row)


# ---------------------------------------------------------------------------
# Executive summary sheet
# ---------------------------------------------------------------------------

def _write_summary(wb, f: _Formats, results: Results) -> None:
    data = results.data
    s = results.summary
    ws = wb.add_worksheet(SUMMARY)
    ws.set_tab_color(GREEN)
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 46)
    ws.set_column(1, 1, 18)
    ws.set_column(2, 2, 66)
    ws.set_column(3, 3, 3)
    ws.set_column(4, 12, 11)

    _nav_button(ws, f, "◀ Index", INDEX, 0, 0, 0)
    ws.write(1, 0, "Executive summary",
             f.get(bold=True, font_size=16, font_color=INK))
    ws.write(2, 0, f"{data.company_name}   |   as on {data.report_date:%d-%b-%Y}",
             f.get(font_color="#5B6B7F"))

    row = 4
    ws.write(row, 0, "Key observations", f.get(bold=True, font_size=12, font_color=GREEN))
    row += 1
    wrap = f.get(text_wrap=True, valign="top")
    for text in s.insights:
        ws.merge_range(row, 0, row, 2, text, wrap)
        ws.set_row(row, 15 * max(1, math.ceil(len(text) / 125)) + 4)
        row += 1
    row += 1

    head = f.get(bold=True, font_color="#FFFFFF", bg_color=NAVY)
    note_fmt = f.get(font_color="#5B6B7F", font_size=9)
    for group, items in kpis.KPI_GROUPS:
        ws.write(row, 0, group, head)
        ws.write(row, 1, "Value", f.get(bold=True, font_color="#FFFFFF",
                                         bg_color=NAVY, align="right"))
        ws.write(row, 2, "How it is calculated", head)
        row += 1
        for key, label, fmt, how in items:
            ws.write(row, 0, label, f.get())
            v = s.m.get(key)
            numfmt = {"usd": NUM_FORMATS["usd"], "pct": "0.0%", "pts": '+0.0;[Red]-0.0',
                      "days": '0" days"', "ratio": '0.0"x"', "int": "#,##0"}[fmt]
            vf = f.get(num_format=numfmt, align="right", bold=True)
            if v is None or (isinstance(v, float) and math.isnan(v)):
                ws.write(row, 1, "n/a", f.get(align="right", font_color="#7C8DA5"))
            else:
                ws.write_number(row, 1, float(v), vf)
            ws.write(row, 2, how, note_fmt)
            row += 1
        row += 1

    # --- chart data (visible, so the charts are auditable) ------------------
    row += 1
    ws.write(row, 0, "Chart data", f.get(bold=True, font_size=12, font_color=GREEN))
    row += 2
    thead = f.get(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="center")

    # monthly table
    mo = s.monthly
    m_head = row
    # Column D is a narrow spacer, so GP % goes in column E.
    ws.write(m_head, 0, "Month", thead)
    ws.write(m_head, 1, "Net sales", thead)
    ws.write(m_head, 2, "Gross profit", thead)
    ws.write(m_head, 4, "GP %", thead)
    usd = f.get(num_format=NUM_FORMATS["usd"])
    pct = f.get(num_format="0.0%", align="right")
    for i, r in mo.iterrows():
        rr = m_head + 1 + i
        ws.write_string(rr, 0, r["month"], f.get())
        ws.write_number(rr, 1, float(r["sales"]), usd)
        ws.write_number(rr, 2, float(r["gp"]), usd)
        if not np.isnan(r["gp_pct"]):
            ws.write_number(rr, 4, float(r["gp_pct"]), pct)
    m_first, m_last = m_head + 1, m_head + len(mo)
    row = m_last + 3

    # aging table
    ag = results.reports["1"].df
    a_head = row
    ws.write(a_head, 0, "Aging bucket (days)", thead)
    ws.write(a_head, 1, "Receivable", thead)
    from .constants import AGING_BUCKETS
    for i, b in enumerate(AGING_BUCKETS):
        ws.write_string(a_head + 1 + i, 0, f"{b} days", f.get())
        ws.write_number(a_head + 1 + i, 1, float(ag[f"b{i + 1}"].sum()), usd)
    a_first, a_last = a_head + 1, a_head + len(AGING_BUCKETS)
    row = a_last + 3

    # top-10 customers
    cu = results.reports["14"].df.head(10)
    t_head = row
    ws.write(t_head, 0, "Top 10 customers", thead)
    ws.write(t_head, 1, "12-month sales", thead)
    for i, r in enumerate(cu.itertuples()):
        ws.write_string(t_head + 1 + i, 0, r.customer, f.get())
        ws.write_number(t_head + 1 + i, 1, float(r.sales), usd)
    t_first, t_last = t_head + 1, t_head + len(cu)

    # --- native charts ----------------------------------------------------
    sh = f"'{SUMMARY}'"
    ch = wb.add_chart({"type": "column"})
    ch.add_series({"name": "Net sales", "categories": [SUMMARY, m_first, 0, m_last, 0],
                   "values": [SUMMARY, m_first, 1, m_last, 1],
                   "fill": {"color": GREEN}})
    ch.add_series({"name": "Gross profit", "categories": [SUMMARY, m_first, 0, m_last, 0],
                   "values": [SUMMARY, m_first, 2, m_last, 2],
                   "fill": {"color": NAVY}})
    line = wb.add_chart({"type": "line"})
    line.add_series({"name": "GP %", "categories": [SUMMARY, m_first, 0, m_last, 0],
                     "values": [SUMMARY, m_first, 4, m_last, 4],
                     "y2_axis": True, "line": {"color": AMBER, "width": 2.5},
                     "marker": {"type": "circle", "size": 5,
                                "fill": {"color": AMBER}, "border": {"color": AMBER}}})
    ch.combine(line)
    ch.set_title({"name": "Monthly net sales, gross profit and GP %",
                  "name_font": {"name": FONT, "size": 11}})
    ch.set_y_axis({"num_format": '$#,##0,,"M"', "major_gridlines": {"visible": True,
                   "line": {"color": "#E3E8EF"}}})
    line.set_y2_axis({"num_format": "0%"})
    ch.set_legend({"position": "bottom"})
    ch.set_size({"width": 720, "height": 330})
    ws.insert_chart(4, 4, ch)

    ag_ch = wb.add_chart({"type": "column"})
    ag_ch.add_series({
        "name": "Receivable", "categories": [SUMMARY, a_first, 0, a_last, 0],
        "values": [SUMMARY, a_first, 1, a_last, 1],
        "points": [{"fill": {"color": c}} for c in
                   [GREEN, "#5E9E4D", "#B5B335", AMBER, "#E0782E", RED, "#8C1D18"]]})
    ag_ch.set_title({"name": "Receivables by age", "name_font": {"name": FONT, "size": 11}})
    ag_ch.set_y_axis({"num_format": '$#,##0.0,,"M"'})
    ag_ch.set_legend({"none": True})
    ag_ch.set_size({"width": 720, "height": 300})
    ws.insert_chart(22, 4, ag_ch)

    top_ch = wb.add_chart({"type": "bar"})
    top_ch.add_series({"name": "12-month sales",
                       "categories": [SUMMARY, t_first, 0, t_last, 0],
                       "values": [SUMMARY, t_first, 1, t_last, 1],
                       "fill": {"color": GREEN}})
    top_ch.set_title({"name": "Top 10 customers, latest 12 months",
                      "name_font": {"name": FONT, "size": 11}})
    top_ch.set_y_axis({"reverse": True})
    top_ch.set_x_axis({"num_format": '$#,##0.0,,"M"'})
    top_ch.set_legend({"none": True})
    top_ch.set_size({"width": 720, "height": 340})
    ws.insert_chart(38, 4, top_ch)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)


# ---------------------------------------------------------------------------
# Index sheet
# ---------------------------------------------------------------------------

def _write_index(ws, f: _Formats, results: Results, keys: list[str]) -> None:
    data = results.data
    ws.set_tab_color(NAVY)
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 3)
    ws.set_column(1, 1, 7)
    ws.set_column(2, 2, 32)
    ws.set_column(3, 3, 84)
    ws.set_column(4, 4, 10)

    ws.write(1, 1, "FinSight", f.get(bold=True, font_size=22, font_color=NAVY))
    byline = "Finance analytics report pack"
    if config.AUTHOR_NAME:
        byline += f"   |   by {config.AUTHOR_NAME}"
    ws.write(2, 1, byline, f.get(font_size=11, font_color="#5B6B7F"))
    ws.write(3, 1, f"{data.company_name}   |   as on {data.report_date:%d-%b-%Y}",
             f.get(bold=True))
    ws.write(4, 1, "Click a sheet name to open it. Every sheet has a button back here.",
             f.get(italic=True, font_color="#5B6B7F"))

    head = f.get(bold=True, font_color="#FFFFFF", bg_color=NAVY)
    ws.write(6, 1, "Ref", head)
    ws.write(6, 2, "Sheet", head)
    ws.write(6, 3, "What it shows", head)
    ws.write(6, 4, "Rows", f.get(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="right"))

    def button(row, label, target, color=GREEN):
        fmt = f.get(bold=True, font_color="#FFFFFF", bg_color=color, border=1,
                    border_color="#FFFFFF")
        ws.write_url(row, 2, f"internal:'{target}'!A1", fmt, string=label)

    row = 7
    ws.write(row, 1, "", f.get())
    button(row, SUMMARY, SUMMARY, color=INK)
    ws.write(row, 1, "-", f.get(align="center"))
    ws.write(row, 3, "Headline KPIs, written observations and charts", f.get())
    row += 1

    for section in SECTION_ORDER:
        in_section = [k for k in keys if results.reports[k].section == section]
        if not in_section:
            continue
        color = SECTION_COLORS.get(section, NAVY)
        band = f.get(bold=True, font_color=color, bg_color=PAPER, bottom=2,
                     bottom_color=color)
        for c in range(1, 5):
            ws.write_blank(row, c, None, band)
        ws.write(row, 1, section, band)
        row += 1
        for k in in_section:
            rep = results.reports[k]
            ws.write(row, 1, k, f.get(align="center", bold=True))
            button(row, _clean_sheet_name(rep.sheet), _clean_sheet_name(rep.sheet), color)
            ws.write(row, 3, rep.desc, f.get())
            ws.write_number(row, 4, len(rep.df), f.get(num_format="#,##0", align="right"))
            row += 1
    ws.set_landscape()
    ws.fit_to_pages(1, 0)


def build_workbook(results: Results) -> bytes:
    keys = ordered_keys(results.reports)
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True,
                                   "default_date_format": "dd-mmm-yy"})
    wb.set_properties({"title": "FinSight report pack",
                       "subject": results.data.company_name,
                       "comments": "Generated by FinSight"})
    f = _Formats(wb)
    index_ws = wb.add_worksheet(INDEX)          # first tab
    _write_summary(wb, f, results)
    for k in keys:
        _write_report(wb, f, results.reports[k], results)
    _write_index(index_ws, f, results, keys)
    index_ws.activate()
    wb.close()
    return buf.getvalue()
