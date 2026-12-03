"""Interactive Plotly charts for every report. Each function returns a Figure,
or None when there is nothing meaningful to draw."""

from __future__ import annotations

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots

from .constants import (AGING_BUCKETS, AMBER, GREEN, RED, SLATE, TEAL,
                        US_STATE_ABBR)
from .reports import inventory as inv_mod
from .utils import GP_BAND_LABELS, month_keys, month_labels

FONT = "IBM Plex Sans, Segoe UI, Arial, sans-serif"
# Colours chosen to read on both light and dark page backgrounds. No text
# colour is set on the figures: Streamlit's own theme supplies it.
NAVY = "#4F7CAC"
COLORWAY = [GREEN, NAVY, AMBER, TEAL, RED, SLATE, "#6B8E23", "#8E5572"]
GRID = "rgba(128,128,128,0.22)"


def _style(fig: go.Figure, height: int = 360, title: str | None = None,
           legend: bool = True) -> go.Figure:
    fig.update_layout(
        title=dict(text=title, x=0.0, font=dict(size=15)) if title else None,
        height=height, margin=dict(l=10, r=10, t=48 if title else 16, b=10),
        font=dict(family=FONT, size=12),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        colorway=COLORWAY, hoverlabel=dict(font_family=FONT),
        showlegend=legend,
        legend=dict(orientation="h", y=-0.18, x=0, title=None),
    )
    fig.update_xaxes(gridcolor=GRID, zeroline=False, linecolor=GRID)
    fig.update_yaxes(gridcolor=GRID, zeroline=False, linecolor=GRID)
    return fig


def _usd_axis(fig: go.Figure, axis: str = "y") -> None:
    getattr(fig, f"update_{axis}axes")(tickprefix="$", tickformat="~s")


def _short(name: str, n: int = 30) -> str:
    return name if len(name) <= n else name[: n - 1] + "…"


# ---------------------------------------------------------------------------
# Executive summary
# ---------------------------------------------------------------------------

def monthly_trend(monthly: pd.DataFrame) -> go.Figure:
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_bar(x=monthly["month"], y=monthly["sales"], name="Net sales",
                marker_color=GREEN, hovertemplate="%{x}<br>Sales $%{y:,.0f}<extra></extra>")
    fig.add_bar(x=monthly["month"], y=monthly["gp"], name="Gross profit",
                marker_color=NAVY, hovertemplate="%{x}<br>GP $%{y:,.0f}<extra></extra>")
    fig.add_scatter(x=monthly["month"], y=monthly["gp_pct"], name="GP %",
                    mode="lines+markers", line=dict(color=AMBER, width=3),
                    hovertemplate="%{x}<br>GP %{y:.1%}<extra></extra>",
                    secondary_y=True)
    fig.update_layout(barmode="group")
    fig.update_yaxes(tickprefix="$", tickformat="~s", secondary_y=False)
    gp = monthly["gp_pct"].dropna()
    lo = max(0.0, (gp.min() if len(gp) else 0) - 0.05)
    hi = (gp.max() if len(gp) else 0.5) + 0.05
    fig.update_yaxes(tickformat=".0%", range=[lo, hi], secondary_y=True,
                     showgrid=False)
    return _style(fig, 380)


def revenue_bridge(bridge: pd.DataFrame | None) -> go.Figure | None:
    if bridge is None or bridge.empty:
        return None
    measure = ["absolute" if k == "total" and i == 0 else
               "total" if k == "total" else "relative"
               for i, k in enumerate(bridge["kind"])]
    fig = go.Figure(go.Waterfall(
        x=bridge["step"], y=bridge["value"], measure=measure,
        increasing=dict(marker=dict(color=GREEN)),
        decreasing=dict(marker=dict(color=RED)),
        totals=dict(marker=dict(color=NAVY)),
        connector=dict(line=dict(color=SLATE, width=1)),
        text=[f"${v / 1e6:,.1f}M" for v in bridge["value"]],
        textposition="outside",
        hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>"))
    _usd_axis(fig)
    fig.update_yaxes(rangemode="tozero")
    return _style(fig, 380, legend=False)


def working_capital(m: dict) -> go.Figure:
    fig = go.Figure(go.Bar(
        x=["Receivables", "Inventory (cost)"],
        y=[m["ar_total"], max(m["stock_value"], 0)],
        marker_color=[GREEN, NAVY],
        text=[f"${m['ar_total'] / 1e6:,.2f}M", f"${m['stock_value'] / 1e6:,.2f}M"],
        textposition="outside",
        hovertemplate="%{x}: $%{y:,.0f}<extra></extra>"))
    _usd_axis(fig)
    return _style(fig, 300, legend=False)


# ---------------------------------------------------------------------------
# Receivables
# ---------------------------------------------------------------------------

def aging_buckets(rep) -> go.Figure | None:
    df = rep.df
    if df.empty:
        return None
    vals = [df[f"b{i}"].sum() for i in range(1, 8)]
    total = sum(vals) or 1
    colors = [GREEN, "#5E9E4D", "#B5B335", AMBER, "#E0782E", RED, "#8C1D18"]
    fig = go.Figure(go.Bar(
        x=[f"{b} days" for b in AGING_BUCKETS], y=vals, marker_color=colors,
        text=[f"{v / total:.0%}" for v in vals], textposition="outside",
        hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>"))
    _usd_axis(fig)
    return _style(fig, 340, legend=False)


def aging_by_manager(rep) -> go.Figure | None:
    df = rep.df
    if df.empty:
        return None
    g = df.groupby("account_manager")[[f"b{i}" for i in range(1, 8)]].sum()
    g = g.loc[g.sum(axis=1).sort_values().index]
    colors = [GREEN, "#5E9E4D", "#B5B335", AMBER, "#E0782E", RED, "#8C1D18"]
    fig = go.Figure()
    for i, (col, lab) in enumerate(zip(g.columns, AGING_BUCKETS)):
        fig.add_bar(y=g.index, x=g[col], name=f"{lab} days", orientation="h",
                    marker_color=colors[i],
                    hovertemplate="%{y}<br>" + lab + " days: $%{x:,.0f}<extra></extra>")
    fig.update_layout(barmode="stack")
    _usd_axis(fig, "x")
    return _style(fig, 360)


def top_overdue(rep, n: int = 12) -> go.Figure | None:
    df = rep.df.sort_values("overdue", ascending=False).head(n).iloc[::-1]
    if df.empty:
        return None
    current = df["balance"] - df["overdue"]
    fig = go.Figure()
    fig.add_bar(y=[_short(x) for x in df["customer"]], x=df["overdue"], orientation="h",
                name="Past due", marker_color=RED,
                hovertemplate="%{y}<br>Past due $%{x:,.0f}<extra></extra>")
    fig.add_bar(y=[_short(x) for x in df["customer"]], x=current, orientation="h",
                name="Within terms", marker_color=GREEN,
                hovertemplate="%{y}<br>Within terms $%{x:,.0f}<extra></extra>")
    fig.update_layout(barmode="stack")
    _usd_axis(fig, "x")
    return _style(fig, 400)


# ---------------------------------------------------------------------------
# Customers and sales
# ---------------------------------------------------------------------------

def top_bar(df: pd.DataFrame, label: str, value: str, n: int = 10,
            color: str = GREEN, title: str | None = None) -> go.Figure | None:
    d = df.sort_values(value, ascending=False).head(n).iloc[::-1]
    if d.empty:
        return None
    fig = go.Figure(go.Bar(
        y=[_short(x) for x in d[label]], x=d[value], orientation="h",
        marker_color=color, customdata=d[label],
        hovertemplate="%{customdata}<br>$%{x:,.0f}<extra></extra>"))
    _usd_axis(fig, "x")
    return _style(fig, 380, title, legend=False)


def month_total_line(rep, rd) -> go.Figure | None:
    df = rep.df
    keys = month_keys(12)
    if df.empty or not set(keys) <= set(df.columns):
        return None
    labels = month_labels(rd, 12)
    totals = df[keys].sum().to_numpy()
    fig = go.Figure(go.Scatter(
        x=labels, y=totals, mode="lines+markers", fill="tozeroy",
        line=dict(color=GREEN, width=3), fillcolor="rgba(11,110,79,0.12)",
        hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>"))
    _usd_axis(fig)
    fig.update_yaxes(rangemode="tozero")
    return _style(fig, 320, legend=False)


def lapse_bands(rep, label_col: str = "customer", value_col: str = "total") -> go.Figure | None:
    df = rep.df
    if df.empty:
        return None
    g = df.groupby("band").agg(n=(label_col, "count"), v=(value_col, "sum"))
    order = [b for b in ["Last bought 2 months ago", "Last bought 3 months ago",
                         "Last bought 4 months ago", "Last bought 5+ months ago"]
             if b in g.index]
    g = g.loc[order]
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_bar(x=[b.replace("Last bought ", "") for b in g.index], y=g["v"],
                name="12-month sales", marker_color=NAVY,
                hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>")
    fig.add_scatter(x=[b.replace("Last bought ", "") for b in g.index], y=g["n"],
                    name="Count", mode="lines+markers+text", text=g["n"],
                    textposition="top center", line=dict(color=AMBER, width=3),
                    secondary_y=True, hovertemplate="%{x}<br>%{y} listed<extra></extra>")
    fig.update_yaxes(tickprefix="$", tickformat="~s", secondary_y=False)
    fig.update_yaxes(showgrid=False, rangemode="tozero", secondary_y=True)
    return _style(fig, 320)


def pareto(df: pd.DataFrame, label: str, title: str | None = None) -> go.Figure | None:
    if df.empty:
        return None
    x = np.arange(1, len(df) + 1)
    colors = df["abc"].map({"A": GREEN, "B": AMBER, "C": SLATE})
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_bar(x=x, y=df["sales"], marker_color=colors, name="Sales",
                customdata=np.stack([df[label], df["abc"]], axis=1),
                hovertemplate="%{customdata[0]}<br>Class %{customdata[1]}<br>$%{y:,.0f}<extra></extra>")
    fig.add_scatter(x=x, y=df["cum_share"], mode="lines", name="Cumulative %",
                    line=dict(color=AMBER, width=2.5), secondary_y=True,
                    hovertemplate="Top %{x}: %{y:.0%}<extra></extra>")
    fig.update_yaxes(tickprefix="$", tickformat="~s", secondary_y=False)
    fig.update_yaxes(tickformat=".0%", range=[0, 1.02], showgrid=False, secondary_y=True)
    fig.update_xaxes(title="Rank")
    return _style(fig, 360, title)


def gp_scatter(df: pd.DataFrame, label: str, title: str | None = None) -> go.Figure | None:
    d = df[df["sales"] > 0]
    if d.empty:
        return None
    fig = px.scatter(d, x="sales", y="gp_pct", size=d["gross_profit"].clip(lower=1),
                     color="band", hover_name=label,
                     category_orders={"band": GP_BAND_LABELS},
                     color_discrete_sequence=[RED, "#E0782E", AMBER, "#B5B335",
                                              TEAL, GREEN, NAVY],
                     size_max=34,
                     custom_data=["gross_profit"])
    fig.update_traces(hovertemplate="<b>%{hovertext}</b><br>Sales $%{x:,.0f}<br>"
                      "GP %{y:.1%}<br>GP $%{customdata[0]:,.0f}<extra></extra>")
    fig.update_xaxes(tickprefix="$", tickformat="~s", title="Net sales")
    fig.update_yaxes(tickformat=".0%", title="GP %")
    fig.add_hline(y=0, line_color=RED, line_width=1)
    return _style(fig, 400, title)


def segment_mix(data) -> go.Figure | None:
    s = data.sales
    k = (data.report_date.year * 12 + data.report_date.month) - (s["date"].dt.year * 12 + s["date"].dt.month)
    t = s[(k >= 0) & (k < 12)].groupby("segment")["net_sales"].sum().sort_values(ascending=False)
    if t.empty:
        return None
    fig = go.Figure(go.Pie(labels=t.index, values=t.values, hole=0.55,
                           marker=dict(colors=COLORWAY),
                           hovertemplate="%{label}<br>$%{value:,.0f} (%{percent})<extra></extra>"))
    return _style(fig, 340)


def growth_status(rep) -> go.Figure | None:
    df = rep.df
    if df.empty:
        return None
    g = df.groupby("status").agg(n=("customer", "count"), change=("change", "sum"))
    order = [s for s in ["New", "Growing", "Stable", "Declining", "Lost"] if s in g.index]
    g = g.loc[order]
    cmap = {"New": TEAL, "Growing": GREEN, "Stable": SLATE, "Declining": AMBER, "Lost": RED}
    fig = go.Figure(go.Bar(
        x=g.index, y=g["change"], marker_color=[cmap[s] for s in g.index],
        text=[f"{n} cust." for n in g["n"]], textposition="outside",
        hovertemplate="%{x}<br>Change $%{y:,.0f}<extra></extra>"))
    _usd_axis(fig)
    return _style(fig, 320, legend=False)


# ---------------------------------------------------------------------------
# Products and profitability
# ---------------------------------------------------------------------------

def gp_band_distribution(df: pd.DataFrame) -> go.Figure | None:
    if df.empty:
        return None
    g = df.groupby("band").agg(n=("item", "count"), gp=("gross_profit", "sum"))
    order = [b for b in GP_BAND_LABELS if b in g.index]
    g = g.loc[order]
    colors = [RED, "#E0782E", AMBER, "#B5B335", TEAL, GREEN, NAVY][: len(GP_BAND_LABELS)]
    cm = dict(zip(GP_BAND_LABELS, colors))
    fig = go.Figure(go.Bar(
        x=g.index, y=g["n"], marker_color=[cm[b] for b in g.index],
        text=g["n"], textposition="outside", customdata=g["gp"],
        hovertemplate="%{x}<br>%{y} items<br>GP $%{customdata:,.0f}<extra></extra>"))
    fig.update_yaxes(title="Number of items")
    return _style(fig, 320, legend=False)


def gp_extremes(rep_top, rep_bottom, n: int = 10) -> go.Figure | None:
    top = rep_top.df.head(n)
    bot = rep_bottom.df.head(n)
    d = pd.concat([top, bot]).drop_duplicates("item")
    if d.empty:
        return None
    d = d.sort_values("gross_profit")
    fig = go.Figure(go.Bar(
        y=[_short(x, 34) for x in d["item"]], x=d["gross_profit"], orientation="h",
        marker_color=[GREEN if v >= 0 else RED for v in d["gross_profit"]],
        customdata=np.stack([d["item"], d["gp_pct"]], axis=1),
        hovertemplate="%{customdata[0]}<br>GP $%{x:,.0f} (%{customdata[1]:.1%})<extra></extra>"))
    _usd_axis(fig, "x")
    return _style(fig, 480, legend=False)


def department_margin(rep) -> go.Figure | None:
    df = rep.df
    if df.empty:
        return None
    d = df.sort_values("total")
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_bar(x=d["department"], y=d["total"], name="12-month sales",
                marker_color=GREEN, hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>")
    fig.add_scatter(x=d["department"], y=d["gp_pct"], name="GP %", mode="markers",
                    marker=dict(color=AMBER, size=12, line=dict(color="white", width=1)),
                    secondary_y=True, hovertemplate="%{x}<br>GP %{y:.1%}<extra></extra>")
    fig.update_yaxes(tickprefix="$", tickformat="~s", secondary_y=False)
    fig.update_yaxes(tickformat=".0%", showgrid=False, secondary_y=True)
    fig.update_xaxes(tickangle=-35)
    return _style(fig, 400)


def department_monthly(rep, rd) -> go.Figure | None:
    df = rep.df
    keys = month_keys(12)
    if df.empty:
        return None
    labels = month_labels(rd, 12)
    fig = go.Figure()
    for _, row in df.iterrows():
        fig.add_bar(x=labels, y=row[keys].to_numpy(float), name=row["department"],
                    hovertemplate=row["department"] + "<br>%{x}: $%{y:,.0f}<extra></extra>")
    fig.update_layout(barmode="stack", colorway=px.colors.qualitative.Safe)
    _usd_axis(fig)
    return _style(fig, 400)


def gp_heatmap(rep, label_col: str, title: str | None = None) -> go.Figure | None:
    df = rep.df
    periods = rep.extra.get("periods", [])
    if df.empty or not periods:
        return None
    z = np.array([[row[f"p{i:02d}_gp_pct"] for i in range(len(periods))]
                  for _, row in df.iterrows()], dtype=float)
    fig = go.Figure(go.Heatmap(
        z=z, x=[p.strftime("%b-%y") for p in periods], y=df[label_col],
        colorscale=[[0, RED], [0.5, "#F6F1D9"], [1, GREEN]],
        zmid=float(np.nanmean(z)) if np.isfinite(z).any() else 0.25,
        hovertemplate="%{y}<br>%{x}: GP %{z:.1%}<extra></extra>",
        colorbar=dict(tickformat=".0%", title="GP %")))
    fig.update_yaxes(autorange="reversed")
    return _style(fig, 60 + 34 * len(df) if len(df) < 20 else 520, title, legend=False)


def gp_trend_lines(rep, label_col: str) -> go.Figure | None:
    df = rep.df
    periods = rep.extra.get("periods", [])
    if df.empty or not periods:
        return None
    x = [p.strftime("%b-%y") for p in periods]
    fig = go.Figure()
    for _, row in df.iterrows():
        fig.add_scatter(x=x, y=[row[f"p{i:02d}_gp_pct"] for i in range(len(periods))],
                        mode="lines+markers", name=row[label_col],
                        hovertemplate=row[label_col] + "<br>%{x}: %{y:.1%}<extra></extra>")
    fig.update_yaxes(tickformat=".0%", title="GP %")
    return _style(fig, 380)


# ---------------------------------------------------------------------------
# Inventory
# ---------------------------------------------------------------------------

def stock_lasts(rep) -> go.Figure | None:
    df = rep.df
    if df.empty:
        return None
    order = ["No stock", "Under 30 days", "30-60 days", "60-90 days",
             "90-120 days", "Over 120 days", "No sales in 120 days"]
    g = df.groupby("stock_for").agg(n=("item", "count"), v=("stock_value", "sum"))
    g = g.reindex([o for o in order if o in g.index])
    colors = {"No stock": SLATE, "Under 30 days": RED, "30-60 days": AMBER,
              "60-90 days": "#B5B335", "90-120 days": TEAL, "Over 120 days": NAVY,
              "No sales in 120 days": "#8C1D18"}
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_bar(x=g.index, y=g["n"], name="Items",
                marker_color=[colors[i] for i in g.index], text=g["n"],
                textposition="outside",
                hovertemplate="%{x}<br>%{y} items<extra></extra>")
    fig.add_scatter(x=g.index, y=g["v"], name="Stock value", mode="markers",
                    marker=dict(color=SLATE, size=11, symbol="diamond", line=dict(color="white", width=1)),
                    secondary_y=True, hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>")
    fig.update_yaxes(title="Items", secondary_y=False)
    fig.update_yaxes(tickprefix="$", tickformat="~s", showgrid=False, secondary_y=True)
    return _style(fig, 340)


def expiry_value(rep) -> go.Figure | None:
    df = rep.df
    if df.empty:
        return None
    pos = df[df["qty"] > 0]
    g = pos.groupby("category")["value"].sum()
    g = g.reindex([c for c in inv_mod.EXPIRY_ORDER if c in g.index])
    colors = {"Expired": "#8C1D18", "Within 30 days": RED, "31-60 days": "#E0782E",
              "61-90 days": AMBER, "91-180 days": "#B5B335", "181-270 days": TEAL,
              "Over 270 days": GREEN, "No expiry tracked": SLATE}
    fig = go.Figure(go.Bar(
        x=g.index, y=g.values, marker_color=[colors.get(i, SLATE) for i in g.index],
        hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>"))
    _usd_axis(fig)
    return _style(fig, 340, legend=False)


def cover_scatter(rep) -> go.Figure | None:
    df = rep.df
    d = df[(df["cover"].notna()) & (df["stock_value"] > 0)]
    if d.empty:
        return None
    fig = px.scatter(d, x="cover", y="stock_value", color="department",
                     hover_name="item", log_x=True, size_max=18)
    fig.update_traces(marker=dict(size=10, opacity=0.85),
                      hovertemplate="<b>%{hovertext}</b><br>Cover %{x:,.0f} days<br>"
                      "Stock $%{y:,.0f}<extra></extra>")
    fig.add_vline(x=120, line_dash="dash", line_color=RED,
                  annotation_text="120 days", annotation_position="top")
    fig.add_vline(x=30, line_dash="dash", line_color=AMBER,
                  annotation_text="30 days", annotation_position="top")
    fig.update_xaxes(title="Days of cover (log scale)")
    fig.update_yaxes(tickprefix="$", tickformat="~s", title="Stock value at cost")
    return _style(fig, 420)


def excess_by_department(rep) -> go.Figure | None:
    df = rep.df
    g = df.groupby("department")["excess_value"].sum().sort_values()
    g = g[g > 0]
    if g.empty:
        return None
    fig = go.Figure(go.Bar(y=g.index, x=g.values, orientation="h", marker_color=AMBER,
                           hovertemplate="%{y}<br>$%{x:,.0f}<extra></extra>"))
    _usd_axis(fig, "x")
    return _style(fig, 340, legend=False)


def turnover_by_department(rep) -> go.Figure | None:
    df = rep.df
    if df.empty or df["average"].isna().all():
        return None
    days = rep.extra["days"]
    g = df.groupby("department").agg(cogs=("cogs", "sum"), avg=("average", "sum"))
    g = g[g["avg"] > 0]
    g["annual"] = g["cogs"] / g["avg"] * 365 / days
    g = g.sort_values("annual")
    fig = go.Figure(go.Bar(
        y=g.index, x=g["annual"], orientation="h", marker_color=TEAL,
        text=[f"{v:.1f}x" for v in g["annual"]], textposition="outside",
        hovertemplate="%{y}<br>%{x:.1f}x a year<extra></extra>"))
    fig.update_xaxes(title="Annualised turnover (times a year)")
    return _style(fig, 380, legend=False)


# ---------------------------------------------------------------------------
# Geography
# ---------------------------------------------------------------------------

def state_map(rep) -> go.Figure | None:
    df = rep.df
    d = df[df["state"].isin(US_STATE_ABBR)].copy()
    if d.empty:
        return None
    d["abbr"] = d["state"].map(US_STATE_ABBR)
    fig = go.Figure(go.Choropleth(
        locations=d["abbr"], z=d["total"], locationmode="USA-states",
        colorscale=[[0, "#E7F1EC"], [0.5, "#5FA78B"], [1, GREEN]],
        customdata=np.stack([d["state"], d["gp_pct"], d["customers"]], axis=1),
        hovertemplate="<b>%{customdata[0]}</b><br>Sales $%{z:,.0f}<br>"
        "GP %{customdata[1]:.1%}<br>%{customdata[2]:.0f} customers<extra></extra>",
        marker_line_color="white", colorbar=dict(title="Sales", tickprefix="$",
                                                 tickformat="~s")))
    fig.update_geos(scope="usa", showlakes=False, bgcolor="rgba(0,0,0,0)")
    fig.update_layout(geo=dict(bgcolor="rgba(0,0,0,0)"))
    return _style(fig, 430, legend=False)


def city_treemap(rep) -> go.Figure | None:
    df = rep.df[rep.df["total"] > 0]
    if df.empty:
        return None
    fig = px.treemap(df, path=[px.Constant("USA"), "state", "city"], values="total",
                     color="gp_pct",
                     color_continuous_scale=[[0, RED], [0.5, "#F6F1D9"], [1, GREEN]],
                     color_continuous_midpoint=float(df["gp_pct"].mean()))
    fig.update_traces(hovertemplate="<b>%{label}</b><br>Sales $%{value:,.0f}<extra></extra>")
    fig.update_coloraxes(colorbar=dict(title="GP %", tickformat=".0%"))
    return _style(fig, 460, legend=False)


def state_bar(rep, n: int = 12) -> go.Figure | None:
    df = rep.df.head(n).iloc[::-1]
    if df.empty:
        return None
    fig = go.Figure(go.Bar(
        y=df["state"], x=df["total"], orientation="h", marker_color=GREEN,
        text=[f"{v:.0%}" for v in df["share"]], textposition="outside",
        hovertemplate="%{y}<br>$%{x:,.0f}<extra></extra>"))
    _usd_axis(fig, "x")
    return _style(fig, 400, legend=False)


# ---------------------------------------------------------------------------
# Drill-down
# ---------------------------------------------------------------------------

def entity_monthly(df: pd.DataFrame, rd, title: str | None = None) -> go.Figure | None:
    """Monthly net sales and GP% for a filtered slice of the sales table."""
    if df.empty:
        return None
    p = df.assign(_p=df["date"].dt.to_period("M")).groupby("_p").agg(
        sales=("net_sales", "sum"), gp=("gross_profit", "sum"))
    idx = pd.period_range(end=rd.to_period("M"), periods=24, freq="M")
    p = p.reindex(idx).fillna(0.0)
    p = p[p.index >= df["date"].min().to_period("M")]
    p["gp_pct"] = np.where(p["sales"] != 0, p["gp"] / p["sales"], np.nan)
    x = [q.strftime("%b-%y") for q in p.index]
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_bar(x=x, y=p["sales"], name="Net sales", marker_color=GREEN,
                hovertemplate="%{x}<br>$%{y:,.0f}<extra></extra>")
    fig.add_scatter(x=x, y=p["gp_pct"], name="GP %", mode="lines+markers",
                    line=dict(color=AMBER, width=3), secondary_y=True,
                    hovertemplate="%{x}<br>%{y:.1%}<extra></extra>")
    fig.update_yaxes(tickprefix="$", tickformat="~s", secondary_y=False)
    fig.update_yaxes(tickformat=".0%", showgrid=False, secondary_y=True)
    return _style(fig, 340, title)
