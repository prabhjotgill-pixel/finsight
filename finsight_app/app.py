"""
FinSight - app.py
=================
Upload a ledger workbook, press Analyze, explore interactive charts and tables,
and download the full Excel report pack.

    streamlit run app.py
"""

from __future__ import annotations

import hashlib
from types import SimpleNamespace

import numpy as np
import pandas as pd
import streamlit as st

from finsight import charts, config, kpis
from finsight.exporter import build_workbook
from finsight.loader import DataError, load_workbook_bytes
from finsight.pipeline import SECTION_ORDER, Results, ordered_keys, run_all
from finsight.sample_data import SAMPLE_FILE_NAME, sample_bytes
from finsight.spec import Report

st.set_page_config(page_title="FinSight", page_icon="📈", layout="wide",
                   initial_sidebar_state="collapsed")

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PLOT_CONFIG = {"displaylogo": False, "modeBarButtonsToRemove": ["lasso2d", "select2d"]}

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&family=Source+Serif+4:wght@600;700&display=swap');
html, body, [class*="css"], .stApp { font-family: 'IBM Plex Sans', 'Segoe UI', Arial, sans-serif; }
.block-container { padding-top: 1.2rem; padding-bottom: 3rem; max-width: 1280px; }
header[data-testid="stHeader"] { background: transparent; }

/* ---- hero ---------------------------------------------------------- */
.fs-hero { position:relative; overflow:hidden; border-radius:20px; padding:2.1rem 2.3rem 1.9rem; margin:.2rem 0 1.3rem;
  color:#fff; box-shadow:0 14px 34px rgba(15,27,45,.28);
  background: radial-gradient(900px 340px at 92% -20%, rgba(47,191,143,.55), transparent 62%),
              radial-gradient(600px 300px at -5% 120%, rgba(79,124,172,.45), transparent 60%),
              linear-gradient(135deg,#0B1626 0%,#10304A 58%,#0B6E4F 150%); }
.fs-hero::after { content:""; position:absolute; right:14px; bottom:8px; width:380px; height:150px; opacity:.55; pointer-events:none;
  background-repeat:no-repeat; background-size:contain; background-position:right bottom;
  background-image:url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 380 150'><g fill='%232FBF8F' fill-opacity='.35'><rect x='8' y='96' width='26' height='54' rx='5'/><rect x='48' y='78' width='26' height='72' rx='5'/><rect x='88' y='88' width='26' height='62' rx='5'/><rect x='128' y='62' width='26' height='88' rx='5'/><rect x='168' y='70' width='26' height='80' rx='5'/><rect x='208' y='44' width='26' height='106' rx='5'/><rect x='248' y='54' width='26' height='96' rx='5'/><rect x='288' y='30' width='26' height='120' rx='5'/><rect x='328' y='38' width='26' height='112' rx='5'/></g><polyline points='21,80 61,60 101,70 141,42 181,50 221,24 261,34 301,10 341,18' fill='none' stroke='%23E09F3E' stroke-width='3.5' stroke-linecap='round' stroke-linejoin='round'/></svg>"); }
.fs-hero-in { position:relative; z-index:1; max-width:760px; }
.fs-eyebrow { text-transform:uppercase; letter-spacing:.16em; font-size:.74rem; font-weight:600; color:#7FE0BC; margin-bottom:.5rem; }
.fs-hero-title { font-family:'Source Serif 4', Georgia, serif; font-weight:700; font-size:3.1rem; line-height:1.05;
  letter-spacing:-.02em; margin:0; color:#fff; display:flex; align-items:baseline; flex-wrap:wrap; gap:.35rem .9rem; }
.fs-hero-title .g { color:#2FBF8F; }
.fs-by { font-family:'IBM Plex Sans', sans-serif; font-size:1.02rem; font-weight:500; letter-spacing:.02em; color:#D7F5EA;
  border-left:2px solid rgba(255,255,255,.35); padding-left:.8rem; }
.fs-hero-sub { margin:.85rem 0 1rem; font-size:1.03rem; line-height:1.55; color:#D5E0EC; }
.fs-pills { display:flex; gap:.45rem; flex-wrap:wrap; }
.fs-pills span { background:rgba(255,255,255,.10); border:1px solid rgba(255,255,255,.20); color:#EAF2F9;
  border-radius:999px; padding:.22rem .8rem; font-size:.8rem; backdrop-filter:blur(2px); }

/* ---- summary strip ------------------------------------------------- */
.fs-strip { background:linear-gradient(90deg,#0F1B2D,#14304A); color:#E8EEF5; border-radius:12px; padding:.75rem 1.2rem;
  display:flex; gap:.4rem 1.7rem; flex-wrap:wrap; align-items:center; margin:.2rem 0 .9rem; font-size:.9rem;
  box-shadow:0 6px 18px rgba(15,27,45,.18); }
.fs-strip b { color:#fff; font-weight:600; }
.fs-strip .k { color:#8FB0CE; margin-right:.4rem; font-size:.8rem; text-transform:uppercase; letter-spacing:.06em; }

/* ---- cards: translucent surface so they read in light and dark ----- */
.fs-step { background:rgba(128,128,128,.09); border:1px solid rgba(128,128,128,.28); border-radius:14px;
  padding:1rem 1.15rem; height:100%; margin-bottom:.6rem; }
.fs-step .n { display:inline-flex; align-items:center; justify-content:center; width:30px; height:30px; border-radius:50%;
  background:#0B6E4F; color:#fff; font-weight:600; font-size:.95rem; }
.fs-step h4 { margin:.55rem 0 .25rem; font-size:1.02rem; color:inherit; }
.fs-step p { margin:0; color:inherit; opacity:.75; font-size:.88rem; line-height:1.45; }
.fs-feat { background:rgba(128,128,128,.07); border:1px solid rgba(128,128,128,.25); border-top:3px solid var(--accent,#1F9D75);
  border-radius:14px; padding:1rem 1.2rem; height:100%; }
.fs-feat h4 { margin:0 0 .5rem; font-family:'Source Serif 4', Georgia, serif; font-size:1.15rem; color:inherit; }
.fs-feat ul { margin:0; padding-left:1.05rem; color:inherit; opacity:.85; font-size:.9rem; line-height:1.7; }
.fs-note { color:inherit; opacity:.7; font-size:.85rem; }

.fs-kpi { background:rgba(128,128,128,.08); border:1px solid rgba(128,128,128,.26); border-top:3px solid var(--accent,#1F9D75);
  border-radius:12px; padding:.8rem 1rem .75rem; min-height:122px; }
.fs-kpi-l { font-size:.72rem; text-transform:uppercase; letter-spacing:.07em; opacity:.72; font-weight:600; min-height:1.9em; }
.fs-kpi-v { font-family:'Source Serif 4', Georgia, serif; font-weight:700; font-size:1.85rem; line-height:1.15; margin:.15rem 0 .4rem; }
.fs-chip { display:inline-block; font-size:.76rem; font-weight:600; padding:.12rem .55rem; border-radius:999px;
  background:rgba(128,128,128,.16); }
.fs-chip.up { background:rgba(31,157,117,.18); color:#1F9D75; }
.fs-chip.down { background:rgba(224,88,77,.18); color:#E0584D; }
.fs-chip.empty { visibility:hidden; }

.fs-sec { margin:1.3rem 0 .6rem; }
.fs-sec h3 { font-family:'Source Serif 4', Georgia, serif; font-size:1.4rem; margin:0; padding:0; color:inherit; }
.fs-sec p { margin:.15rem 0 0; opacity:.7; font-size:.9rem; }
.fs-card-title { font-weight:600; font-size:.98rem; margin:.1rem 0 .1rem; color:inherit; }

.fs-obs { display:flex; gap:.8rem; align-items:flex-start; background:rgba(128,128,128,.08);
  border:1px solid rgba(128,128,128,.25); border-radius:12px; padding:.7rem 1rem; margin-bottom:.5rem; font-size:.95rem; line-height:1.5; color:inherit; }
.fs-obs .no { flex:0 0 auto; width:26px; height:26px; border-radius:8px; background:#0B6E4F; color:#fff; font-weight:600;
  font-size:.82rem; display:flex; align-items:center; justify-content:center; margin-top:.05rem; }

.fs-foot { margin-top:2.4rem; border-top:1px solid rgba(128,128,128,.3); padding:1rem .2rem 0; display:flex;
  justify-content:space-between; flex-wrap:wrap; gap:.5rem 1.5rem; color:inherit; font-size:.84rem; }
.fs-foot .l b { font-family:'Source Serif 4', Georgia, serif; font-size:1.05rem; }
.fs-foot .l b span { color:#1F9D75; }
.fs-foot .r { opacity:.75; }
.fs-foot a { color:#1F9D75; text-decoration:none; font-weight:600; }

/* ---- tabs as pills -------------------------------------------------- */
div[data-baseweb="tab-list"] { gap:.4rem; flex-wrap:wrap; }
div[data-baseweb="tab-highlight"], div[data-baseweb="tab-border"] { display:none !important; }
button[data-baseweb="tab"] { height:auto; padding:.42rem 1rem; border-radius:999px; background:rgba(128,128,128,.12);
  font-weight:500; transition:background .15s; }
button[data-baseweb="tab"]:hover { background:rgba(31,157,117,.2); }
button[data-baseweb="tab"][aria-selected="true"] { background:#0B6E4F !important; }
button[data-baseweb="tab"][aria-selected="true"] p { color:#fff !important; }

/* ---- native widgets ------------------------------------------------- */
button[kind="primary"], button[data-testid="stBaseButton-primary"], button[data-testid="stBaseButton-primaryFormSubmit"] {
  background-color:#0B6E4F !important; border-color:#0B6E4F !important; color:#fff !important; border-radius:10px !important; font-weight:600; }
button[kind="primary"]:hover, button[data-testid="stBaseButton-primary"]:hover { background-color:#0A5C42 !important; border-color:#0A5C42 !important; }
button[kind="secondary"], button[data-testid="stBaseButton-secondary"] { border-radius:10px !important; }
div[data-testid="stExpander"] details { border-radius:12px; }
div[data-testid="stVerticalBlockBorderWrapper"] { border-radius:14px; }
div[data-testid="stFileUploaderDropzone"] { border-radius:12px; }
</style>
"""


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------

def plot(fig, key: str, empty: str = "Not enough data for this chart.") -> None:
    if fig is None:
        st.caption(empty)
        return
    st.plotly_chart(fig, width="stretch", key=key, config=PLOT_CONFIG)


def _column_config(rep: Report) -> tuple[dict, list[str]]:
    labels: dict[str, str] = {}
    if rep.header_groups:
        for text, c0, c1 in rep.header_groups:
            for i in range(c0, c1 + 1):
                labels[rep.cols[i].key] = f"{text} | {rep.cols[i].header}"
    cfg = {}
    for col in rep.cols:
        label = labels.get(col.key, col.header)
        if col.fmt == "usd":
            cfg[col.key] = st.column_config.NumberColumn(label, format="$%,d")
        elif col.fmt == "usd2":
            cfg[col.key] = st.column_config.NumberColumn(label, format="dollar")
        elif col.fmt == "int":
            cfg[col.key] = st.column_config.NumberColumn(label, format="%,d")
        elif col.fmt == "pct":
            cfg[col.key] = st.column_config.NumberColumn(label, format="percent")
        elif col.fmt == "ratio":
            cfg[col.key] = st.column_config.NumberColumn(label, format="%.2f")
        elif col.fmt == "date":
            cfg[col.key] = st.column_config.DateColumn(label, format="DD-MMM-YY")
        else:
            cfg[col.key] = st.column_config.TextColumn(label)
    return cfg, [c.key for c in rep.cols if c.key in rep.df.columns]


def table(rep: Report, key: str, height: int = 420, df: pd.DataFrame | None = None) -> None:
    cfg, order = _column_config(rep)
    frame = rep.df if df is None else df
    st.dataframe(frame, column_config=cfg, column_order=order, hide_index=True,
                 width="stretch", height=height, key=key)
    if rep.note:
        st.caption(rep.note)


def report_table(rep: Report, label: str | None = None, expanded: bool = False,
                 height: int = 420) -> None:
    with st.expander(label or f"Table: {rep.title}", expanded=expanded):
        table(rep, key=f"tbl_{rep.key}", height=height)


def shim(rep: Report, df: pd.DataFrame) -> SimpleNamespace:
    """A report-like object carrying a filtered DataFrame for the charts."""
    return SimpleNamespace(df=df, extra=rep.extra, key=rep.key)


ACCENTS = ["#1F9D75", "#4F7CAC", "#E09F3E", "#3AA6A0", "#8E5572"]


def _tone(delta: str | None, dcolor: str) -> tuple[str, str]:
    """(css class, arrow) for a KPI delta."""
    if not delta:
        return "empty", ""
    d = delta.strip()
    positive, negative = d.startswith("+"), d.startswith("-")
    arrow = "\u25B2 " if positive else "\u25BC " if negative else ""
    if dcolor == "off" or not (positive or negative):
        return "flat", arrow
    good = positive if dcolor == "normal" else negative
    return ("up" if good else "down"), arrow


def kpi_row(items: list[tuple[str, str, str | None, str]]) -> None:
    """items: (label, value, delta, delta_color)"""
    cols = st.columns(len(items))
    for i, (col, (label, value, delta, dcolor)) in enumerate(zip(cols, items)):
        tone, arrow = _tone(delta, dcolor)
        chip = (f"<div class='fs-chip {tone}'>{arrow}{delta}</div>" if delta
                else "<div class='fs-chip empty'>&nbsp;</div>")
        col.markdown(
            f"<div class='fs-kpi' style='--accent:{ACCENTS[i % len(ACCENTS)]}'>"
            f"<div class='fs-kpi-l'>{label}</div><div class='fs-kpi-v'>{value}</div>{chip}</div>",
            unsafe_allow_html=True)


def section(title: str, sub: str | None = None) -> None:
    extra = f"<p>{sub}</p>" if sub else ""
    st.markdown(f"<div class='fs-sec'><h3>{title}</h3>{extra}</div>", unsafe_allow_html=True)


def chart_card(title: str, fig, key: str, empty: str = "Not enough data for this chart.") -> None:
    with st.container(border=True):
        st.markdown(f"<div class='fs-card-title'>{title}</div>", unsafe_allow_html=True)
        plot(fig, key, empty)


def observations(texts) -> None:
    for i, text in enumerate(texts, 1):
        st.markdown(f"<div class='fs-obs'><div class='no'>{i}</div><div>{text}</div></div>",
                    unsafe_allow_html=True)


def fmt(m: dict, key: str, kind: str) -> str:
    return kpis.format_value(m.get(key), kind)


def delta_pct(x) -> str | None:
    return None if x is None or (isinstance(x, float) and np.isnan(x)) else f"{x:+.1%}"


# ---------------------------------------------------------------------------
# analysis
# ---------------------------------------------------------------------------

@st.cache_resource(show_spinner=False, max_entries=4)
def analyse(content: bytes) -> tuple[Results, bytes]:
    data = load_workbook_bytes(content)
    results = run_all(data)
    return results, build_workbook(results)


def run_analysis(content: bytes, source: str) -> None:
    try:
        with st.spinner("Reading the workbook and building the reports..."):
            results, xlsx = analyse(content)
    except DataError as err:
        st.session_state.pop("results", None)
        st.error("The workbook could not be analysed. Please fix the following and upload it again:")
        for p in err.problems:
            st.markdown(f"- {p}")
        return
    except Exception as exc:  # unexpected: show something useful, not a trace
        st.session_state.pop("results", None)
        st.error(f"Something unexpected went wrong while analysing the file "
                 f"({type(exc).__name__}). Check that the sheets and columns "
                 "match the sample file.")
        return
    st.session_state["results"] = results
    st.session_state["xlsx"] = xlsx
    st.session_state["source"] = source


# ---------------------------------------------------------------------------
# header and input
# ---------------------------------------------------------------------------

def header() -> None:
    st.markdown(CSS, unsafe_allow_html=True)
    by = f"<span class='fs-by'>by {config.AUTHOR_NAME}</span>" if config.AUTHOR_NAME else ""
    st.markdown(
        "<div class='fs-hero'><div class='fs-hero-in'>"
        "<div class='fs-eyebrow'>Finance analytics for FP&amp;A</div>"
        f"<div class='fs-hero-title'><span>Fin<span class='g'>Sight</span></span>{by}</div>"
        "<p class='fs-hero-sub'>Upload a ledger workbook and get receivables, margin, inventory "
        "and customer analytics in one pass, with interactive charts and a downloadable Excel "
        "report pack.</p>"
        "<div class='fs-pills'><span>Receivables and DSO</span><span>Margin and mix</span>"
        "<span>Revenue bridge</span><span>Inventory and expiry</span><span>Working capital</span>"
        "<span>Excel report pack</span></div></div></div>",
        unsafe_allow_html=True)


def input_panel(expanded: bool) -> None:
    with st.expander("Data input", expanded=expanded):
        c1, c2, c3 = st.columns(3, gap="medium")
        with c1:
            st.markdown("<div class='fs-step'><div class='n'>1</div>"
                        "<h4>Get the sample data</h4><p>A single Excel workbook for a "
                        "Walmart-style US business: customers, sales, receivables and "
                        "stock. All figures are synthetic.</p></div>",
                        unsafe_allow_html=True)
            st.download_button("Download sample data (.xlsx)", data=sample_bytes(),
                               file_name=SAMPLE_FILE_NAME, mime=XLSX_MIME,
                               key="dl_sample", width="stretch")
        with c2:
            st.markdown("<div class='fs-step'><div class='n'>2</div>"
                        "<h4>Upload it here</h4><p>Drop the workbook below. Your own "
                        "data works too if it keeps the same sheet and column names.</p></div>",
                        unsafe_allow_html=True)
            uploaded = st.file_uploader("Upload workbook", type=["xlsx"],
                                        label_visibility="collapsed", key="uploader")
        with c3:
            st.markdown("<div class='fs-step'><div class='n'>3</div>"
                        "<h4>Analyze</h4><p>Press the button to build 20+ reports, "
                        "charts and the Excel pack. It takes a few seconds.</p></div>",
                        unsafe_allow_html=True)
            go = st.button("Analyze", type="primary", disabled=uploaded is None,
                           key="analyze", width="stretch")
            quick = st.button("No file handy? Analyze the built-in sample",
                              key="analyze_sample", width="stretch")
        if go and uploaded is not None:
            run_analysis(uploaded.getvalue(), uploaded.name)
            st.rerun() if "results" in st.session_state else None
        elif quick:
            run_analysis(sample_bytes(), SAMPLE_FILE_NAME)
            st.rerun() if "results" in st.session_state else None


def landing() -> None:
    section("What you get", "Everything below is built from the one workbook you upload.")
    a, b, c = st.columns(3, gap="medium")
    cards = [
        (a, "#1F9D75", "Cash and credit", [
            "Receivables aging against credit terms", "DSO, past-due and 90+ day exposure",
            "Customers that have stopped buying", "Customer-by-customer drill-down"]),
        (b, "#4F7CAC", "Margin and mix", [
            "Gross profit by customer, item, department and manager", "Items sold below cost",
            "Pareto (ABC) concentration",
            "Revenue bridge: new, lost, growing, declining"]),
        (c, "#E09F3E", "Inventory and working capital", [
            "Stock cover, reorder levels and dead stock", "Expiry risk, turnover and DIO",
            "Receivables plus inventory tied up", "US state map and city treemap"]),
    ]
    for col, accent, title, items in cards:
        li = "".join(f"<li>{t}</li>" for t in items)
        col.markdown(f"<div class='fs-feat' style='--accent:{accent}'><h4>{title}</h4><ul>{li}</ul></div>",
                     unsafe_allow_html=True)
    st.markdown(
        "<p class='fs-note' style='margin-top:.9rem'>The sample file is generated data modelled on a "
        "Walmart-style US business. It is not real Walmart data.</p>",
        unsafe_allow_html=True)


def strip(results: Results) -> None:
    d = results.data
    st.markdown(
        f"<div class='fs-strip'><span><span class='k'>Company</span><b>{d.company_name}</b></span>"
        f"<span><span class='k'>As on</span><b>{d.report_date:%d %b %Y}</b></span>"
        f"<span><span class='k'>Sales rows</span><b>{d.stats['Sales rows']:,}</b></span>"
        f"<span><span class='k'>Customers</span><b>{d.stats['Customers']:,}</b></span>"
        f"<span><span class='k'>Items sold</span><b>{d.stats['Items sold']:,}</b></span>"
        f"<span><span class='k'>Built in</span><b>{results.seconds:.1f}s</b></span></div>",
        unsafe_allow_html=True)
    left, right = st.columns([3, 1])
    with left:
        if d.warnings:
            with st.expander(f"{len(d.warnings)} note(s) about the data"):
                for w in d.warnings:
                    st.markdown(f"- {w}")
    with right:
        st.download_button("Download Excel report pack", data=st.session_state["xlsx"],
                           file_name=f"FinSight Reports {d.report_date:%d-%m-%Y}.xlsx",
                           mime=XLSX_MIME, type="primary", key="dl_top", width="stretch")


# ---------------------------------------------------------------------------
# tabs
# ---------------------------------------------------------------------------

def tab_summary(r: Results) -> None:
    m, s = r.summary.m, r.summary
    kpi_row([
        ("Net sales, 12 months", fmt(m, "ttm_sales", "usd"), delta_pct(m["yoy_growth"]), "normal"),
        ("Gross margin", fmt(m, "ttm_gp_pct", "pct"),
         None if np.isnan(m["gp_pct_change_pts"]) else f"{m['gp_pct_change_pts']:+.1f} pts", "normal"),
        ("Receivables", fmt(m, "ar_total", "usd"),
         f"DSO {m['dso']:.0f} days", "off"),
        ("Inventory at cost", fmt(m, "stock_value", "usd"),
         f"DIO {m['dio']:.0f} days", "off"),
        ("Tied up in AR + stock", fmt(m, "wc_tied", "usd"),
         f"{m['wc_pct_sales']:.0%} of sales", "off"),
    ])
    section("Key observations", "A plain-language read of the numbers, generated from the data.")
    observations(s.insights)

    chart_card("Sales, gross profit and margin by month", charts.monthly_trend(s.monthly), "ex_trend")

    left, right = st.columns(2, gap="large")
    with left:
        chart_card("Where revenue moved year on year", charts.revenue_bridge(s.bridge), "ex_bridge",
             "A revenue bridge needs 24 months of sales history.")
    with right:
        chart_card("Receivables by age", charts.aging_buckets(r.reports["1"]), "ex_aging")

    with st.expander("All KPIs and how each is calculated"):
        for group, items in kpis.KPI_GROUPS:
            rows = [{"Metric": label, "Value": kpis.format_value(m.get(key), f),
                     "How it is calculated": how} for key, label, f, how in items]
            st.markdown(f"**{group}**")
            st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch",
                         key=f"kpi_{group}")


@st.fragment
def tab_receivables(r: Results) -> None:
    rep = r.reports["1"]
    m = r.summary.m
    kpi_row([
        ("Receivables", fmt(m, "ar_total", "usd"), None, "off"),
        ("DSO", fmt(m, "dso", "days"), f"terms avg {m['avg_terms']:.0f} days", "off"),
        ("Past due", fmt(m, "ar_overdue", "usd"), f"{m['ar_overdue_pct']:.0%} of balance", "off"),
        ("Older than 90 days", fmt(m, "ar_over90_pct", "pct"), None, "off"),
        ("Credit balances", fmt(m, "ar_credit", "usd"), None, "off"),
    ])
    managers = ["All managers"] + sorted(rep.df["account_manager"].unique())
    pick = st.selectbox("Filter by account manager", managers, key="rec_mgr")
    df = rep.df if pick == "All managers" else rep.df[rep.df["account_manager"] == pick]
    view = shim(rep, df)
    a, b = st.columns(2, gap="large")
    with a:
        chart_card("Aging profile", charts.aging_buckets(view), "rec_aging")
    with b:
        chart_card("Aging by account manager", charts.aging_by_manager(shim(rep, rep.df)), "rec_mgr_chart")
    chart_card("Largest past-due balances", charts.top_overdue(view), "rec_top")
    with st.expander("Table: Receivables aging", expanded=True):
        table(rep, "tbl_1", df=df)


def tab_customers(r: Results) -> None:
    rep = r.reports
    m = r.summary.m
    kpi_row([
        ("Customers, 12 months", fmt(m, "customers_ttm", "int"), None, "off"),
        ("Active, last 3 months", fmt(m, "active_customers", "int"), None, "off"),
        ("Top 10 share of sales", fmt(m, "top10_share", "pct"), None, "off"),
        ("Stopped buying", fmt(m, "lapsed_customers", "int"),
         f"{kpis._usd(m['lapsed_sales'])} trailing sales", "off"),
        ("New / lost", f"{fmt(m, 'new_customers', 'int')} / {fmt(m, 'lost_customers', 'int')}", None, "off"),
    ])
    t1, t2, t3, t4, t5 = st.tabs(["Overview", "Lapsed customers", "Growth bridge",
                                  "Profitability", "Monthly margin trend"])
    with t1:
        a, b = st.columns(2, gap="large")
        with a:
            chart_card("Net sales by month", charts.month_total_line(rep["2"], r.data.report_date), "cu_month")
        with b:
            chart_card("Top 10 customers", charts.top_bar(rep["2"].df, "customer", "total"), "cu_top")
        a, b = st.columns(2, gap="large")
        with a:
            chart_card("Concentration (ABC)", charts.pareto(rep["14"].df, "customer"), "cu_pareto")
        with b:
            chart_card("Sales by customer segment", charts.segment_mix(r.data), "cu_seg")
        report_table(rep["2"], "Table: Monthly sales by customer")
        report_table(rep["14"], "Table: Customer ABC")
    with t2:
        chart_card("Customers that bought in the last 12 months but have stopped", charts.lapse_bands(rep["2A"]), "cu_lapse")
        table(rep["2A"], "tbl_2A")
    with t3:
        if "16" in rep:
            chart_card("Change in sales by customer status", charts.growth_status(rep["16"]), "cu_growth")
            table(rep["16"], "tbl_16")
        else:
            st.info("The customer revenue bridge needs sales history for the 24 "
                    "months to the report date.")
    with t4:
        chart_card("Sales against margin, by customer", charts.gp_scatter(rep["6"].df, "customer"), "cu_gp")
        report_table(rep["6"], "Table: Customer profitability", expanded=True)
    with t5:
        df = rep["12"].df.head(25)
        chart_card("GP % by month, top 25 customers by fiscal-year sales", charts.gp_heatmap(shim(rep["12"], df), "customer"), "cu_heat")
        report_table(rep["12"], "Table: Monthly gross profit by customer", height=480)


def tab_products(r: Results) -> None:
    rep = r.reports
    m = r.summary.m
    kpi_row([
        ("Items sold, 12 months", fmt(m, "items_ttm", "int"), None, "off"),
        ("Items making 80% of sales", fmt(m, "class_a_items", "int"), None, "off"),
        ("Sold below cost", fmt(m, "neg_items", "int"),
         f"{kpis._usd(m['neg_gp'])} gross profit" if m["neg_items"] else None, "off"),
        ("Gross margin", fmt(m, "ttm_gp_pct", "pct"), None, "off"),
    ])
    t1, t2, t3, t4 = st.tabs(["Mix and departments", "Item margin", "Lapsing items",
                              "Monthly margin trend"])
    with t1:
        a, b = st.columns(2, gap="large")
        with a:
            chart_card("Department sales and margin", charts.department_margin(rep["10"]), "pr_dept")
        with b:
            chart_card("Department sales by month", charts.department_monthly(rep["10"], r.data.report_date), "pr_dept_m")
        a, b = st.columns(2, gap="large")
        with a:
            chart_card("Top 15 items by sales", charts.top_bar(rep["15"].df, "item", "sales", n=15), "pr_top")
        with b:
            chart_card("Item concentration (ABC)", charts.pareto(rep["15"].df, "item"), "pr_pareto")
        report_table(rep["10"], "Table: Sales by department")
        report_table(rep["3"], "Table: Monthly sales by item")
        report_table(rep["15"], "Table: Item ABC")
    with t2:
        a, b = st.columns(2, gap="large")
        with a:
            chart_card("Items by margin band", charts.gp_band_distribution(rep["7"].df), "pr_band")
        with b:
            chart_card("Best and worst 10 items by gross profit", charts.gp_extremes(rep["7A"], rep["7B"]), "pr_ext")
        chart_card("Sales against margin, by item", charts.gp_scatter(rep["7"].df, "item"), "pr_scatter")
        report_table(rep["7"], "Table: Item profitability", expanded=True)
        report_table(rep["7A"], "Table: Top 50 items by gross profit")
        report_table(rep["7B"], "Table: Bottom 50 items by gross profit")
    with t3:
        chart_card("Items that sold in the last 12 months but have stopped", charts.lapse_bands(rep["3A"], "item", "total"), "pr_lapse")
        table(rep["3A"], "tbl_3A")
    with t4:
        chart_card("GP % by department and month", charts.gp_heatmap(rep["12A"], "department"), "pr_heat")
        chart_card("GP % by account manager", charts.gp_trend_lines(rep["12B"], "account_manager"), "pr_mgr")
        report_table(rep["12A"], "Table: Monthly gross profit by department")
        report_table(rep["12B"], "Table: Monthly gross profit by account manager")
        report_table(rep["12C"], "Table: Monthly gross profit by item", height=480)


@st.fragment
def tab_inventory(r: Results) -> None:
    rep = r.reports
    m = r.summary.m
    kpi_row([
        ("Inventory at cost", fmt(m, "stock_value", "usd"), None, "off"),
        ("DIO", fmt(m, "dio", "days"), None, "off"),
        ("Turnover, annualised", fmt(m, "turnover_annual", "ratio"), None, "off"),
        ("Expired or expiring in 90 days", fmt(m, "expiry_risk_value", "usd"), None, "off"),
        ("Beyond 120 days of cover", fmt(m, "excess_value", "usd"),
         f"{m['excess_items']} items", "off"),
    ])
    t1, t2, t3 = st.tabs(["Stock cover and reorder", "Shelf life", "Turnover"])
    with t1:
        a, b = st.columns(2, gap="large")
        with a:
            chart_card("How long stock lasts", charts.stock_lasts(rep["4"]), "inv_lasts")
        with b:
            chart_card("Cost held beyond 120 days of cover", charts.excess_by_department(rep["8"]), "inv_excess")
        chart_card("Days of cover against stock value", charts.cover_scatter(rep["8"]), "inv_scatter")
        report_table(rep["8"], "Table: Stock cover", expanded=True)
        report_table(rep["4"], "Table: Reorder levels")
    with t2:
        chart_card("Stock value by time to expiry", charts.expiry_value(rep["5"]), "inv_expiry")
        cats = ["All"] + [c for c in rep["5"].df["category"].unique()]
        pick = st.selectbox("Show lots in category", cats, key="exp_cat")
        df = rep["5"].df if pick == "All" else rep["5"].df[rep["5"].df["category"] == pick]
        table(rep["5"], "tbl_5", df=df)
    with t3:
        a, b = st.columns([3, 2], gap="large")
        with a:
            chart_card("Annualised turnover by department", charts.turnover_by_department(rep["13"]), "inv_turn")
        with b:
            section("Observations")
            observations(rep["13A"].df["observation"])
        report_table(rep["13"], "Table: Inventory turnover", expanded=True)


def tab_geography(r: Results) -> None:
    rep = r.reports
    chart_card("Net sales by US state", charts.state_map(rep["9"]), "geo_map")
    a, b = st.columns([2, 3], gap="large")
    with a:
        chart_card("Top states", charts.state_bar(rep["9"]), "geo_bar")
    with b:
        chart_card("State and city (size = sales, colour = GP %)", charts.city_treemap(rep["11"]), "geo_tree")
    report_table(rep["9"], "Table: Sales by state", expanded=True)
    report_table(rep["11"], "Table: Sales by city")


@st.fragment
def tab_drilldown(r: Results) -> None:
    data = r.data
    rep = r.reports
    rd = data.report_date
    mode = st.radio("Look at", ["Customer", "Item"], horizontal=True, key="dd_mode")
    s = data.sales
    k = (rd.year * 12 + rd.month) - (s["date"].dt.year * 12 + s["date"].dt.month)
    ttm = s[(k >= 0) & (k < 12)]

    if mode == "Customer":
        names = list(rep["2"].df["customer"])
        who = st.selectbox("Customer", names, key="dd_cust")
        sub = s[s["customer"] == who]
        sub12 = ttm[ttm["customer"] == who]
        sales12 = sub12["net_sales"].sum()
        gp12 = sub12["gross_profit"].sum()
        ar = rep["1"].df[rep["1"].df["customer"] == who]
        info = data.customers[data.customers["customer"] == who].iloc[0]
        lap = rep["2A"].df[rep["2A"].df["customer"] == who]
        last = sub.loc[sub["net_sales"] > 0, "date"].max()
        kpi_row([
            ("Net sales, 12 months", kpis._usd(sales12), None, "off"),
            ("Gross margin", f"{gp12 / sales12:.1%}" if sales12 else "n/a", None, "off"),
            ("Receivable", kpis._usd(float(ar['balance'].iloc[0])) if len(ar) else "$0", None, "off"),
            ("Past due", kpis._usd(float(ar['overdue'].iloc[0])) if len(ar) else "$0", None, "off"),
            ("Last purchase", f"{last:%d %b %Y}" if pd.notna(last) else "n/a",
             lap["band"].iloc[0].replace("Last bought ", "") if len(lap) else None, "off"),
        ])
        st.caption(f"{info['segment']}  |  {info['city']}, {info['state']}  |  "
                   f"Account manager: {info['account_manager']}  |  "
                   f"Credit terms: {int(info['terms'])} days")
        chart_card("Monthly net sales and margin", charts.entity_monthly(sub, rd), "dd_c_chart")
        top = (sub12.groupby(["item", "department"])
               .agg(units=("qty", "sum"), sales=("net_sales", "sum"),
                    gross_profit=("gross_profit", "sum")).reset_index()
               .sort_values("sales", ascending=False).head(15))
        top["gp_pct"] = np.where(top["sales"] != 0, top["gross_profit"] / top["sales"], np.nan)
        st.markdown("**What they buy, latest 12 months**")
        st.dataframe(top, hide_index=True, width="stretch", key="dd_c_tbl", column_config={
            "item": "Item", "department": "Department",
            "units": st.column_config.NumberColumn("Units", format="%,d"),
            "sales": st.column_config.NumberColumn("Net sales", format="$%,d"),
            "gross_profit": st.column_config.NumberColumn("Gross profit", format="$%,d"),
            "gp_pct": st.column_config.NumberColumn("GP %", format="percent")})
    else:
        names = list(rep["15"].df["item"]) or list(s["item"].unique())
        what = st.selectbox("Item", names, key="dd_item")
        sub = s[s["item"] == what]
        sub12 = ttm[ttm["item"] == what]
        sales12 = sub12["net_sales"].sum()
        gp12 = sub12["gross_profit"].sum()
        cover = rep["8"].df[rep["8"].df["item"] == what]
        lots = data.inventory[data.inventory["item"] == what]
        kpi_row([
            ("Net sales, 12 months", kpis._usd(sales12), None, "off"),
            ("Gross margin", f"{gp12 / sales12:.1%}" if sales12 else "n/a", None, "off"),
            ("Units sold", f"{int(sub12['qty'].sum()):,}", None, "off"),
            ("Stock on hand", f"{int(lots['qty'].sum()):,}" if len(lots) else "0",
             kpis._usd(float(lots['value'].sum())) if len(lots) else None, "off"),
            ("Days of cover", f"{cover['cover'].iloc[0]:.0f}" if len(cover) and pd.notna(cover['cover'].iloc[0]) else "n/a",
             cover["status"].iloc[0] if len(cover) else None, "off"),
        ])
        chart_card("Monthly net sales and margin", charts.entity_monthly(sub, rd), "dd_i_chart")
        buyers = (sub12.groupby("customer")
                  .agg(units=("qty", "sum"), sales=("net_sales", "sum"),
                       gross_profit=("gross_profit", "sum")).reset_index()
                  .sort_values("sales", ascending=False).head(15))
        st.markdown("**Who buys it, latest 12 months**")
        st.dataframe(buyers, hide_index=True, width="stretch", key="dd_i_tbl", column_config={
            "customer": "Customer",
            "units": st.column_config.NumberColumn("Units", format="%,d"),
            "sales": st.column_config.NumberColumn("Net sales", format="$%,d"),
            "gross_profit": st.column_config.NumberColumn("Gross profit", format="$%,d")})


def tab_reports(r: Results) -> None:
    st.markdown(
        "The Excel pack holds every sheet below. The **Index** tab links to each one "
        "and every sheet has a button back to the Index. Totals are live formulas "
        "that follow any filter you set.")
    st.download_button("Download Excel report pack", data=st.session_state["xlsx"],
                       file_name=f"FinSight Reports {r.data.report_date:%d-%m-%Y}.xlsx",
                       mime=XLSX_MIME, type="primary", key="dl_reports")
    keys = ordered_keys(r.reports)
    rows = [{"Section": r.reports[k].section, "Ref": k, "Sheet": r.reports[k].sheet,
             "What it shows": r.reports[k].desc, "Rows": len(r.reports[k].df)}
            for k in keys]
    st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch", key="rep_index",
                 height=min(40 + 35 * len(rows), 900))
    section("Preview any report")
    labels = {f"{k}  {r.reports[k].sheet}": k for k in keys}
    pick = st.selectbox("Report", list(labels), key="rep_pick")
    table(r.reports[labels[pick]], f"prev_{labels[pick]}", height=460)


def footer() -> None:
    who = f" by {config.AUTHOR_NAME}" if config.AUTHOR_NAME else ""
    links = []
    if config.LINKEDIN_URL:
        links.append(f"<a href='{config.LINKEDIN_URL}' target='_blank'>LinkedIn</a>")
    if config.GITHUB_URL:
        links.append(f"<a href='{config.GITHUB_URL}' target='_blank'>Source code</a>")
    links_html = ("  |  ".join(links) + "  |  ") if links else ""
    st.markdown(
        f"<div class='fs-foot'><div class='l'><b>Fin<span>Sight</span></b>{who}</div>"
        f"<div class='r'>{links_html}Python, pandas, Plotly and Streamlit  |  "
        "Sample data is synthetic and is not real Walmart data</div></div>",
        unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def main() -> None:
    header()
    results: Results | None = st.session_state.get("results")
    input_panel(expanded=results is None)
    if results is None:
        landing()
        footer()
        return

    strip(results)
    tabs = st.tabs(["Executive summary", "Receivables", "Customers",
                    "Products and margin", "Inventory", "Geography",
                    "Drill-down", "Reports and download"])
    with tabs[0]:
        tab_summary(results)
    with tabs[1]:
        tab_receivables(results)
    with tabs[2]:
        tab_customers(results)
    with tabs[3]:
        tab_products(results)
    with tabs[4]:
        tab_inventory(results)
    with tabs[5]:
        tab_geography(results)
    with tabs[6]:
        tab_drilldown(results)
    with tabs[7]:
        tab_reports(results)
    footer()


main()
