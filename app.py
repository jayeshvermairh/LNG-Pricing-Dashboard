"""
LNG Pricing — single-page Streamlit dashboard.

Run from this folder:
  streamlit run app.py
"""

from __future__ import annotations

import os
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from fx_rates import fetch_frankfurter_usd_base
from lng_analytics import (
    FLAT_NUMERIC_COLS,
    SPREAD_MEASURES,
    fig_brent_cable,
    fig_front_jkm_history,
    fig_kpi_history,
    fig_gas_curves,
    fig_hh_full_strip,
    fig_jkm_ttf_curve,
    fig_nbp_pth,
    fig_spread_grouped_bars,
    fig_spread_heatmap,
    fmt_kpi,
    load_flat,
    load_spreads,
)
from snapshot_ingest import discover_snapshots, sync_kpi_history_from_folder
from snapshot_history import (
    delta_numeric,
    load_history,
    prior_snapshot,
    record_snapshot,
)

#New Part
def generate_ai_summary(kpis, prior, fx) -> str:
    jkm_today = kpis.get("front_JKM ($/MMBtu)")
    jkm_prior = prior.get("front_JKM ($/MMBtu)") if prior else None
    brent = kpis.get("front_Brent ($/bbl)")
    ttf = kpis.get("front_TTF ($/MMBtu)")
    nbp = kpis.get("front_NBP ($/MMBtu)")

    return f'''
JKM today: {jkm_today}
Prior JKM: {jkm_prior}
TTF: {ttf}
NBP: {nbp}
Brent: {brent}
EUR/USD: {fx.eur_usd}
USD/JPY: {fx.usd_jpy}
'''
###

ROOT = Path(__file__).resolve().parent
_STRETCH = {"width": "stretch"}


def default_snapshots_folder(root: Path) -> str:
    """Folder of `LNG_Pricing_Sheet_YYYY-MM-DD.xlsx` files.

    Set ``LNG_SNAPSHOTS_FOLDER`` (environment variable or ``.streamlit/secrets.toml``), or point
    it at your synced SharePoint/OneDrive folder on disk. Falls back to repo ``snapshots/``.
    The app reads files from disk, not https URLs.
    """
    env = os.environ.get("LNG_SNAPSHOTS_FOLDER", "").strip()
    if env:
        return env
    try:
        sec = st.secrets["LNG_SNAPSHOTS_FOLDER"]
        if sec:
            return str(sec).strip()
    except (FileNotFoundError, KeyError, TypeError):
        pass
    return str(root / "snapshots")


# TRMTitans → Shared Documents → LNG Prices (browser link only; see ``LNG_SNAPSHOTS_FOLDER`` for file access).
_DEFAULT_SHAREPOINT_LNG_URL = (
    "https://irhholding.sharepoint.com/:f:/r/sites/TRMTitans/"
    "Shared%20Documents/LNG%20Prices"
)


def sharepoint_lng_prices_browser_url() -> str:
    """SharePoint URL to open the LNG Prices folder in a browser (not used to read Excel files)."""
    env = os.environ.get("LNG_SHAREPOINT_FOLDER_URL", "").strip()
    if env:
        return env
    try:
        sec = st.secrets["LNG_SHAREPOINT_FOLDER_URL"]
        if sec:
            return str(sec).strip()
    except (FileNotFoundError, KeyError, TypeError):
        pass
    return _DEFAULT_SHAREPOINT_LNG_URL


_PLOTLY_CONFIG: dict = {
    "displayModeBar": True,
    "displaylogo": False,
    "modeBarButtonsToRemove": ["lasso2d", "select2d"],
    "responsive": True,
}


def _plotly(fig: object) -> None:
    st.plotly_chart(fig, config=_PLOTLY_CONFIG, **_STRETCH)


st.set_page_config(
    page_title="LNG Pricing",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
<style>
    .dash-hero {
        border: 1px solid #30363d;
        border-radius: 10px;
        padding: 1rem 1.25rem;
        background: linear-gradient(180deg, #161b22 0%, #0d1117 100%);
        margin-bottom: 0.75rem;
    }
    .dash-hero h1 {
        font-size: 1.65rem;
        font-weight: 650;
        letter-spacing: -0.02em;
        margin: 0 0 0.35rem 0;
        color: #e6edf3;
    }
    .dash-hero .sub {
        color: #9ca3af;
        font-size: 0.95rem;
        line-height: 1.45;
        margin: 0;
    }
    .dash-meta {
        text-align: right;
        font-size: 0.9rem;
        color: #c9d1d9;
    }
    .dash-meta code {
        background: #21262d;
        color: #e6edf3;
        padding: 0.1rem 0.35rem;
        border-radius: 4px;
        font-size: 0.85em;
    }
    div[data-testid="stMetricValue"] { font-variant-numeric: tabular-nums; }
    /* Sync KPI history — sole ``st.button`` (sidebar); hover needs a visible gradient vs flat default. */
    section[data-testid="stSidebar"] div[data-testid="stButton"] button {
        background-color: #21262d !important;
        background-image: none !important;
        border: 1px solid #30363d !important;
        color: #e6edf3 !important;
        transition: background 0.2s ease, border-color 0.2s ease, box-shadow 0.2s ease, color 0.15s ease;
    }
    section[data-testid="stSidebar"] div[data-testid="stButton"] button:hover,
    section[data-testid="stSidebar"] div[data-testid="stButton"] button:focus-visible {
        color: #f0f6fc !important;
        border-color: #58a6ff !important;
        background-color: #161b22 !important;
        background-image: linear-gradient(
            125deg,
            rgba(31, 111, 235, 0.42) 0%,
            rgba(35, 134, 54, 0.35) 42%,
            rgba(137, 87, 229, 0.4) 100%
        ) !important;
        box-shadow: 0 0 0 1px rgba(88, 166, 255, 0.2), 0 6px 18px rgba(0, 0, 0, 0.35);
    }
    section[data-testid="stSidebar"] div[data-testid="stButton"] button:active {
        box-shadow: 0 0 0 1px rgba(88, 166, 255, 0.15), 0 2px 8px rgba(0, 0, 0, 0.4);
    }
</style>
""",
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Data source")
    st.markdown(
        f"[Open **LNG Prices** in SharePoint (browser)]({sharepoint_lng_prices_browser_url()})"
    )

    workbook_path: Path
    as_of: date

    # Bump key when changing ``default_snapshots_folder`` so session picks up the new default.
    _snap_folder_key = "lng_snapshots_folder_v3"
    if _snap_folder_key not in st.session_state:
        st.session_state[_snap_folder_key] = default_snapshots_folder(ROOT)
    folder = Path(st.session_state[_snap_folder_key]).expanduser()

    snaps = discover_snapshots(folder)
    if not snaps:
        st.error("No snapshots found in that folder.")
        st.stop()

    # Auto-sync KPI history when new snapshots are dropped into the folder.
    auto_sync = st.toggle(
        "Auto-sync KPI history",
        value=True,
        help="Keeps `data/daily_kpis.csv` updated from the folder.",
    )
    folder_key = str(folder.resolve())
    latest_mtime = max((s.path.stat().st_mtime for s in snaps), default=0.0)
    cur_fingerprint = (folder_key, float(latest_mtime), int(len(snaps)))
    last_fingerprint = st.session_state.get("_snap_fingerprint")
    if auto_sync and last_fingerprint != cur_fingerprint:
        st.session_state["_snap_fingerprint"] = cur_fingerprint
        with st.spinner("Syncing KPI history from snapshots folder…"):
            res = sync_kpi_history_from_folder(folder)
        st.session_state["_sync_result"] = res
        # Rerun so the as-of selector includes any newly-synced history dates.
        st.rerun()

    c_sync, c_spacer = st.columns([1, 2])
    with c_sync:
        if st.button("Sync KPI history", use_container_width=True, key="sync_kpi_history"):
            res = sync_kpi_history_from_folder(folder)
            if res["errors"]:
                st.warning(f"Synced with errors on {len(res['errors'])} file(s).")
            else:
                st.success("KPI history synced.")
            st.session_state["_sync_result"] = res
            st.rerun()
    if "_sync_result" in st.session_state:
        res = st.session_state["_sync_result"]
        _sync_cap = (
            f"Found {res['found']} snapshot(s). Added {res['added']}, updated {res['updated']}, "
            f"skipped {res['skipped']}."
        )
        if res["skipped"]:
            _sync_cap += " **Skipped** = parsed KPIs already match `daily_kpis.csv` for that date (no rewrite)."
        st.caption(_sync_cap)
        if res["errors"]:
            with st.expander("Sync errors", expanded=False):
                st.code("\n".join(res["errors"]))

    # Allow selecting any as-of date available in the folder. Prefer history dates if present.
    hist = load_history()
    available_dates = sorted({s.as_of for s in snaps})
    hist_dates: list[date] = []
    if not hist.empty and "as_of_date" in hist.columns:
        hist_dates = sorted(set(hist["as_of_date"].tolist()))
    # Union, but keep most recent at top for selection.
    all_dates = sorted(set(available_dates).union(hist_dates), reverse=True)
    pick = st.selectbox("As-of date", options=all_dates, index=0)
    as_of = pick

    # Choose workbook for selected date: exact match by filename date.
    by_date = {s.as_of: s for s in snaps}
    chosen = by_date.get(as_of)
    if chosen is None:
        st.error("Selected date not present in folder snapshots.")
        st.stop()
    workbook_path = chosen.path
    st.info(f"**Active file:** `{workbook_path.name}`")

try:
    df, kpis = load_flat(workbook_path)
    sp = load_spreads(workbook_path)
except Exception as e:
    st.error(f"Could not read workbook: {e}")
    st.stop()

_folder_as_of_dates = {s.as_of for s in snaps}
prior = prior_snapshot(as_of, allowed_dates=_folder_as_of_dates)

try:
    record_snapshot(as_of, workbook_path.name, kpis)
except Exception as e:
    st.warning(f"Could not write KPI history (deltas may be limited): {e}")

hist = load_history()

flab = kpis.get("front_label") or ""

dod_caption = ""
if prior:
    _prior_dates = sorted(d for d in _folder_as_of_dates if d < as_of)
    pdate = _prior_dates[-1] if _prior_dates else None
    if pdate is not None:
        dod_caption = (
            f"Day-on-day vs prior snapshot <strong>{pdate}</strong> "
            f"(previous day in <strong>this folder</strong>)."
        )
else:
    dod_caption = (
        "No prior snapshot **in this folder** for day-on-day — add an earlier dated file "
        "to the snapshots folder, or sync more days so <code>data/daily_kpis.csv</code> has a prior row."
    )

hero_left, hero_right = st.columns([1.25, 1], gap="medium")
with hero_left:
    st.markdown(
        """
<div class="dash-hero">
<h1>LNG Pricing Dashboard</h1>
<p class="sub">Regional curves, arb structure, oil and FX context — explicit <strong>as-of</strong>, <strong>day-on-day</strong> KPIs,
and on-disk history for short trend reads.</p>
</div>
""",
        unsafe_allow_html=True,
    )
with hero_right:
    st.markdown(
        f"""
<div class="dash-hero">
<div class="dash-meta">
<strong>As of</strong> {as_of:%A %d %B %Y}<br/>
<strong>Source</strong> <code>{workbook_path.name}</code><br/>
<small style="color:#9ca3af;">{dod_caption}</small>
</div>
</div>
""",
        unsafe_allow_html=True,
    )

tab_overview, tab_curves, tab_spreads, tab_raw = st.tabs(
    ["Overview", "Curves & macro", "Spread structure", "Raw data"]
)

with tab_overview:
    fx = fetch_frankfurter_usd_base()
    st.markdown("##### Cross-checks & context")
    fx1, fx2, fx3 = st.columns([1, 1, 2])
    with fx1:
        if fx.eur_usd is not None:
            st.metric("EUR/USD (indicative)", f"{fx.eur_usd:.4f}", help="Spot-style from Frankfurter; not a dealing rate.")
        else:
            st.metric("EUR/USD (indicative)", "—", help=fx.error or "Unavailable")
    with fx2:
        if fx.usd_jpy is not None:
            st.metric("USD/JPY (indicative)", f"{fx.usd_jpy:.2f}", help="JPY per USD; for Asia cross-check vs cable.")
        else:
            st.metric("USD/JPY (indicative)", "—", help=fx.error or "Unavailable")
    with fx3:
        st.info(
            "**FX:** EUR/USD and USD/JPY sit alongside **cable** in the workbook for **netback / currency** context. "
            "Rates are indicative (ECB-based API); use your treasury marks for risk."
        )
    if fx.as_of:
        st.caption(f"FX API date: `{fx.as_of}`")

    # ================= AI SECTION START =================
    st.markdown("##### AI Insight")

    if st.button("Explain today's move"):
        with st.spinner("Analyzing market..."):
            summary = generate_ai_summary(kpis, prior, fx)
            st.write(summary)
# ================= AI SECTION END =================

    with st.expander("Why this view helps (trading & stakeholders)", expanded=False):
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown("**Commercial / trading**")
            st.markdown(
                "- **JKM vs TTF** and gas curves → **arb and routing**.\n"
                "- **M1/M2, Cal, season, quarter spreads** → **structure** (storage, roll, seasonality).\n"
                "- **Day-on-day deltas** on headline metrics → **overnight moves** without rebuilding sheets."
            )
        with c2:
            st.markdown("**Risk & analytics**")
            st.markdown(
                "- **Henry Hub** full strip → **US vs Atlantic** exposure.\n"
                "- **Brent + cable + EUR/JPY** → **oil-linked LNG** and **multi-currency** context.\n"
                "- **As-of** from filename → **reconciliation** to marks and risk."
            )
        with c3:
            st.markdown("**Management & audit**")
            st.markdown(
                "- **Single snapshot** per day → **one version of truth**.\n"
                "- **Local KPI history** → **trend** on front JKM.\n"
                "- **Raw tables** (Raw data tab) → **sign-off** vs Excel."
            )

    def _metric(label: str, display: str, kpi_key: str, **kwargs: object) -> None:
        dlt = delta_numeric(kpis.get(kpi_key), prior.get(kpi_key) if prior else None)
        if dlt is not None:
            st.metric(label, display, delta=dlt, **kwargs)
        else:
            st.metric(label, display, **kwargs)

    with st.container(border=True):
        st.markdown("##### Key levels (day-on-day where history exists)")
        m1, m2, m3, m4 = st.columns(4)
        m5, m6, m7, m8 = st.columns(4)
        with m1:
            _metric(
                "Front JKM ($/MMBtu)",
                fmt_kpi(kpis.get("front_JKM ($/MMBtu)")),
                "front_JKM ($/MMBtu)",
                help=f"First month with JKM: {flab}",
            )
        with m2:
            _metric("Front TTF ($/MMBtu)", fmt_kpi(kpis.get("front_TTF ($/MMBtu)")), "front_TTF ($/MMBtu)")
        with m3:
            _metric("Front NBP ($/MMBtu)", fmt_kpi(kpis.get("front_NBP ($/MMBtu)")), "front_NBP ($/MMBtu)")
        with m4:
            _metric("JKM − TTF ($/MMBtu)", fmt_kpi(kpis.get("front_JKM v TTF")), "front_JKM v TTF")
        with m5:
            _metric("Brent front ($/bbl)", fmt_kpi(kpis.get("front_Brent ($/bbl)"), 2), "front_Brent ($/bbl)")
        with m6:
            _metric("NBP front (p/th)", fmt_kpi(kpis.get("front_NBP (p/th)"), 2), "front_NBP (p/th)")
        with m7:
            _metric("Cable fwd (front)", fmt_kpi(kpis.get("front_Cable Fwd Rate"), 5), "front_Cable Fwd Rate")
        with m8:
            _metric("HH cash ($/MMBtu)", fmt_kpi(kpis.get("cash_Henry Hub ($/MMBtu)")), "cash_Henry Hub ($/MMBtu)")

        st.divider()
        st.markdown("##### Front history (click to plot)")
        kpi_options: dict[str, str] = {
            "Front JKM ($/MMBtu)": "front_JKM ($/MMBtu)",
            "Front TTF ($/MMBtu)": "front_TTF ($/MMBtu)",
            "Front NBP ($/MMBtu)": "front_NBP ($/MMBtu)",
            "Front Henry Hub ($/MMBtu)": "front_Henry Hub ($/MMBtu)",
            "Brent front ($/bbl)": "front_Brent ($/bbl)",
            "Cable fwd (front)": "front_Cable Fwd Rate",
        }
        pick_label = st.radio(
            "Select series",
            options=list(kpi_options.keys()),
            horizontal=True,
            label_visibility="collapsed",
        )
        pick_col = kpi_options[pick_label]
        # CSV keeps every synced day; plot only dates that exist in the selected Folder
        # so switching from e.g. local snapshots to SharePoint does not show a mixed curve.
        hist_plot = (
            hist[hist["as_of_date"].isin(_folder_as_of_dates)]
            if not hist.empty and _folder_as_of_dates
            else hist
        )
        if (
            not hist_plot.empty
            and pick_col in hist_plot.columns
            and hist_plot[pick_col].notna().sum() >= 2
        ):
            chart_df = hist_plot[["as_of_date", pick_col]].dropna()
            _plotly(fig_kpi_history(chart_df, pick_col, series_name=pick_label, title=f"{pick_label} — history"))
        else:
            st.info("Not enough history yet for that series. Add at least two days to plot a line.")

with tab_curves:
    st.caption(
        "**Curves:** regional gas benchmarks. **JKM−TTF:** Asia vs Europe. **Brent / cable:** crude and cable. "
        "**NBP p/th:** UK local unit. **HH:** US strip."
    )
    g1, g2 = st.columns(2, gap="medium")
    with g1:
        _plotly(fig_gas_curves(df))
    with g2:
        _plotly(fig_jkm_ttf_curve(df))
    g3, g4 = st.columns(2, gap="medium")
    with g3:
        _plotly(fig_brent_cable(df))
    with g4:
        _plotly(fig_nbp_pth(df))
    _plotly(fig_hh_full_strip(df))

with tab_spreads:
    st.caption(
        "**Heatmap:** month-to-month spreads. **Bars:** calendar, season, quarter — **shape** of the market."
    )
    st.markdown("##### Month-on-month spreads (full grid)")
    _plotly(fig_spread_heatmap(sp, "mm", "M1/M2-style month spreads"))
    b1, b2 = st.columns(2, gap="medium")
    with b1:
        _plotly(fig_spread_grouped_bars(sp, "cal_single", "Calendar — single year"))
    with b2:
        _plotly(fig_spread_grouped_bars(sp, "cal_pair", "Calendar — year vs year"))
    b3, b4 = st.columns(2, gap="medium")
    with b3:
        _plotly(fig_spread_grouped_bars(sp, "season_single", "Season singles (Sum / Win)"))
    with b4:
        _plotly(fig_spread_grouped_bars(sp, "season_spread", "Season vs season"))
    b5, b6 = st.columns(2, gap="medium")
    with b5:
        _plotly(fig_spread_grouped_bars(sp, "quarter_single", "Quarterly contracts"))
    with b6:
        _plotly(fig_spread_grouped_bars(sp, "quarter_spread", "Quarter vs quarter"))

with tab_raw:
    st.caption("Reconciliation-friendly extracts — same numbers as the workbook.")
    with st.expander("Cash & front row (all columns)", expanded=True):
        rows = []
        cash = df[df["RowKind"] == "Cash"]
        if not cash.empty:
            r = cash.iloc[0]
            row = {"Tenor": "Cash"}
            row.update({c: r.get(c) for c in FLAT_NUMERIC_COLS})
            rows.append(row)
        if flab:
            m = df[(df["RowKind"] == "Forward") & (df["TenorLabel"].astype(str) == str(flab))]
            if not m.empty:
                r = m.iloc[0]
                row = {"Tenor": f"Front ({flab})"}
                row.update({c: r.get(c) for c in FLAT_NUMERIC_COLS})
                rows.append(row)
        if rows:
            st.dataframe(pd.DataFrame(rows), hide_index=True, **_STRETCH)
        else:
            st.info("No cash/front row to show.")

    t1, t2 = st.tabs(["Flat Prices", "Spread Summary"])
    flat_view = df[["TenorLabel", "RowKind", "TenorDate"] + FLAT_NUMERIC_COLS].copy()
    spread_view = sp[["Spread Label", "Category"] + [c for c, _ in SPREAD_MEASURES]].copy()
    with t1:
        st.dataframe(flat_view, height=420, **_STRETCH)
    with t2:
        st.dataframe(spread_view, height=420, **_STRETCH)
