"""Load LNG Excel snapshots and build Plotly figures (used by Streamlit app)."""

from __future__ import annotations

import re
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

ROOT = Path(__file__).resolve().parent

# Shared visual baseline — dark theme aligned with Streamlit `.streamlit/config.toml`.
_DASH_FONT = "Segoe UI, system-ui, -apple-system, BlinkMacSystemFont, sans-serif"
# Top-level axis props only (Plotly rejects e.g. minorgridcolor here).
_DASH_AXIS = dict(
    gridcolor="#30363d",
    linecolor="#484f58",
    zerolinecolor="#484f58",
    tickfont=dict(color="#9ca3af"),
)

# Plotly x-axis range buttons for KPI history (window ends at the latest as-of in the series).
_KPI_HISTORY_RANGESELECTOR = dict(
    bgcolor="#21262d",
    activecolor="#1f6feb",
    bordercolor="#30363d",
    borderwidth=1,
    font=dict(color="#e6edf3", size=11),
    buttons=[
        dict(count=1, label="1D", step="day", stepmode="backward"),
        # Plotly has no ``week`` step; seven days back from the latest point matches a 1W window.
        dict(count=7, label="1W", step="day", stepmode="backward"),
        dict(count=1, label="1M", step="month", stepmode="backward"),
        dict(count=6, label="6M", step="month", stepmode="backward"),
        dict(count=12, label="1Y", step="month", stepmode="backward"),
        dict(label="All", step="all"),
    ],
)


def _apply_kpi_history_range_controls(fig: go.Figure) -> go.Figure:
    fig.update_xaxes(
        rangeselector=_KPI_HISTORY_RANGESELECTOR,
        rangeslider=dict(visible=False),
    )
    return fig


def _apply_dashboard_theme(fig: go.Figure) -> go.Figure:
    fig.update_layout(
        template="plotly_dark",
        font=dict(family=_DASH_FONT, size=12, color="#e6edf3"),
        paper_bgcolor="#0d1117",
        plot_bgcolor="#161b22",
        title=dict(font=dict(color="#e6edf3")),
        legend=dict(font=dict(color="#e6edf3")),
    )
    fig.update_xaxes(**_DASH_AXIS)
    # Do not pass secondary_y here: it only works on figures built with make_subplots().
    # Dual-axis charts (e.g. Brent/cable) refine each y-axis after this call.
    fig.update_yaxes(**_DASH_AXIS)
    return fig


MONTHS = {
    "Jan": 1,
    "Feb": 2,
    "Mar": 3,
    "Apr": 4,
    "May": 5,
    "Jun": 6,
    "Jul": 7,
    "Aug": 8,
    "Sep": 9,
    "Oct": 10,
    "Nov": 11,
    "Dec": 12,
}

FLAT_NUMERIC_COLS = [
    "JKM ($/MMBtu)",
    "TTF ($/MMBtu)",
    "NBP ($/MMBtu)",
    "Henry Hub ($/MMBtu)",
    "JKM v TTF",
    "Brent ($/bbl)",
    "NBP (p/th)",
    "Cable Fwd Rate",
]

SPREAD_MEASURES: list[tuple[str, str]] = [
    ("JKM ($/MMBtu) Spread", "JKM"),
    ("TTF ($/MMBtu) Spread", "TTF"),
    ("NBP ($/MMBtu) Spread", "NBP"),
    ("Henry Hub ($/MMBtu) Spread", "HH"),
    ("JKM v TTF Spread", "JKM−TTF"),
]


def find_workbook() -> Path:
    paths = sorted(ROOT.glob("LNG_Pricing_Sheet_*.xlsx"), reverse=True)
    if not paths:
        raise FileNotFoundError("No LNG_Pricing_Sheet_*.xlsx in folder.")
    return paths[0]


def parse_month_tenor(label: str) -> pd.Timestamp | None:
    if not isinstance(label, str):
        return None
    if label.strip().lower() == "cash":
        return None
    m = re.match(r"^([A-Za-z]{3})'(\d{2})$", label.strip())
    if not m:
        return None
    mon_abbrev, yy = m.group(1).title()[:3], int(m.group(2))
    if mon_abbrev not in MONTHS:
        return None
    year = 2000 + yy if yy < 70 else 1900 + yy
    return pd.Timestamp(year=year, month=MONTHS[mon_abbrev], day=1)


def classify_spread_label(lab: object) -> str:
    if not isinstance(lab, str) or not lab.strip() or lab.lower() == "nan":
        return "other"
    s = lab.strip()
    if re.match(r"^[A-Za-z]{3}'\d{2}/[A-Za-z]{3}'\d{2}$", s):
        return "mm"
    if re.match(r"^Cal '\d{2} - Cal '\d{2}$", s):
        return "cal_pair"
    if re.match(r"^Cal '\d{2}$", s):
        return "cal_single"
    if re.match(r"^(Sum|Win)'\d{2} - (Sum|Win)'\d{2}$", s):
        return "season_spread"
    if re.match(r"^(Sum|Win)'\d{2}$", s):
        return "season_single"
    if re.match(r"^Q[1-4]'\d{2} - Q[1-4]'\d{2}$", s):
        return "quarter_spread"
    if re.match(r"^Q[1-4]'\d{2}$", s):
        return "quarter_single"
    return "other"


def load_flat(path: Path) -> tuple[pd.DataFrame, dict[str, float | None]]:
    df = pd.read_excel(path, sheet_name="Flat Prices")
    df = df.rename(columns={"label": "TenorLabel"})
    df["TenorDate"] = df["TenorLabel"].map(parse_month_tenor)
    df["RowKind"] = df["TenorLabel"].apply(
        lambda x: "Cash" if isinstance(x, str) and x.strip().lower() == "cash" else "Forward"
    )

    kpis: dict[str, float | None] = {}
    cash_row = df[df["RowKind"] == "Cash"]
    if not cash_row.empty:
        r = cash_row.iloc[0]
        for c in FLAT_NUMERIC_COLS:
            v = r.get(c)
            kpis[f"cash_{c}"] = float(v) if pd.notna(v) else None

    fwd = df[df["RowKind"] == "Forward"].copy()
    first_jkm = fwd["JKM ($/MMBtu)"].first_valid_index()
    if first_jkm is not None:
        r = fwd.loc[first_jkm]
        for c in FLAT_NUMERIC_COLS:
            v = r.get(c)
            kpis[f"front_{c}"] = float(v) if pd.notna(v) else None
        kpis["front_label"] = str(r["TenorLabel"])
    return df, kpis


def load_spreads(path: Path) -> pd.DataFrame:
    s = pd.read_excel(path, sheet_name="Spread Summary")
    s["Category"] = s["Spread Label"].map(classify_spread_label)
    return s


def trim_forward_for_display(df: pd.DataFrame) -> pd.DataFrame:
    hubs = ["JKM ($/MMBtu)", "TTF ($/MMBtu)", "NBP ($/MMBtu)", "Henry Hub ($/MMBtu)"]
    sub = df[(df["RowKind"] == "Forward") & df["TenorDate"].notna()].copy()
    if sub.empty:
        return sub
    last_pos = 0
    for col in hubs:
        s = sub[col]
        idx = s.last_valid_index()
        if idx is not None:
            last_pos = max(last_pos, sub.index.get_loc(idx))
    return sub.iloc[: last_pos + 1]


def empty_fig(title: str) -> go.Figure:
    fig = go.Figure()
    fig.update_layout(
        title=title,
        annotations=[
            dict(
                text="No data",
                xref="paper",
                yref="paper",
                x=0.5,
                y=0.5,
                showarrow=False,
                font=dict(color="#8b949e", size=14),
            )
        ],
        template="plotly_dark",
        height=280,
    )
    return _apply_dashboard_theme(fig)


def fig_gas_curves(df: pd.DataFrame) -> go.Figure:
    hubs = [
        ("JKM ($/MMBtu)", "#1f77b4"),
        ("TTF ($/MMBtu)", "#ff7f0e"),
        ("NBP ($/MMBtu)", "#2ca02c"),
        ("Henry Hub ($/MMBtu)", "#9467bd"),
    ]
    sub = trim_forward_for_display(df)
    fig = go.Figure()
    for col, color in hubs:
        if sub[col].notna().any():
            fig.add_trace(
                go.Scatter(
                    x=sub["TenorDate"],
                    y=sub[col],
                    name=col.replace(" ($/MMBtu)", ""),
                    mode="lines+markers",
                    line=dict(width=2, color=color),
                    marker=dict(size=4),
                    connectgaps=False,
                )
            )
    fig.update_layout(
        title="Gas forward curves ($/MMBtu)",
        xaxis_title="Delivery month",
        yaxis_title="$/MMBtu",
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=50, r=30, t=60, b=50),
        template="plotly_dark",
        height=420,
    )
    return _apply_dashboard_theme(fig)


def fig_jkm_ttf_curve(df: pd.DataFrame) -> go.Figure:
    sub = trim_forward_for_display(df)
    if not sub["JKM v TTF"].notna().any():
        return empty_fig("JKM vs TTF ($/MMBtu)")
    idx = sub["JKM v TTF"].last_valid_index()
    if idx is not None:
        sub = sub.loc[:idx]
    fig = go.Figure(
        go.Scatter(
            x=sub["TenorDate"],
            y=sub["JKM v TTF"],
            name="JKM − TTF",
            mode="lines+markers",
            line=dict(width=2, color="#d62728"),
            marker=dict(size=4),
            connectgaps=False,
        )
    )
    fig.add_hline(y=0, line_dash="dash", line_color="#6e7681")
    fig.update_layout(
        title="JKM vs TTF ($/MMBtu)",
        xaxis_title="Delivery month",
        yaxis_title="$/MMBtu",
        hovermode="x unified",
        margin=dict(l=50, r=30, t=60, b=50),
        template="plotly_dark",
        height=360,
    )
    return _apply_dashboard_theme(fig)


def fig_brent_cable(df: pd.DataFrame) -> go.Figure:
    sub = df[(df["RowKind"] == "Forward") & df["TenorDate"].notna()].copy()
    for col in ("Brent ($/bbl)", "Cable Fwd Rate"):
        s = sub[col]
        idx = s.last_valid_index()
        if idx is not None:
            sub = sub.loc[:idx]
            break
    if not sub["Brent ($/bbl)"].notna().any() and not sub["Cable Fwd Rate"].notna().any():
        return empty_fig("Brent and cable")
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    if sub["Brent ($/bbl)"].notna().any():
        fig.add_trace(
            go.Scatter(
                x=sub["TenorDate"],
                y=sub["Brent ($/bbl)"],
                name="Brent",
                line=dict(color="#8c564b", width=2),
            ),
            secondary_y=False,
        )
    if sub["Cable Fwd Rate"].notna().any():
        fig.add_trace(
            go.Scatter(
                x=sub["TenorDate"],
                y=sub["Cable Fwd Rate"],
                name="Cable Fwd",
                line=dict(color="#17becf", width=2),
            ),
            secondary_y=True,
        )
    fig.update_layout(
        title="Brent ($/bbl) and cable fwd",
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=50, r=50, t=60, b=50),
        template="plotly_dark",
        height=360,
    )
    fig = _apply_dashboard_theme(fig)
    fig.update_yaxes(title_text="$/bbl", secondary_y=False)
    fig.update_yaxes(
        title_text="Cable",
        secondary_y=True,
        showgrid=False,
        linecolor=_DASH_AXIS["linecolor"],
        zerolinecolor=_DASH_AXIS["zerolinecolor"],
        tickfont=dict(color="#9ca3af"),
    )
    return fig


def fig_nbp_pth(df: pd.DataFrame) -> go.Figure:
    sub = trim_forward_for_display(df)
    if not sub["NBP (p/th)"].notna().any():
        return empty_fig("NBP (p/th)")
    fig = go.Figure(
        go.Scatter(
            x=sub["TenorDate"],
            y=sub["NBP (p/th)"],
            name="NBP",
            mode="lines+markers",
            line=dict(width=2, color="#2ca02c"),
            marker=dict(size=4),
            connectgaps=False,
        )
    )
    fig.update_layout(
        title="NBP forward (p/th)",
        xaxis_title="Delivery month",
        yaxis_title="p/th",
        hovermode="x unified",
        margin=dict(l=50, r=30, t=60, b=50),
        template="plotly_dark",
        height=360,
    )
    return _apply_dashboard_theme(fig)


def fig_hh_full_strip(df: pd.DataFrame) -> go.Figure:
    sub = df[(df["RowKind"] == "Forward") & df["TenorDate"].notna()].copy()
    col = "Henry Hub ($/MMBtu)"
    idx = sub[col].last_valid_index()
    if idx is None:
        return empty_fig("Henry Hub full strip")
    sub = sub.loc[:idx]
    fig = go.Figure(
        go.Scatter(
            x=sub["TenorDate"],
            y=sub[col],
            name="HH",
            mode="lines+markers",
            line=dict(width=2, color="#9467bd"),
            marker=dict(size=3),
            connectgaps=False,
        )
    )
    fig.update_layout(
        title="Henry Hub ($/MMBtu) — full curve",
        xaxis_title="Delivery month",
        yaxis_title="$/MMBtu",
        hovermode="x unified",
        margin=dict(l=50, r=30, t=60, b=50),
        template="plotly_dark",
        height=360,
    )
    return _apply_dashboard_theme(fig)


def fig_spread_heatmap(sp: pd.DataFrame, category: str, title: str) -> go.Figure:
    sub = sp[sp["Category"] == category].copy()
    if sub.empty:
        return empty_fig(title)
    labels = sub["Spread Label"].astype(str).tolist()
    zmat: list[list[float | None]] = []
    for _, row in sub.iterrows():
        zmat.append([float(row[c]) if pd.notna(row[c]) else None for c, _ in SPREAD_MEASURES])
    xlabs = [s for _, s in SPREAD_MEASURES]
    fig = go.Figure(
        data=go.Heatmap(
            z=zmat,
            x=xlabs,
            y=labels,
            colorscale="RdBu",
            zmid=0,
            hoverongaps=False,
            colorbar=dict(
                title=dict(text="$/MMBtu", side="right", font=dict(color="#e6edf3")),
                tickfont=dict(color="#9ca3af"),
            ),
        )
    )
    h = min(2200, max(400, 11 * len(labels) + 120))
    fig.update_layout(
        title=title,
        xaxis_title="",
        yaxis=dict(autorange="reversed", tickfont=dict(size=9, color="#9ca3af")),
        margin=dict(l=120, r=80, t=60, b=80),
        template="plotly_dark",
        height=h,
    )
    return _apply_dashboard_theme(fig)


def fig_spread_grouped_bars(sp: pd.DataFrame, category: str, title: str) -> go.Figure:
    sub = sp[sp["Category"] == category].copy()
    if sub.empty:
        return empty_fig(title)
    fig = go.Figure()
    for col, name in SPREAD_MEASURES:
        if col in sub.columns and sub[col].notna().any():
            fig.add_trace(go.Bar(x=sub["Spread Label"], y=sub[col], name=name))
    fig.update_layout(
        title=title,
        xaxis_title="Spread label",
        yaxis_title="$/MMBtu",
        barmode="group",
        xaxis=dict(tickangle=-55, tickfont=dict(size=10)),
        legend=dict(orientation="h", yanchor="bottom", y=1.05, xanchor="right", x=1),
        margin=dict(l=50, r=30, t=80, b=160),
        template="plotly_dark",
        height=min(520, 120 + 18 * len(sub)),
    )
    return _apply_dashboard_theme(fig)


def fig_front_jkm_history(chart_df: pd.DataFrame) -> go.Figure:
    """Single-series trend for saved KPI history (matches dashboard chart styling)."""
    if chart_df.empty or len(chart_df) < 2:
        return empty_fig("Front JKM — history")
    sub = chart_df[["as_of_date", "front_JKM ($/MMBtu)"]].dropna()
    if len(sub) < 2:
        return empty_fig("Front JKM — history")
    fig = go.Figure(
        go.Scatter(
            x=sub["as_of_date"],
            y=sub["front_JKM ($/MMBtu)"],
            mode="lines+markers",
            name="Front JKM",
            line=dict(width=2.5, color="#1f77b4"),
            marker=dict(size=6),
            connectgaps=False,
        )
    )
    fig.update_layout(
        title="Front JKM — history (from saved KPIs)",
        xaxis_title="As-of date",
        yaxis_title="$/MMBtu",
        hovermode="x unified",
        height=260,
        margin=dict(l=50, r=30, t=55, b=95),
        template="plotly_dark",
        showlegend=False,
    )
    fig = _apply_dashboard_theme(fig)
    return _apply_kpi_history_range_controls(fig)


def fig_kpi_history(chart_df: pd.DataFrame, value_col: str, *, series_name: str, title: str) -> go.Figure:
    """Generic single-series trend for saved KPI history."""
    if chart_df.empty or len(chart_df) < 2:
        return empty_fig(title)
    if "as_of_date" not in chart_df.columns or value_col not in chart_df.columns:
        return empty_fig(title)
    sub = chart_df[["as_of_date", value_col]].dropna()
    if len(sub) < 2:
        return empty_fig(title)
    fig = go.Figure(
        go.Scatter(
            x=sub["as_of_date"],
            y=sub[value_col],
            mode="lines+markers",
            name=series_name,
            line=dict(width=2.5, color="#1f77b4"),
            marker=dict(size=6),
            connectgaps=False,
        )
    )
    fig.update_layout(
        title=title,
        xaxis_title="As-of date",
        yaxis_title=value_col,
        hovermode="x unified",
        height=260,
        margin=dict(l=50, r=30, t=55, b=95),
        template="plotly_dark",
        showlegend=False,
    )
    fig = _apply_dashboard_theme(fig)
    return _apply_kpi_history_range_controls(fig)


def fmt_kpi(v: float | None, nd: int = 3) -> str:
    if v is None:
        return "—"
    return f"{v:.{nd}f}"
