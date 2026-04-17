"""Persist daily KPI snapshots for day-on-day comparison (trader workflow)."""

from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
HISTORY_CSV = DATA_DIR / "daily_kpis.csv"

# Numeric KPI keys we store and diff (must match lng_analytics.load_flat output)
STORED_NUMERIC_KEYS = [
    "front_JKM ($/MMBtu)",
    "front_TTF ($/MMBtu)",
    "front_NBP ($/MMBtu)",
    "front_Henry Hub ($/MMBtu)",
    "front_JKM v TTF",
    "front_Brent ($/bbl)",
    "front_NBP (p/th)",
    "front_Cable Fwd Rate",
    "cash_Henry Hub ($/MMBtu)",
]


def parse_as_of_from_filename(path: Path) -> date | None:
    m = re.search(r"LNG_Pricing_Sheet_(\d{4}-\d{2}-\d{2})", path.name, re.I)
    if not m:
        return None
    return datetime.strptime(m.group(1), "%Y-%m-%d").date()


def _ensure_data_dir() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)


def load_history() -> pd.DataFrame:
    _ensure_data_dir()
    if not HISTORY_CSV.is_file():
        return pd.DataFrame()
    df = pd.read_csv(HISTORY_CSV)
    if "as_of_date" not in df.columns:
        return pd.DataFrame()
    df["as_of_date"] = pd.to_datetime(df["as_of_date"]).dt.date
    return df.sort_values("as_of_date").reset_index(drop=True)


def record_snapshot(as_of: date, source_file: str, kpis: dict[str, float | None]) -> None:
    """Append or replace the row for ``as_of`` with current KPI values."""
    _ensure_data_dir()
    row: dict[str, object] = {
        # Keep as a date while manipulating/sorting, to avoid mixing str/date types.
        "as_of_date": as_of,
        "source_file": source_file,
    }
    for k in STORED_NUMERIC_KEYS:
        v = kpis.get(k)
        row[k] = float(v) if v is not None and not (isinstance(v, float) and pd.isna(v)) else None
    fl = kpis.get("front_label")
    row["front_label"] = str(fl) if fl is not None else ""

    df = load_history()
    if not df.empty:
        df = df[df["as_of_date"] != as_of]
    new = pd.DataFrame([row])
    # Align columns
    if df.empty:
        out = new
    else:
        out = pd.concat([df, new], ignore_index=True)
    out = out.sort_values("as_of_date").reset_index(drop=True)
    # Persist as ISO date strings for stable CSV round-trips.
    out = out.copy()
    out["as_of_date"] = out["as_of_date"].apply(
        lambda d: d.isoformat() if isinstance(d, date) else str(d)
    )
    out.to_csv(HISTORY_CSV, index=False)


def prior_snapshot(
    as_of: date, *, allowed_dates: set[date] | None = None
) -> dict[str, float | None] | None:
    """Most recent stored snapshot strictly before ``as_of``.

    If ``allowed_dates`` is set (e.g. dates that exist in the current Folder), only those
    days are considered — avoids day-on-day vs rows synced from a different folder path.
    """
    df = load_history()
    if df.empty:
        return None
    prev = df[df["as_of_date"] < as_of]
    if allowed_dates is not None:
        prev = prev[prev["as_of_date"].isin(allowed_dates)]
    if prev.empty:
        return None
    row = prev.iloc[-1]
    out: dict[str, float | None] = {}
    for k in STORED_NUMERIC_KEYS:
        v = row.get(k)
        if pd.isna(v):
            out[k] = None
        else:
            out[k] = float(v)
    return out


def delta_numeric(cur: float | None, prev: float | None) -> float | None:
    if cur is None or prev is None:
        return None
    return float(cur - prev)
