"""Discover LNG pricing workbook snapshots in a folder and batch-sync KPI history."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path

import pandas as pd

from lng_analytics import load_flat
from snapshot_history import (
    STORED_NUMERIC_KEYS,
    load_history,
    parse_as_of_from_filename,
    record_snapshot,
)


@dataclass(frozen=True)
class SnapshotInfo:
    as_of: date
    path: Path


def discover_snapshots(folder: Path) -> list[SnapshotInfo]:
    """Return snapshot workbooks named ``LNG_Pricing_Sheet_YYYY-MM-DD.xlsx`` under ``folder``."""
    folder = folder.expanduser()
    if not folder.is_dir():
        return []

    by_date: dict[date, Path] = {}
    for p in sorted(folder.glob("*.xlsx")):
        as_of = parse_as_of_from_filename(p)
        if as_of is None:
            continue
        by_date[as_of] = p

    return [SnapshotInfo(as_of=d, path=by_date[d]) for d in sorted(by_date.keys())]


def _kpis_match_history_row(kpis: dict[str, float | None], row: pd.Series) -> bool:
    for k in STORED_NUMERIC_KEYS:
        cur = kpis.get(k)
        prev = row.get(k)
        if pd.isna(prev) and cur is None:
            continue
        if pd.isna(prev) or cur is None:
            return False
        if float(prev) != float(cur):
            return False
    fl = str(kpis.get("front_label") or "")
    if str(row.get("front_label") or "") != fl:
        return False
    return True


def sync_kpi_history_from_folder(folder: Path) -> dict[str, int | list[str]]:
    """Load each snapshot in ``folder`` and merge KPI rows into ``data/daily_kpis.csv``."""
    snaps = discover_snapshots(folder)
    hist = load_history()
    errors: list[str] = []
    added = updated = skipped = 0

    for s in snaps:
        try:
            _, kpis = load_flat(s.path)
        except Exception as e:
            errors.append(f"{s.path.name}: {e}")
            continue

        existing = hist[hist["as_of_date"] == s.as_of] if not hist.empty else pd.DataFrame()
        if not existing.empty and _kpis_match_history_row(kpis, existing.iloc[0]):
            skipped += 1
            continue

        if existing.empty:
            added += 1
        else:
            updated += 1

        record_snapshot(s.as_of, s.path.name, kpis)
        hist = load_history()

    return {
        "found": len(snaps),
        "added": added,
        "updated": updated,
        "skipped": skipped,
        "errors": errors,
    }
