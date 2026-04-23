"""Indicative FX spot (USD vs EUR, JPY) for netback context — not a trading feed."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

#import certifi

try:
    import requests
except ImportError:
    requests = None  # type: ignore


@dataclass
class FxSnapshot:
    eur_usd: float | None  # how many USD per 1 EUR
    usd_jpy: float | None  # JPY per 1 USD
    as_of: str | None  # API date string
    error: str | None = None


def fetch_frankfurter_usd_base() -> FxSnapshot:
    """
    Frankfurter returns rates as: 1 USD = X EUR, 1 USD = Y JPY.
    EUR/USD (USD per EUR) = 1 / X. USD/JPY = Y.
    """
    if requests is None:
        return FxSnapshot(None, None, None, error="requests not installed")
    url = "https://api.frankfurter.app/latest"
    params = {"from": "USD", "to": "EUR,JPY"}
    try:
        r = requests.get(url, params=params, timeout=10, verify=False)
        r.raise_for_status()
        data: dict[str, Any] = r.json()
        rates = data.get("rates") or {}
        eur_per_usd = rates.get("EUR")
        jpy_per_usd = rates.get("JPY")
        eur_usd = None
        if eur_per_usd and float(eur_per_usd) > 0:
            eur_usd = 1.0 / float(eur_per_usd)
        usd_jpy = float(jpy_per_usd) if jpy_per_usd is not None else None
        return FxSnapshot(
            eur_usd=eur_usd,
            usd_jpy=usd_jpy,
            as_of=str(data.get("date", "")),
            error=None,
        )
    except Exception as e:
        return FxSnapshot(None, None, None, error=str(e))
