"""In-memory market data cache."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from threading import Lock

from .models import PriceData


@dataclass
class MarketDataCache:
    """Thread-safe cache keyed by ticker and requested date range."""

    _items: dict[tuple[str, date, date], PriceData] = field(default_factory=dict)
    _lock: Lock = field(default_factory=Lock)

    def get(self, ticker: str, start_date: date, end_date: date) -> PriceData | None:
        with self._lock:
            return self._items.get((ticker, start_date, end_date))

    def set(self, ticker: str, start_date: date, end_date: date, data: PriceData) -> None:
        with self._lock:
            self._items[(ticker, start_date, end_date)] = data
