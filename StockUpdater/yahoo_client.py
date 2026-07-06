"""Yahoo Finance client built on the free yfinance package."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import date, timedelta
import logging
import sys
import time
from typing import Any

import pandas as pd
from tqdm import tqdm
import yfinance as yf

from .cache import MarketDataCache
from .models import PriceData


@dataclass(frozen=True)
class DownloadRequest:
    yahoo_ticker: str
    start_date: date
    end_date: date


@dataclass
class DownloadResponse:
    request: DownloadRequest
    data: PriceData | None
    failure_reason: str | None = None
    retries_used: int = 0


class YahooClient:
    """Download and summarize current and historical prices from Yahoo Finance."""

    def __init__(self, retry_count: int, request_timeout: int, logger: logging.Logger) -> None:
        self.retry_count = retry_count
        self.request_timeout = request_timeout
        self.logger = logger
        self.cache = MarketDataCache()

    def fetch_many(
        self,
        requests: list[DownloadRequest],
        max_workers: int,
        show_progress: bool = True,
    ) -> dict[DownloadRequest, DownloadResponse]:
        """Fetch unique requests in parallel."""

        unique = list(dict.fromkeys(requests))
        results: dict[DownloadRequest, DownloadResponse] = {}

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {executor.submit(self.fetch_one, request): request for request in unique}
            for future in tqdm(
                as_completed(futures),
                total=len(futures),
                desc="Downloading market data",
                unit="ticker",
                disable=not show_progress or sys.stderr is None,
            ):
                request = futures[future]
                try:
                    results[request] = future.result()
                except Exception as exc:  # pragma: no cover - defensive guard
                    self.logger.exception("Unexpected download failure for %s", request.yahoo_ticker)
                    results[request] = DownloadResponse(request, None, str(exc), self.retry_count)
        return results

    def fetch_one(self, request: DownloadRequest) -> DownloadResponse:
        """Fetch one ticker/date range with retry handling."""

        cached = self.cache.get(request.yahoo_ticker, request.start_date, request.end_date)
        if cached is not None:
            return DownloadResponse(request, cached, None, 0)

        last_error = "Unknown failure"
        for attempt in range(1, self.retry_count + 1):
            try:
                data = self._download(request)
                if not data.has_any_value:
                    raise ValueError("No current or historical prices returned")
                self.cache.set(request.yahoo_ticker, request.start_date, request.end_date, data)
                return DownloadResponse(request, data, None, attempt - 1)
            except Exception as exc:  # yfinance raises varied network/data exceptions
                last_error = str(exc)
                self.logger.warning(
                    "Attempt %s/%s failed for %s: %s",
                    attempt,
                    self.retry_count,
                    request.yahoo_ticker,
                    last_error,
                )
                if attempt < self.retry_count:
                    time.sleep(min(2 * attempt, 5))

        return DownloadResponse(request, None, last_error, self.retry_count)

    def _download(self, request: DownloadRequest) -> PriceData:
        current_price = self._fetch_current_price(request.yahoo_ticker)
        historical = self._fetch_historical_range(request)
        if current_price is None:
            current_price = historical.latest_range_close
        historical.current_price = current_price
        return historical

    def _fetch_current_price(self, yahoo_ticker: str) -> float | None:
        """Return Yahoo's current/latest quote, falling back to recent close data."""

        try:
            ticker = yf.Ticker(yahoo_ticker)
            fast_info = ticker.fast_info
            for key in ("last_price", "lastPrice", "regular_market_price", "regularMarketPrice"):
                value = self._mapping_get(fast_info, key)
                if value is not None:
                    return float(value)
        except Exception as exc:
            self.logger.debug("fast_info unavailable for %s: %s", yahoo_ticker, exc)

        try:
            recent = yf.download(
                yahoo_ticker,
                period="5d",
                interval="1d",
                progress=False,
                auto_adjust=False,
                threads=False,
                timeout=self.request_timeout,
            )
            recent = self._normalize_columns(recent)
            if recent is not None and not recent.empty and "Close" in recent.columns:
                close = recent["Close"].dropna()
                if not close.empty:
                    return float(close.iloc[-1])
        except Exception as exc:
            self.logger.debug("Recent close unavailable for %s: %s", yahoo_ticker, exc)

        return None

    def _fetch_historical_range(self, request: DownloadRequest) -> PriceData:
        end_exclusive = request.end_date + timedelta(days=1)
        frame = yf.download(
            request.yahoo_ticker,
            start=request.start_date.isoformat(),
            end=end_exclusive.isoformat(),
            progress=False,
            auto_adjust=False,
            threads=False,
            timeout=self.request_timeout,
        )

        if frame is None or frame.empty:
            return PriceData()

        frame = self._normalize_columns(frame)
        required = {"Close", "Low", "High"}
        missing = required.difference(frame.columns)
        if missing:
            self.logger.warning(
                "Historical data for %s missing columns: %s",
                request.yahoo_ticker,
                ", ".join(sorted(missing)),
            )
            return PriceData()

        clean = frame.dropna(subset=["Close", "Low", "High"], how="all")
        if clean.empty:
            return PriceData()

        close = clean["Close"].dropna()
        low = clean["Low"].dropna()
        high = clean["High"].dropna()
        return PriceData(
            latest_range_close=float(close.iloc[-1]) if not close.empty else None,
            lowest_low=float(low.min()) if not low.empty else None,
            highest_high=float(high.max()) if not high.empty else None,
            rows=int(len(clean)),
        )

    @staticmethod
    def _mapping_get(source: Any, key: str) -> Any:
        if hasattr(source, "get"):
            try:
                return source.get(key)
            except Exception:
                return None
        try:
            return source[key]
        except Exception:
            return None

    @staticmethod
    def _normalize_columns(frame: pd.DataFrame | None) -> pd.DataFrame:
        if frame is None:
            return pd.DataFrame()
        if isinstance(frame.columns, pd.MultiIndex):
            frame = frame.copy()
            frame.columns = [col[0] if isinstance(col, tuple) else col for col in frame.columns]
        return frame
