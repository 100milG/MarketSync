"""Ticker conversion utilities."""

from __future__ import annotations

import re


class TickerParseError(ValueError):
    """Raised when a ticker cannot be converted to Yahoo Finance format."""


_EXCHANGE_SUFFIX = {
    "XNSE": ".NS",
    "XBOM": ".BO",
}


def to_yahoo_symbol(raw_ticker: object) -> str:
    """Convert workbook ticker text into a Yahoo Finance symbol.

    Examples:
        XNSE:TCS -> TCS.NS
        XBOM:500325 -> 500325.BO
        TCS.NS -> TCS.NS
    """

    if raw_ticker is None:
        raise TickerParseError("Ticker is blank")

    ticker = str(raw_ticker).strip().upper()
    if not ticker:
        raise TickerParseError("Ticker is blank")

    if re.fullmatch(r"[A-Z0-9._-]+\.(NS|BO)", ticker):
        return ticker

    match = re.fullmatch(r"(XNSE|XBOM):([A-Z0-9._-]+)", ticker)
    if match:
        exchange, symbol = match.groups()
        return f"{symbol}{_EXCHANGE_SUFFIX[exchange]}"

    if ":" in ticker:
        raise TickerParseError(f"Unsupported exchange prefix in {ticker!r}")

    return f"{ticker}.NS"
