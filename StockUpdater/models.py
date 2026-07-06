"""Shared data models."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path


@dataclass(frozen=True)
class ColumnMap:
    ticker: int | None = None
    current_cmp: int | None = None
    lowest_price: int | None = None
    highest_price: int | None = None
    start_date: int | None = None
    end_date: int | None = None


@dataclass(frozen=True)
class SheetAnalysis:
    name: str
    max_row: int
    max_column: int
    header_row: int | None
    columns: ColumnMap
    formula_columns: dict[str, int]
    stockhistory_cells: list[str]
    hidden_rows: list[int]
    hidden_columns: list[str]
    merged_ranges: list[str]
    ticker_count: int
    purpose: str


@dataclass(frozen=True)
class StockRow:
    sheet_name: str
    row_number: int
    original_ticker: str
    yahoo_ticker: str
    start_date: date
    end_date: date
    current_cmp_col: int | None
    lowest_col: int | None
    highest_col: int | None


@dataclass
class PriceData:
    current_price: float | None = None
    latest_range_close: float | None = None
    lowest_low: float | None = None
    highest_high: float | None = None
    rows: int = 0

    @property
    def has_any_value(self) -> bool:
        return any(
            value is not None
            for value in (self.current_price, self.latest_range_close, self.lowest_low, self.highest_high)
        )


@dataclass
class FailureRecord:
    sheet_name: str
    workbook_row: int
    original_ticker: str
    yahoo_ticker: str
    reason: str
    retry_count: int


@dataclass
class UpdateResult:
    output_path: Path
    failed_report_path: Path | None
    total_stocks: int
    successful_updates: int
    failed_updates: int
    failures: list[FailureRecord]
    elapsed_seconds: float
    summary: list[SheetAnalysis]


