"""Workbook scanning and update logic."""

from __future__ import annotations

from collections import Counter
from datetime import date, datetime
import logging
from pathlib import Path
import re
import sys
import time
from typing import Callable, Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .config import AppConfig
from .models import ColumnMap, FailureRecord, SheetAnalysis, StockRow, UpdateResult
from .ticker_parser import TickerParseError, to_yahoo_symbol
from .yahoo_client import DownloadRequest, DownloadResponse, YahooClient


_HEADER_KEYWORDS = {
    "ticker": ("ticker", "symbol"),
    "current_cmp": ("cmp as", "current cmp", "current price", "latest"),
    "lowest_price": ("lowest", "low"),
    "highest_price": ("highest", "high"),
    "start_date": ("start date",),
    "end_date": ("end date",),
}


class ExcelHandler:
    """Analyze and update the supplied Excel workbook."""

    def __init__(self, workbook_path: Path, config: AppConfig, logger: logging.Logger) -> None:
        self.workbook_path = workbook_path
        self.config = config
        self.logger = logger

    def scan(self) -> tuple[list[SheetAnalysis], list[StockRow]]:
        workbook = load_workbook(self.workbook_path, data_only=False)
        analyses: list[SheetAnalysis] = []
        rows: list[StockRow] = []

        for sheet in workbook.worksheets:
            analysis = self._analyze_sheet(sheet)
            analyses.append(analysis)
            rows.extend(self._extract_stock_rows(sheet, analysis))

        return analyses, rows

    def update(self) -> UpdateResult:
        started = time.perf_counter()
        self.logger.info("Start update for workbook: %s", self.workbook_path.name)

        analyses, rows = self.scan()
        print_summary(self.workbook_path.name, analyses, rows, logger=self.logger)

        requests = self._build_download_requests(rows)
        yahoo = YahooClient(
            retry_count=self.config.retry_count,
            request_timeout=self.config.request_timeout,
            logger=self.logger,
        )
        responses = (
            yahoo.fetch_many(
                requests,
                self.config.max_workers,
                show_progress=sys.stderr is not None,
            )
            if requests
            else {}
        )

        workbook = load_workbook(self.workbook_path, data_only=False)
        self._sync_setup_date_cells(workbook)
        failures: list[FailureRecord] = []
        successful = 0

        for row in rows:
            request = DownloadRequest(row.yahoo_ticker, row.start_date, row.end_date)
            response = responses.get(request)
            if response is None or response.data is None:
                reason = response.failure_reason if response else "No download response"
                retries = response.retries_used if response else 0
                failures.append(self._failure(row, reason, retries))
                continue

            sheet = workbook[row.sheet_name]
            wrote_any = False
            if row.current_cmp_col and response.data.current_price is not None:
                sheet.cell(row.row_number, row.current_cmp_col).value = response.data.current_price
                wrote_any = True
            if row.lowest_col and response.data.lowest_low is not None:
                sheet.cell(row.row_number, row.lowest_col).value = response.data.lowest_low
                wrote_any = True
            if row.highest_col and response.data.highest_high is not None:
                sheet.cell(row.row_number, row.highest_col).value = response.data.highest_high
                wrote_any = True

            if wrote_any:
                successful += 1
            else:
                failures.append(self._failure(row, "No writable market-data columns found", 0))

        output_path = self._output_path()
        workbook.save(output_path)
        failed_report_path = self._write_failed_report(failures)

        elapsed = time.perf_counter() - started
        self.logger.info("Finish update for workbook: %s", self.workbook_path.name)
        self.logger.info("Total stocks: %s", len(rows))
        self.logger.info("Successful updates: %s", successful)
        self.logger.info("Failures: %s", len(failures))

        return UpdateResult(
            output_path=output_path,
            failed_report_path=failed_report_path,
            total_stocks=len(rows),
            successful_updates=successful,
            failed_updates=len(failures),
            failures=failures,
            elapsed_seconds=elapsed,
            summary=analyses,
        )

    def _analyze_sheet(self, sheet: Worksheet) -> SheetAnalysis:
        header_row = self._find_header_row(sheet)
        columns = self._infer_columns(sheet, header_row)
        formula_columns: Counter[str] = Counter()
        stockhistory_cells: list[str] = []
        ticker_count = 0

        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.startswith("="):
                    formula_columns[get_column_letter(cell.column)] += 1
                    if "STOCKHISTORY" in value.upper():
                        stockhistory_cells.append(cell.coordinate)
                if self._looks_like_ticker(value):
                    ticker_count += 1

        purpose = self._describe_purpose(sheet, stockhistory_cells, ticker_count)
        if not stockhistory_cells and columns.ticker is None:
            columns = ColumnMap()
        return SheetAnalysis(
            name=sheet.title,
            max_row=sheet.max_row,
            max_column=sheet.max_column,
            header_row=header_row,
            columns=columns,
            formula_columns=dict(formula_columns),
            stockhistory_cells=stockhistory_cells,
            hidden_rows=[idx for idx, dim in sheet.row_dimensions.items() if dim.hidden],
            hidden_columns=[idx for idx, dim in sheet.column_dimensions.items() if dim.hidden],
            merged_ranges=[str(rng) for rng in sheet.merged_cells.ranges],
            ticker_count=ticker_count,
            purpose=purpose,
        )

    def _extract_stock_rows(self, sheet: Worksheet, analysis: SheetAnalysis) -> list[StockRow]:
        if analysis.header_row is None or analysis.columns.ticker is None:
            return []

        start_default, end_default = self._default_date_range(sheet.parent)
        rows: list[StockRow] = []
        for row_number in range(analysis.header_row + 1, sheet.max_row + 1):
            raw_ticker = sheet.cell(row_number, analysis.columns.ticker).value
            if not self._looks_like_ticker(raw_ticker):
                continue

            try:
                yahoo_ticker = to_yahoo_symbol(raw_ticker)
            except TickerParseError as exc:
                self.logger.warning("Skipping row %s: %s", row_number, exc)
                continue

            row_start = self._cell_date(sheet, row_number, analysis.columns.start_date) or start_default
            row_end = self._cell_date(sheet, row_number, analysis.columns.end_date) or end_default
            if row_start is None or row_end is None:
                self.logger.warning("Skipping %s row %s: date range not found", sheet.title, row_number)
                continue
            if row_start > row_end:
                row_start, row_end = row_end, row_start

            rows.append(
                StockRow(
                    sheet_name=sheet.title,
                    row_number=row_number,
                    original_ticker=str(raw_ticker).strip(),
                    yahoo_ticker=yahoo_ticker,
                    start_date=row_start,
                    end_date=row_end,
                    current_cmp_col=analysis.columns.current_cmp,
                    lowest_col=analysis.columns.lowest_price,
                    highest_col=analysis.columns.highest_price,
                )
            )
        return rows

    def _build_download_requests(self, rows: Iterable[StockRow]) -> list[DownloadRequest]:
        grouped: dict[str, tuple[date, date]] = {}
        for row in rows:
            if row.yahoo_ticker not in grouped:
                grouped[row.yahoo_ticker] = (row.start_date, row.end_date)
                continue
            start, end = grouped[row.yahoo_ticker]
            grouped[row.yahoo_ticker] = (min(start, row.start_date), max(end, row.end_date))
        return [DownloadRequest(ticker, start, end) for ticker, (start, end) in grouped.items()]

    def _find_header_row(self, sheet: Worksheet) -> int | None:
        best_row: int | None = None
        best_score = 0
        for row_number in range(1, min(sheet.max_row, 30) + 1):
            values = [str(sheet.cell(row_number, col).value or "").lower() for col in range(1, sheet.max_column + 1)]
            score = 0
            joined = " | ".join(values)
            for keywords in _HEADER_KEYWORDS.values():
                if any(keyword in joined for keyword in keywords):
                    score += 1
            if score > best_score:
                best_row = row_number
                best_score = score
        return best_row if best_score >= 2 else None

    def _infer_columns(self, sheet: Worksheet, header_row: int | None) -> ColumnMap:
        if header_row is None:
            return ColumnMap()

        found: dict[str, int | None] = {key: None for key in _HEADER_KEYWORDS}
        for col in range(1, sheet.max_column + 1):
            header = str(sheet.cell(header_row, col).value or "").strip().lower()
            if not header:
                continue
            for key, keywords in _HEADER_KEYWORDS.items():
                if found[key] is None and any(keyword in header for keyword in keywords):
                    found[key] = col

        if found["ticker"] is None:
            found["ticker"] = self._infer_ticker_column(sheet, header_row)
        self._infer_stockhistory_targets(sheet, header_row, found)

        return ColumnMap(
            ticker=found["ticker"],
            current_cmp=found["current_cmp"],
            lowest_price=found["lowest_price"],
            highest_price=found["highest_price"],
            start_date=found["start_date"],
            end_date=found["end_date"],
        )

    def _infer_ticker_column(self, sheet: Worksheet, header_row: int) -> int | None:
        counts: Counter[int] = Counter()
        for row_number in range(header_row + 1, sheet.max_row + 1):
            for col in range(1, sheet.max_column + 1):
                if self._looks_like_ticker(sheet.cell(row_number, col).value):
                    counts[col] += 1
        return counts.most_common(1)[0][0] if counts else None

    def _infer_stockhistory_targets(self, sheet: Worksheet, header_row: int, found: dict[str, int | None]) -> None:
        for row_number in range(header_row + 1, min(sheet.max_row, header_row + 50) + 1):
            for col in range(1, sheet.max_column + 1):
                value = sheet.cell(row_number, col).value
                if not (isinstance(value, str) and "STOCKHISTORY" in value.upper()):
                    continue
                upper = value.upper()
                if ",0,0,1" in upper:
                    found["current_cmp"] = col
                elif ",0,0,4" in upper:
                    found["lowest_price"] = col
                elif ",0,0,3" in upper:
                    found["highest_price"] = col

    def _default_date_range(self, workbook) -> tuple[date | None, date | None]:
        if self.config.date_setup_sheet in workbook.sheetnames:
            sheet = workbook[self.config.date_setup_sheet]
            start_date = self._coerce_date(sheet[self.config.date_setup_start_cell].value)
            end_date = self._effective_end_date(sheet[self.config.date_setup_end_cell].value)
            return start_date, end_date
        return None, None

    def _effective_end_date(self, workbook_value: object) -> date | None:
        if self.config.auto_update_end_date:
            return date.today()
        return self._coerce_date(workbook_value)

    def _sync_setup_date_cells(self, workbook) -> None:
        if not self.config.auto_update_end_date:
            return
        if self.config.date_setup_sheet not in workbook.sheetnames:
            return
        sheet = workbook[self.config.date_setup_sheet]
        sheet[self.config.date_setup_end_cell].value = date.today()

    def _cell_date(self, sheet: Worksheet, row_number: int, col: int | None) -> date | None:
        if col is None:
            return None
        return self._coerce_date(sheet.cell(row_number, col).value)

    @staticmethod
    def _coerce_date(value: object) -> date | None:
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        if isinstance(value, str):
            text = value.strip()
            for fmt in ("%Y-%m-%d", "%d/%m/%y", "%d/%m/%Y"):
                try:
                    return datetime.strptime(text, fmt).date()
                except ValueError:
                    pass
        return None

    @staticmethod
    def _looks_like_ticker(value: object) -> bool:
        if not isinstance(value, str):
            return False
        return bool(re.fullmatch(r"(XNSE|XBOM):[A-Z0-9._-]+", value.strip().upper()))

    @staticmethod
    def _describe_purpose(sheet: Worksheet, stockhistory_cells: list[str], ticker_count: int) -> str:
        title = sheet.title.lower()
        if stockhistory_cells and ticker_count:
            return "Main stock analysis table with live market data outputs."
        if title == "data setup":
            return "Configuration sheet containing STOCKHISTORY date-range notes and source URLs."
        if "divident" in title or "dividend" in title:
            return "Dividend portfolio notes / allocation sheet."
        if title.startswith("sheet") and sheet.max_row <= 40:
            return "Dividend portfolio table copy with allocation and dividend-year columns."
        return "Historical/reference notes sheet preserved without market-data updates."

    def _output_path(self) -> Path:
        folder = self.config.output_folder or self.workbook_path.parent
        folder.mkdir(parents=True, exist_ok=True)
        return folder / f"Updated_{self.workbook_path.name}"

    def _write_failed_report(self, failures: list[FailureRecord]) -> Path | None:
        report_path = (self.config.output_folder or self.workbook_path.parent) / self.config.failed_report_name
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Failed Tickers"
        headers = ["Worksheet", "Workbook row", "Original ticker", "Yahoo ticker", "Failure reason", "Retry count"]
        sheet.append(headers)
        for failure in failures:
            sheet.append([
                failure.sheet_name,
                failure.workbook_row,
                failure.original_ticker,
                failure.yahoo_ticker,
                failure.reason,
                failure.retry_count,
            ])
        workbook.save(report_path)
        return report_path

    @staticmethod
    def _failure(row: StockRow, reason: str | None, retry_count: int) -> FailureRecord:
        return FailureRecord(
            sheet_name=row.sheet_name,
            workbook_row=row.row_number,
            original_ticker=row.original_ticker,
            yahoo_ticker=row.yahoo_ticker,
            reason=reason or "Unknown failure",
            retry_count=retry_count,
        )


def print_summary(
    workbook_name: str,
    analyses: list[SheetAnalysis],
    rows: list[StockRow],
    logger: logging.Logger | None = None,
) -> None:
    """Print a readable workbook summary before updates."""

    emit = _summary_emitter(logger)
    emit("Scanning workbook...")
    emit(f"Workbook: {workbook_name}")
    emit(f"Worksheets: {len(analyses)}")
    for analysis in analyses:
        cols = analysis.columns
        emit(f"\nSheet: {analysis.name}")
        emit(f"  Purpose: {analysis.purpose}")
        emit(f"  Size: {analysis.max_row} rows x {analysis.max_column} columns")
        emit(f"  Header row: {analysis.header_row or 'not detected'}")
        emit(f"  Ticker column: {_col(cols.ticker)}")
        emit(f"  Current CMP column: {_col(cols.current_cmp)}")
        emit(f"  Lowest Price column: {_col(cols.lowest_price)}")
        emit(f"  Highest Price column: {_col(cols.highest_price)}")
        emit(f"  Date columns: start={_col(cols.start_date)}, end={_col(cols.end_date)}")
        emit(f"  Formula columns: {analysis.formula_columns or 'none'}")
        emit(f"  STOCKHISTORY cells: {len(analysis.stockhistory_cells)}")
        emit(f"  Hidden rows: {analysis.hidden_rows or 'none'}")
        emit(f"  Hidden columns: {analysis.hidden_columns or 'none'}")
        emit(f"  Merged ranges: {analysis.merged_ranges or 'none'}")
    if rows:
        start_dates = [row.start_date for row in rows]
        end_dates = [row.end_date for row in rows]
        emit(f"\nEffective market-data date range: {min(start_dates)} to {max(end_dates)}")
    emit(f"\nFound {len(rows)} stocks")


def _col(index: int | None) -> str:
    return get_column_letter(index) if index else "not detected"


def _summary_emitter(logger: logging.Logger | None) -> Callable[..., None]:
    if sys.stdout is not None:
        return print
    if logger is not None:
        return logger.info
    return lambda *_args, **_kwargs: None






