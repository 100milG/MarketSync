"""Helpers for adding and removing stock rows in the workbook."""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import re
import shutil

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .config import CONFIG, AppConfig
from .excel_handler import ExcelHandler
from .logger import configure_logging
from .ticker_parser import TickerParseError, to_yahoo_symbol


@dataclass(frozen=True)
class EditResult:
    workbook_path: Path
    backup_path: Path
    sheet_name: str
    row_number: int
    message: str


class WorkbookEditor:
    """Edit the stock list while preserving workbook formatting."""

    def __init__(self, workbook_path: Path, config: AppConfig = CONFIG) -> None:
        self.workbook_path = workbook_path
        self.config = config
        self.logger = configure_logging(config.log_folder, config.logging_level)

    def add_stock(
        self,
        share_name: str,
        ticker: str,
        cmp_on_suggestion: float | None = None,
        target: float | None = None,
        industry_type: str | None = None,
        remarks: str | None = None,
    ) -> EditResult:
        """Add a stock row to the main stock-analysis sheet."""

        share_name = share_name.strip()
        ticker = ticker.strip().upper()
        if not share_name:
            raise ValueError("Share name is required")
        if not ticker:
            raise ValueError("Ticker is required")
        try:
            to_yahoo_symbol(ticker)
        except TickerParseError as exc:
            raise ValueError(str(exc)) from exc

        workbook = load_workbook(self.workbook_path, data_only=False)
        sheet, header_row, ticker_col = self._main_sheet(workbook)
        if self._find_matching_row(sheet, header_row, ticker_col, ticker):
            raise ValueError(f"Ticker already exists: {ticker}")

        template_row = self._last_stock_row(sheet, header_row, ticker_col)
        if template_row is None:
            raise ValueError("Could not find a template stock row to copy")
        new_row = template_row + 1
        sheet.insert_rows(new_row)
        self._copy_row(sheet, template_row, new_row)

        headers = self._headers(sheet, header_row)
        self._set_by_header(sheet, new_row, headers, ("share name",), share_name)
        self._set_by_header(sheet, new_row, headers, ("cmp on day", "cmp on that day"), cmp_on_suggestion)
        self._set_by_header(sheet, new_row, headers, ("target",), target)
        self._set_by_header(sheet, new_row, headers, ("industry",), industry_type)
        self._set_by_header(sheet, new_row, headers, ("remarks",), remarks)
        sheet.cell(new_row, ticker_col).value = ticker

        source_col = self._find_header(headers, ("data source", "lookup"))
        if source_col:
            symbol = ticker.split(":", 1)[1] if ":" in ticker else ticker.replace(".NS", "")
            sheet.cell(new_row, source_col).value = f"https://www.nseindia.com/get-quotes/equity?symbol={symbol}"

        note_col = self._find_header(headers, ("data note",))
        if note_col:
            sheet.cell(new_row, note_col).value = "Added from Stock Updater app."

        backup_path = self._backup_workbook()
        workbook.save(self.workbook_path)
        return EditResult(
            workbook_path=self.workbook_path,
            backup_path=backup_path,
            sheet_name=sheet.title,
            row_number=new_row,
            message=f"Added {share_name} ({ticker}) to row {new_row}.",
        )

    def remove_stock(self, query: str) -> EditResult:
        """Remove the first stock row matching ticker or share-name text."""

        query = query.strip()
        if not query:
            raise ValueError("Enter a ticker or share name to remove")

        workbook = load_workbook(self.workbook_path, data_only=False)
        sheet, header_row, ticker_col = self._main_sheet(workbook)
        row_number = self._find_matching_row(sheet, header_row, ticker_col, query)
        if row_number is None:
            raise ValueError(f"No matching stock found for: {query}")

        share_name = sheet.cell(row_number, self._share_name_col(sheet, header_row) or 3).value
        ticker = sheet.cell(row_number, ticker_col).value
        backup_path = self._backup_workbook()
        sheet.delete_rows(row_number)
        workbook.save(self.workbook_path)
        return EditResult(
            workbook_path=self.workbook_path,
            backup_path=backup_path,
            sheet_name=sheet.title,
            row_number=row_number,
            message=f"Removed row {row_number}: {share_name or ''} {ticker or ''}".strip(),
        )

    def _main_sheet(self, workbook) -> tuple[Worksheet, int, int]:
        handler = ExcelHandler(self.workbook_path, self.config, self.logger)
        analyses, _ = handler.scan()
        for analysis in analyses:
            if analysis.columns.ticker and analysis.header_row:
                return workbook[analysis.name], analysis.header_row, analysis.columns.ticker
        raise ValueError("Could not detect the main stock sheet")

    def _backup_workbook(self) -> Path:
        backup_dir = self.workbook_path.parent / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = backup_dir / f"{self.workbook_path.stem}_{stamp}{self.workbook_path.suffix}"
        shutil.copy2(self.workbook_path, backup_path)
        return backup_path

    @staticmethod
    def _headers(sheet: Worksheet, header_row: int) -> dict[str, int]:
        headers: dict[str, int] = {}
        for col in range(1, sheet.max_column + 1):
            value = sheet.cell(header_row, col).value
            if value is not None:
                headers[str(value).strip().lower()] = col
        return headers

    @staticmethod
    def _find_header(headers: dict[str, int], needles: tuple[str, ...]) -> int | None:
        for header, col in headers.items():
            if any(needle in header for needle in needles):
                return col
        return None

    def _set_by_header(
        self,
        sheet: Worksheet,
        row: int,
        headers: dict[str, int],
        needles: tuple[str, ...],
        value: object,
    ) -> None:
        col = self._find_header(headers, needles)
        if col and value not in (None, ""):
            sheet.cell(row, col).value = value

    def _share_name_col(self, sheet: Worksheet, header_row: int) -> int | None:
        return self._find_header(self._headers(sheet, header_row), ("share name",))

    def _find_matching_row(self, sheet: Worksheet, header_row: int, ticker_col: int, query: str) -> int | None:
        query_norm = self._normalize(query)
        share_col = self._share_name_col(sheet, header_row)
        for row in range(header_row + 1, sheet.max_row + 1):
            ticker_value = sheet.cell(row, ticker_col).value
            share_value = sheet.cell(row, share_col).value if share_col else None
            candidates = [ticker_value, share_value]
            for candidate in candidates:
                if candidate is not None and query_norm in self._normalize(str(candidate)):
                    return row
        return None

    @staticmethod
    def _last_stock_row(sheet: Worksheet, header_row: int, ticker_col: int) -> int | None:
        last_row = None
        for row in range(header_row + 1, sheet.max_row + 1):
            value = sheet.cell(row, ticker_col).value
            if isinstance(value, str) and re.fullmatch(r"(XNSE|XBOM):[A-Z0-9._-]+", value.strip().upper()):
                last_row = row
        return last_row

    @staticmethod
    def _copy_row(sheet: Worksheet, source_row: int, target_row: int) -> None:
        sheet.row_dimensions[target_row].height = sheet.row_dimensions[source_row].height
        for col in range(1, sheet.max_column + 1):
            source = sheet.cell(source_row, col)
            target = sheet.cell(target_row, col)
            if source.has_style:
                target._style = copy(source._style)
            if source.number_format:
                target.number_format = source.number_format
            if source.font:
                target.font = copy(source.font)
            if source.fill:
                target.fill = copy(source.fill)
            if source.border:
                target.border = copy(source.border)
            if source.alignment:
                target.alignment = copy(source.alignment)
            if source.protection:
                target.protection = copy(source.protection)
            if source.comment:
                target.comment = copy(source.comment)

            value = source.value
            if isinstance(value, str) and value.startswith("="):
                target.value = Translator(value, origin=source.coordinate).translate_formula(target.coordinate)
            else:
                target.value = None

    @staticmethod
    def _normalize(value: str) -> str:
        return re.sub(r"\s+", " ", value.strip().upper())
