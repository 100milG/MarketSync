"""Runtime configuration for the stock updater."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class AppConfig:
    """User-editable settings for the updater."""

    max_workers: int = 12
    retry_count: int = 3
    request_timeout: int = 20
    output_folder: Path | None = None
    logging_level: str = "INFO"
    log_folder: Path = Path("artifacts") / "logs"
    failed_report_name: str = "failed_tickers.xlsx"
    auto_update_end_date: bool = True
    date_setup_sheet: str = "Data Setup"
    date_setup_start_cell: str = "B2"
    date_setup_end_cell: str = "B3"


CONFIG = AppConfig()
