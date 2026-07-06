"""Command-line interface for the stock updater."""

from __future__ import annotations

import argparse
from pathlib import Path
import sys

from .config import CONFIG, AppConfig
from .excel_handler import ExcelHandler, print_summary
from .logger import configure_logging


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Update an Excel stock workbook with Yahoo Finance market data.",
    )
    parser.add_argument("workbook", type=Path, help="Path to the source .xlsx workbook")
    parser.add_argument("--scan-only", action="store_true", help="Inspect the workbook without downloading or saving")
    parser.add_argument("--max-workers", type=int, default=CONFIG.max_workers, help="Parallel Yahoo download workers")
    parser.add_argument("--retries", type=int, default=CONFIG.retry_count, help="Retries per ticker")
    parser.add_argument("--timeout", type=int, default=CONFIG.request_timeout, help="Yahoo request timeout in seconds")
    parser.add_argument("--output-folder", type=Path, default=CONFIG.output_folder, help="Folder for updated workbook and failure report")
    parser.add_argument(
        "--no-auto-end-date",
        action="store_true",
        help="Use the workbook end date instead of setting Data Setup!B3 to today in the output file",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    workbook_path = args.workbook.resolve()
    if not workbook_path.exists():
        print(f"Workbook not found: {workbook_path}", file=sys.stderr)
        return 2

    config = AppConfig(
        max_workers=args.max_workers,
        retry_count=args.retries,
        request_timeout=args.timeout,
        output_folder=args.output_folder.resolve() if args.output_folder else CONFIG.output_folder,
        logging_level=CONFIG.logging_level,
        log_folder=CONFIG.log_folder,
        failed_report_name=CONFIG.failed_report_name,
        auto_update_end_date=not args.no_auto_end_date and CONFIG.auto_update_end_date,
        date_setup_sheet=CONFIG.date_setup_sheet,
        date_setup_start_cell=CONFIG.date_setup_start_cell,
        date_setup_end_cell=CONFIG.date_setup_end_cell,
    )
    logger = configure_logging(config.log_folder, config.logging_level)
    handler = ExcelHandler(workbook_path, config, logger)

    if args.scan_only:
        analyses, rows = handler.scan()
        print_summary(workbook_path.name, analyses, rows)
        return 0

    print("Processing workbook...")
    result = handler.update()
    print("Saving...")
    print("Finished.")
    print(f"Total stocks: {result.total_stocks}")
    print(f"Successful updates: {result.successful_updates}")
    print(f"Failed updates: {result.failed_updates}")
    print(f"Elapsed time: {result.elapsed_seconds:.1f}s")
    print(f"Updated workbook: {result.output_path}")
    if result.failed_report_path:
        print(f"Failed ticker report: {result.failed_report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
