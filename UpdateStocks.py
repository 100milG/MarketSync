"""Compatibility wrapper for running the updater from the project root."""

from StockUpdater.update_stocks import main


if __name__ == "__main__":
    raise SystemExit(main())
