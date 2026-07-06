"""Compatibility wrapper for launching the desktop app from the project root."""

from StockUpdater.desktop_app import main


if __name__ == "__main__":
    raise SystemExit(main())
