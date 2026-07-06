"""Logging setup."""

from __future__ import annotations

import logging
from pathlib import Path
import sys


def configure_logging(log_folder: Path, level: str) -> logging.Logger:
    """Configure console and file logging."""

    log_folder.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("stock_updater")
    logger.setLevel(getattr(logging, level.upper(), logging.INFO))
    logger.handlers.clear()

    formatter = logging.Formatter("%(asctime)s %(levelname)s %(message)s")

    file_handler = logging.FileHandler(log_folder / "update.log", encoding="utf-8")
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    if sys.stderr is not None:
        console_handler = logging.StreamHandler(sys.stderr)
        console_handler.setFormatter(logging.Formatter("%(message)s"))
        logger.addHandler(console_handler)

    return logger
