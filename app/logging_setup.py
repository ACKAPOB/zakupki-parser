from __future__ import annotations

import logging
from logging.handlers import TimedRotatingFileHandler
from pathlib import Path

from app.settings import ROOT


def setup_logging(name: str = "zakupki") -> None:
    log_dir = ROOT / "logs"
    log_dir.mkdir(exist_ok=True)

    file_handler = TimedRotatingFileHandler(
        log_dir / f"{name}.log",
        when="midnight",     # ротация в полночь
        interval=1,          # раз в день
        backupCount=2,       # хранить 2 старых файла (сегодня + 2 вчера)
        encoding="utf-8",
        utc=False,
    )
    file_handler.suffix = "%Y-%m-%d"

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(name)s - %(message)s",
        handlers=[
            file_handler,
            logging.StreamHandler(),
        ],
        force=True,
    )
