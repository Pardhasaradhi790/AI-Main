"""
logger.py — Centralised logging setup for the Fee Schedule Scraper.

Call setup_logging() once at the start of each run (scraper.py or
download_report.py).  Every module then obtains its own named logger:

    import logging
    log = logging.getLogger(__name__)

Each call to setup_logging() creates a new timestamped log file under
logs/ so every scheduler iteration gets its own saved record.
"""

import logging
import os
from datetime import datetime

LOGS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logs")

_FMT = logging.Formatter(
    fmt="%(asctime)s  %(levelname)-8s  %(name)s — %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)


def setup_logging(prefix: str = "run") -> logging.Logger:
    """
    Configure the root logger for one scraper run:
      - StreamHandler  → console (INFO and above)
      - FileHandler    → logs/<prefix>_YYYY-MM-DD_HH-MM-SS.log (DEBUG and above)

    Safe to call multiple times (e.g. from --schedule): each call rotates
    to a fresh log file while keeping a single console handler.

    Returns the root logger.
    """
    os.makedirs(LOGS_DIR, exist_ok=True)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    log_file  = os.path.join(LOGS_DIR, f"{prefix}_{timestamp}.log")

    root = logging.getLogger()
    root.setLevel(logging.DEBUG)

    # Remove existing file handlers so each run gets its own fresh file.
    for handler in list(root.handlers):
        if isinstance(handler, logging.FileHandler):
            handler.close()
            root.removeHandler(handler)

    # Add a console handler once only (avoid duplicates on repeated calls).
    has_stream = any(
        type(h) is logging.StreamHandler        # exact type, not FileHandler subclass
        for h in root.handlers
    )
    if not has_stream:
        ch = logging.StreamHandler()
        ch.setLevel(logging.INFO)
        ch.setFormatter(_FMT)
        root.addHandler(ch)

    # New file handler capturing DEBUG and above.
    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(_FMT)
    root.addHandler(fh)

    root.info("=" * 60)
    root.info("Logging initialised — %s", log_file)
    root.info("=" * 60)
    return root
