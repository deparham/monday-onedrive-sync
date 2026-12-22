"""Structured-ish logging to both stdout (for `journalctl`, since this
runs under systemd) and a rotating log file (for digging through history
after the fact — item ID, operation, timestamps, errors per request).
"""

import logging
import os
from logging.handlers import RotatingFileHandler

_configured = False


def setup_logging(log_file: str) -> None:
    global _configured
    if _configured:
        return

    log_dir = os.path.dirname(log_file)
    if log_dir:
        os.makedirs(log_dir, exist_ok=True)

    formatter = logging.Formatter(
        fmt="%(asctime)s %(levelname)s %(name)s %(message)s",
        datefmt="%Y-%m-%dT%H:%M:%S%z",
    )

    file_handler = RotatingFileHandler(log_file, maxBytes=10 * 1024 * 1024, backupCount=5)
    file_handler.setFormatter(formatter)

    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)

    root = logging.getLogger()
    root.setLevel(logging.INFO)
    root.addHandler(file_handler)
    root.addHandler(stream_handler)

    # uvicorn's own loggers otherwise bypass this setup
    for name in ("uvicorn", "uvicorn.error", "uvicorn.access"):
        logging.getLogger(name).handlers = [file_handler, stream_handler]

    _configured = True


def get_logger(name: str = "monday_onedrive_sync") -> logging.Logger:
    return logging.getLogger(name)


def log_event(logger: logging.Logger, level: int, message: str, **fields) -> None:
    """Log `message` with structured key=value fields appended, e.g.
    log_event(log, logging.INFO, "Upload complete", item_id=123, uploaded=2)
    -> "Upload complete | item_id=123 uploaded=2"
    """
    if fields:
        suffix = " ".join(f"{k}={v!r}" for k, v in fields.items())
        message = f"{message} | {suffix}"
    logger.log(level, message)

