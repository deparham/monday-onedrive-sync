"""Name sanitization for SharePoint/OneDrive, and a best-effort per-item
lock to collapse a double-fired webhook call within the same process."""

import re
import threading
from contextlib import contextmanager

# SharePoint/OneDrive disallowed characters in file & folder names.
_ILLEGAL_CHARS = re.compile(r'["*:<>?/\\|]')
_CONTROL_CHARS = re.compile(r"[\x00-\x1f]")
_WHITESPACE_RUN = re.compile(r"\s+")

_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
    "_VTI_", "FORMS",
}


def sanitize_name(raw_name: str | None, fallback: str = "Untitled") -> str:
    """Sanitize a board/item title into a name safe to use as a SharePoint
    folder (or file) name.

    Rules applied (per SharePoint/OneDrive naming restrictions):
      - strip characters SharePoint disallows: " * : < > ? / \\ |
      - strip control characters
      - trim leading/trailing spaces and periods
      - collapse repeated whitespace
      - fall back to a placeholder if the result is empty or reserved
    """
    name = _ILLEGAL_CHARS.sub("", str(raw_name or ""))
    name = _CONTROL_CHARS.sub("", name)
    name = _WHITESPACE_RUN.sub(" ", name).strip()
    name = name.strip(" .")  # strip leading/trailing periods and spaces (can alternate)

    if not name or name.upper() in _RESERVED_NAMES:
        name = fallback

    if len(name) > 128:  # SharePoint's practical path limit is 400 chars total; keep segments well under
        name = name[:128].strip()

    return name


def disambiguate(sanitized_name: str, item_id) -> str:
    """Disambiguate a sanitized item name against another item that
    already owns the same folder name on this board, by appending the
    monday item ID."""
    return f"{sanitized_name} ({item_id})"


# ---- Per-item lock ----
#
# Best-effort only: collapses an obviously duplicate webhook delivery
# (monday.com, like most webhook senders, may redeliver on a slow/timeout
# response) hitting the same worker process into a single run. It is NOT
# a substitute for real idempotency across multiple worker processes —
# that guarantee comes from Graph's own "already exists" handling on
# folder creation and the existing-filename check before upload (see
# graph_client.py), both of which are safe under true concurrent/
# multi-process execution.

_locks_guard = threading.Lock()
_item_locks: dict[str, threading.Lock] = {}


@contextmanager
def item_lock(item_id):
    key = str(item_id)
    with _locks_guard:
        lock = _item_locks.setdefault(key, threading.Lock())
    with lock:
        yield
