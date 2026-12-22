"""monday.com GraphQL client (via `requests`, as specified) — read
item/board/columns, read file column assets, write the OneDrive Folder
link column, and pull the item/board ID out of an inbound webhook payload.
"""

import json
import logging

import requests

from config import settings
from logging_config import get_logger, log_event

log = get_logger(__name__)


def gql(query: str, variables: dict) -> dict:
    res = requests.post(
        settings.monday.api_url,
        json={"query": query, "variables": variables},
        headers={
            "Authorization": settings.monday.api_token,
            "Content-Type": "application/json",
            "API-Version": "2024-10",
        },
        timeout=30,
    )

    body = res.json()
    if res.status_code >= 400 or body.get("errors"):
        log_event(log, logging.ERROR, "monday API error", status=res.status_code, errors=body.get("errors"))
        raise RuntimeError(f"monday API error: {body.get('errors') or body}")

    return body["data"]


def get_item_context(item_id) -> dict:
    """Fetch everything the sync flow needs about an item in one call:
    board id/name, item name, and its files (assets)."""
    query = """
        query ($itemId: [ID!]) {
          items(ids: $itemId) {
            id
            name
            board { id name }
            assets {
              id
              name
              url
              file_extension
              public_url
            }
            column_values {
              id
              type
              text
              value
            }
          }
        }
    """
    data = gql(query, {"itemId": [str(item_id)]})
    items = data.get("items") or []
    if not items:
        raise RuntimeError(f"monday item {item_id} not found")
    return items[0]


def ensure_onedrive_column(board_id, column_id: str, column_title: str = "OneDrive Folder") -> dict:
    """Ensure the board has a Link column to hold the OneDrive folder URL;
    create it if truly missing.

    Matches on the configured column_id first, but falls back to matching
    an existing column by title (case-insensitive) + type=="link" before
    giving up and creating a new one. Without that fallback, a column this
    function auto-created on a previous click -- which gets its own
    monday-assigned ID, never the configured one -- would never be
    recognized as "already exists" on the next click, and every board
    without an explicit BOARD_COLUMN_CONFIG override would accumulate a
    fresh duplicate "OneDrive Folder" column on every single click.
    """
    query = "query ($boardId: [ID!]) { boards(ids: $boardId) { columns { id title type } } }"
    data = gql(query, {"boardId": [str(board_id)]})
    boards = data.get("boards") or []
    columns = boards[0]["columns"] if boards else []

    existing = next((c for c in columns if c["id"] == column_id), None)
    if existing:
        return existing

    existing = next(
        (c for c in columns if c["type"] == "link" and c["title"].strip().lower() == column_title.strip().lower()),
        None,
    )
    if existing:
        log_event(
            log, logging.INFO, "OneDrive column found by title, not configured ID -- reusing it",
            board_id=board_id, configured_column_id=column_id, actual_column_id=existing["id"],
        )
        return existing

    log_event(log, logging.WARNING, "OneDrive column not found on board, creating it", board_id=board_id, column_id=column_id)
    mutation = """
        mutation ($boardId: ID!, $title: String!) {
          create_column(board_id: $boardId, title: $title, column_type: link) {
            id
            title
          }
        }
    """
    created = gql(mutation, {"boardId": str(board_id), "title": column_title})
    return created["create_column"]


def set_onedrive_folder_link(board_id, item_id, column_id: str, url: str, link_text: str) -> None:
    """Write/update the item's OneDrive Folder link column."""
    mutation = """
        mutation ($boardId: ID!, $itemId: ID!, $columnId: String!, $value: JSON!) {
          change_column_value(board_id: $boardId, item_id: $itemId, column_id: $columnId, value: $value) {
            id
          }
        }
    """
    value = json.dumps({"url": url, "text": link_text})
    gql(mutation, {"boardId": str(board_id), "itemId": str(item_id), "columnId": column_id, "value": value})


def download_asset(asset: dict) -> bytes:
    """Download an asset's bytes via its (temporary, pre-authenticated) public URL."""
    url = asset.get("public_url") or asset.get("url")
    res = requests.get(url, timeout=120)
    if res.status_code >= 400:
        raise RuntimeError(f'Failed to download monday asset "{asset.get("name")}" ({res.status_code})')
    return res.content


# ---- Webhook payload parsing ----
#
# CONFIRMED against a real button click (2026-08-11) using the
# `create_webhook` mutation with event: change_specific_column_value and
# config: {"columnId": "<button column id>"}. Real payload shape:
#   {"event": {"pulseId": <item id>, "boardId": <board id>,
#              "pulseName": <item name>, "columnId": ..., "value": {...},
#              "previousValue": {...}, "type": "update_column_value", ...}}
# ("pulseId"/"pulseName" are monday's old internal name for "item", still
# used in webhook payloads.) The extraction below already matches this.
#
# If you instead wire the button via monday's no-code Automations
# "Webhooks" integration (where you compose the JSON body yourself in the
# recipe builder) rather than `create_webhook`, the keys depend entirely
# on what you configured there — check `logs/app.log` for the "Webhook
# payload received" line and adjust the candidate key lists below if
# needed.

_ITEM_ID_KEYS = ("pulseId", "itemId", "item_id", "id")
_BOARD_ID_KEYS = ("boardId", "board_id")


def _first_present(d: dict, keys: tuple[str, ...]):
    for key in keys:
        if key in d and d[key] not in (None, ""):
            return d[key]
    return None


def extract_button_click_fields(payload: dict) -> tuple[str | None, str | None]:
    """Best-effort extraction of (item_id, board_id) from an inbound
    webhook payload. Returns (None, None) if nothing recognizable is
    found — callers should log the raw payload and fail loudly rather
    than guessing further.
    """
    candidates = [payload]
    if isinstance(payload.get("event"), dict):
        candidates.append(payload["event"])
    if isinstance(payload.get("payload"), dict):
        candidates.append(payload["payload"])

    item_id = None
    board_id = None
    for c in candidates:
        item_id = item_id or _first_present(c, _ITEM_ID_KEYS)
        board_id = board_id or _first_present(c, _BOARD_ID_KEYS)

    return (str(item_id) if item_id is not None else None, str(board_id) if board_id is not None else None)
