"""Export an entire board (every item, every column's value, every update)
to an .xlsx workbook and upload it to SharePoint.

Runs as a second step tacked onto the same "Upload to OneDrive" button
click (see sync_service.py) — there's no separate trigger for it. That
was a deliberate choice to avoid a second monday webhook/button to wire
up, at the cost of re-fetching the whole board (every item, every column,
every update) on every single item click, just to check whether anything
changed. Fine at this board's size and click volume; if the board grows
large or the button gets clicked often, this fetch-and-hash step is the
first thing that'll show up as slow (see the note in sync_service.py).

The fetch always happens, but the actual .xlsx rebuild + SharePoint
upload only happens when the fetched data's hash differs from the last
export (see _board_data_hash / _read_last_export_hash below) — an
unchanged board doesn't get a pointless new file version on every click.
"""

import hashlib
import io
import json
import logging
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

import graph_client
from logging_config import get_logger, log_event
from monday_client import gql
from utils import sanitize_name

log = get_logger(__name__)

PAGE_SIZE = 100  # monday's items_page/next_items_page max is 500; keep requests modest

# Where the "last exported" hash per board is remembered, so a re-export
# with unchanged data can be skipped instead of overwriting the .xlsx (and
# creating a new SharePoint file version) on every single button click.
# Lives next to LOG_FILE rather than in-process memory -- like the
# existing-filename check in sync_service.py, this needs to survive both a
# process restart and multiple gunicorn workers (see utils.py's note on
# why in-memory state alone isn't real idempotency).
_STATE_DIR = Path(__file__).resolve().parent / "logs" / "export_state"


def _board_data_hash(data: dict) -> str:
    """Stable hash of the board's exportable data (columns/items/updates).
    Hashing the *data*, not the built .xlsx bytes, avoids false "changed"
    results from openpyxl's non-deterministic output (embedded timestamps
    etc.) even when the visible content is identical."""
    payload = json.dumps(data, sort_keys=True, default=str).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def _read_last_export_hash(board_id) -> str | None:
    try:
        return (_STATE_DIR / f"{board_id}.hash").read_text(encoding="utf-8").strip()
    except FileNotFoundError:
        return None


def _write_last_export_hash(board_id, digest: str) -> None:
    _STATE_DIR.mkdir(parents=True, exist_ok=True)
    (_STATE_DIR / f"{board_id}.hash").write_text(digest, encoding="utf-8")


# Mirror and board-relation columns never populate the generic
# `text` field -- monday's API only exposes their value through a
# type-specific `display_value` fragment. Easy to miss since it fails
# silently (no error, `text` is just always null), which is exactly what
# happened before this was added -- those columns exported as blank on
# every item even though monday itself showed real values.
_COLUMN_VALUE_FIELDS = """
    id
    text
    ... on MirrorValue { display_value }
    ... on BoardRelationValue { display_value }
"""

_FIRST_PAGE_QUERY = f"""
    query ($boardId: ID!, $limit: Int!) {{
      boards(ids: [$boardId]) {{
        name
        columns {{ id title }}
        items_page(limit: $limit) {{
          cursor
          items {{
            id
            name
            group {{ title }}
            column_values {{ {_COLUMN_VALUE_FIELDS} }}
            updates {{
              id
              text_body
              created_at
              creator {{ name }}
            }}
            subitems {{
              id
              name
              board {{ id }}
              column_values {{ {_COLUMN_VALUE_FIELDS} }}
            }}
          }}
        }}
      }}
    }}
"""

_NEXT_PAGE_QUERY = f"""
    query ($cursor: String!, $limit: Int!) {{
      next_items_page(cursor: $cursor, limit: $limit) {{
        cursor
        items {{
          id
          name
          group {{ title }}
          column_values {{ {_COLUMN_VALUE_FIELDS} }}
          updates {{
            id
            text_body
            created_at
            creator {{ name }}
          }}
          subitems {{
            id
            name
            board {{ id }}
            column_values {{ {_COLUMN_VALUE_FIELDS} }}
          }}
        }}
      }}
    }}
"""

_SUBITEM_BOARD_COLUMNS_QUERY = "query ($boardId: [ID!]) { boards(ids: $boardId) { columns { id title } } }"


def fetch_board_data(board_id) -> dict:
    """Pull every item, every column value, every update, and every
    subitem (with its own column values) for a board, paginating through
    all of it. Returns {"columns": [...], "items": [...], "subitem_columns": [...]}.

    Subitems are monday's child-item mechanism -- e.g. one "job" item with
    several "Incoming form answer" subitems, each carrying its own fields
    that live on a separate,
    auto-created "Subitems of <board>" board, not on the parent item's own
    columns. Easy to miss (the parent item's `column_values` say nothing
    about them), which is exactly what happened before this was added --
    subitem data was silently absent from every export.
    """
    data = gql(_FIRST_PAGE_QUERY, {"boardId": str(board_id), "limit": PAGE_SIZE})
    boards = data.get("boards") or []
    if not boards:
        raise RuntimeError(f"monday board {board_id} not found")

    board = boards[0]
    columns = board["columns"]
    page = board["items_page"]
    items = list(page["items"])
    cursor = page["cursor"]

    while cursor:
        data = gql(_NEXT_PAGE_QUERY, {"cursor": cursor, "limit": PAGE_SIZE})
        page = data["next_items_page"]
        items.extend(page["items"])
        cursor = page["cursor"]

    # Resolve the subitem board's own column titles, if any item actually
    # has subitems. All items on one parent board share the same
    # auto-created subitem board, so one lookup covers the whole export.
    subitem_columns: list[dict] = []
    subitem_board_id = next(
        (si["board"]["id"] for it in items for si in (it.get("subitems") or []) if si.get("board")),
        None,
    )
    if subitem_board_id:
        sub_data = gql(_SUBITEM_BOARD_COLUMNS_QUERY, {"boardId": [str(subitem_board_id)]})
        sub_boards = sub_data.get("boards") or []
        subitem_columns = sub_boards[0]["columns"] if sub_boards else []

    log_event(
        log, logging.INFO, "Fetched board data for export", board_id=board_id, item_count=len(items),
        subitem_count=sum(len(it.get("subitems") or []) for it in items),
    )
    return {"columns": columns, "items": items, "subitem_columns": subitem_columns}


def _column_text(cv: dict) -> str:
    """A column value's displayable text -- `text` for ordinary columns,
    falling back to `display_value` for mirror/board-relation columns
    (see _COLUMN_VALUE_FIELDS), which never populate `text` at all."""
    return cv.get("text") or cv.get("display_value") or ""


def _autosize_columns(ws, max_width=60):
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=0)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max(length + 2, 10), max_width)


def build_workbook(columns: list[dict], items: list[dict], subitem_columns: list[dict] | None = None) -> bytes:
    """Build the .xlsx: an "Items" sheet (one row per item, one column per
    board column), an "Updates" sheet (one row per update, since an item
    can have any number of them), and — only if the board actually has
    subitems — a "Subitems" sheet (one row per subitem, one column per
    subitem-board column).
    """
    subitem_columns = subitem_columns or []
    wb = Workbook()
    bold = Font(bold=True)

    items_ws = wb.active
    items_ws.title = "Items"
    items_header = ["Item ID", "Item Name", "Group"] + [c["title"] for c in columns]
    items_ws.append(items_header)
    for cell in items_ws[1]:
        cell.font = bold
    items_ws.freeze_panes = "A2"

    updates_ws = wb.create_sheet("Updates")
    updates_header = ["Item ID", "Item Name", "Author", "Created At", "Update Text"]
    updates_ws.append(updates_header)
    for cell in updates_ws[1]:
        cell.font = bold
    updates_ws.freeze_panes = "A2"

    subitems_ws = None
    if subitem_columns:
        subitems_ws = wb.create_sheet("Subitems")
        subitems_header = ["Item ID", "Item Name", "Subitem ID", "Subitem Name"] + [c["title"] for c in subitem_columns]
        subitems_ws.append(subitems_header)
        for cell in subitems_ws[1]:
            cell.font = bold
        subitems_ws.freeze_panes = "A2"

    for item in items:
        values_by_col = {cv["id"]: _column_text(cv) for cv in item.get("column_values") or []}
        row = [item["id"], item["name"], (item.get("group") or {}).get("title", "")]
        row += [values_by_col.get(c["id"], "") for c in columns]
        items_ws.append(row)

        for update in item.get("updates") or []:
            creator = (update.get("creator") or {}).get("name", "")
            updates_ws.append([
                item["id"],
                item["name"],
                creator,
                update.get("created_at", ""),
                update.get("text_body") or "",
            ])

        if subitems_ws is not None:
            for subitem in item.get("subitems") or []:
                sub_values_by_col = {cv["id"]: _column_text(cv) for cv in subitem.get("column_values") or []}
                sub_row = [item["id"], item["name"], subitem["id"], subitem["name"]]
                sub_row += [sub_values_by_col.get(c["id"], "") for c in subitem_columns]
                subitems_ws.append(sub_row)

    _autosize_columns(items_ws)
    _autosize_columns(updates_ws)
    if subitems_ws is not None:
        _autosize_columns(subitems_ws)

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def export_board_to_sharepoint(board_id, board_name: str, board_path: str) -> dict:
    """Fetch the board, and — only if anything actually changed since the
    last export — build the workbook and upload it into the board's
    SharePoint folder, overwriting the same filename (conflict behavior:
    replace). This is meant to be a single always-current snapshot, not a
    growing history, and an unchanged board shouldn't produce a new
    SharePoint file version (or waste an upload) on every single click.
    """
    data = fetch_board_data(board_id)
    file_name = f"{sanitize_name(board_name)} - Export.xlsx"

    digest = _board_data_hash(data)
    if digest == _read_last_export_hash(board_id):
        log_event(log, logging.INFO, "Board export unchanged, skipping upload", board_id=board_id, item_count=len(data["items"]))
        return {"fileName": file_name, "itemCount": len(data["items"]), "skipped": True}

    workbook_bytes = build_workbook(data["columns"], data["items"], data["subitem_columns"])
    result = graph_client.upload_file(board_path, file_name, workbook_bytes, conflict_behavior="replace")
    _write_last_export_hash(board_id, digest)

    log_event(log, logging.INFO, "Board export uploaded", board_id=board_id, file_name=file_name, item_count=len(data["items"]))
    return {"fileName": file_name, "webUrl": result.get("webUrl"), "itemCount": len(data["items"]), "skipped": False}
