"""Core handler for an "Upload to OneDrive" button click.

Steps: sanitize names -> ensure board folder -> ensure item folder ->
upload new files (skipping any already present by name — see
_select_assets_for_column / the existing_file_names check below, no
duplicates get created) -> write back the OneDrive Folder column ->
re-check the whole board (every item, every column, every update) and
upload a refreshed .xlsx only if that data actually changed since the
last export -> return a result the webhook route turns into an HTTP
status monday's automation run log will reflect.

That last step runs on every single click, piggybacking on this same
button rather than needing a second trigger wired up in monday — see
board_export.py for the tradeoff that comes with that (the whole board
still gets re-fetched on every item click to check for changes, even
though the .xlsx itself only gets rewritten when something did change).
"""

import json
import logging

import board_export
import graph_client
import monday_client
from config import settings
from logging_config import get_logger, log_event
from utils import disambiguate, item_lock, sanitize_name

log = get_logger(__name__)


def _select_assets_for_column(item: dict, file_column_id: str | None) -> list[dict]:
    """Pick the assets to sync for this item. If a specific file column is
    configured for the board, only files attached to *that* column are
    synced; otherwise every file attached anywhere on the item is synced."""
    if not file_column_id:
        return item.get("assets") or []

    col = next((c for c in item.get("column_values") or [] if c["id"] == file_column_id), None)
    if not col or not col.get("value"):
        return []

    try:
        parsed = json.loads(col["value"])
    except (json.JSONDecodeError, TypeError):
        return []

    asset_ids = {str(f["assetId"]) for f in parsed.get("files", [])}
    return [a for a in (item.get("assets") or []) if str(a["id"]) in asset_ids]


def _get_previously_linked_url(item: dict, onedrive_column_id: str) -> str | None:
    """Was this item already associated with a folder in a previous run?
    We use the existing OneDrive Folder column value as the source of
    truth, rather than re-deriving/guessing from the item name, so that a
    later title rename doesn't orphan an already-created folder or cause
    a false collision below."""
    col = next((c for c in item.get("column_values") or [] if c["id"] == onedrive_column_id), None)
    if not col or not col.get("value"):
        return None
    try:
        parsed = json.loads(col["value"])
        return parsed.get("url")
    except (json.JSONDecodeError, TypeError):
        return None


def process_button_click(item_id, board_id=None) -> dict:
    with item_lock(item_id):
        return _run_upload(item_id, board_id)


def _run_upload(item_id, board_id=None) -> dict:
    log_event(log, logging.INFO, "Upload click received", item_id=item_id, board_id=board_id)

    item = monday_client.get_item_context(item_id)
    resolved_board_id = board_id or item["board"]["id"]
    cols = settings.columns.for_board(resolved_board_id)
    onedrive_column_id = cols["onedrive_column_id"]
    file_column_id = cols["file_column_id"]

    # 1. Board-level folder (base_path may be "" -> folder tree starts at the library root)
    base_path = settings.sharepoint.base_path
    board_folder_name = sanitize_name(item["board"]["name"], f"Board {resolved_board_id}")
    board_path = f"{base_path}/{board_folder_name}" if base_path else board_folder_name
    graph_client.ensure_folder(base_path, board_folder_name)

    # 2. Item-level folder (with collision disambiguation)
    item_folder_name = sanitize_name(item["name"], f"Item {item_id}")
    previously_linked_url = _get_previously_linked_url(item, onedrive_column_id)
    already_owns_folder = bool(previously_linked_url)  # synced before -> rightful owner of its named folder

    if not already_owns_folder:
        collision = graph_client.get_item_by_path(f"{board_path}/{item_folder_name}")
        if collision:
            # Folder exists but this item has never been linked to it
            # before -> it belongs to a different item that happens to
            # share a title.
            original_name = item_folder_name
            item_folder_name = disambiguate(item_folder_name, item_id)
            log_event(
                log, logging.WARNING, "Folder name collision detected, disambiguating with item ID",
                item_id=item_id, original=original_name, resolved=item_folder_name,
            )

    item_path = f"{board_path}/{item_folder_name}"
    item_folder = graph_client.ensure_folder(board_path, item_folder_name)

    # 3. Upload any files not already present in the item folder
    assets = _select_assets_for_column(item, file_column_id)
    existing_file_names = graph_client.list_folder_file_names(item_path)

    uploaded: list[str] = []
    skipped: list[str] = []
    failed: list[dict] = []

    for asset in assets:
        file_name = sanitize_name(asset["name"], f"file-{asset['id']}")
        if file_name in existing_file_names:
            skipped.append(file_name)
            continue
        try:
            content = monday_client.download_asset(asset)
            graph_client.upload_file(item_path, file_name, content, conflict_behavior="replace")
            uploaded.append(file_name)
        except Exception as exc:
            log_event(log, logging.ERROR, "File upload failed", item_id=item_id, file_name=file_name, error=str(exc))
            failed.append({"fileName": file_name, "error": str(exc)})

    # 4. Write back the OneDrive Folder column. ensure_onedrive_column may
    # create the column if it doesn't exist yet -- monday assigns its own
    # ID to a newly created column (there's no way to force the configured
    # one), so the write-back must target whatever ID it actually reports
    # back, not the configured onedrive_column_id blindly.
    onedrive_column = monday_client.ensure_onedrive_column(resolved_board_id, onedrive_column_id)
    monday_client.set_onedrive_folder_link(
        resolved_board_id, item_id, onedrive_column["id"], item_folder["webUrl"], "Open folder"
    )

    # 5. Re-export the whole board to .xlsx. Failure here doesn't roll
    # back the per-item work above — it's reported separately so a slow
    # monday API or a transient Graph error on the export doesn't make an
    # otherwise-successful file upload look like a failure.
    try:
        export_info = board_export.export_board_to_sharepoint(resolved_board_id, item["board"]["name"], board_path)
        board_export_result = {"success": True, **export_info}
    except Exception as exc:
        log_event(log, logging.ERROR, "Board export failed", board_id=resolved_board_id, error=str(exc))
        board_export_result = {"success": False, "error": str(exc)}

    result = {
        "success": len(failed) == 0 and board_export_result["success"],
        "folderUrl": item_folder["webUrl"],
        "uploadedCount": len(uploaded),
        "skippedCount": len(skipped),
        "failedCount": len(failed),
        "uploaded": uploaded,
        "skipped": skipped,
        "failed": failed,
        "boardExport": board_export_result,
    }

    log_event(
        log, logging.INFO, "Upload click complete", item_id=item_id, success=result["success"],
        uploaded_count=result["uploadedCount"], skipped_count=result["skippedCount"], failed_count=result["failedCount"],
        board_export_success=board_export_result["success"],
    )
    return result
