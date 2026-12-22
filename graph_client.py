"""Microsoft Graph: app-only auth (msal) + SharePoint operations —
resolve site/drive, ensure folders idempotently, list existing files, and
upload (small + chunked large-file upload session).

Synchronous throughout (uses `requests`, not `httpx`): this service
handles one webhook call at a time, doing a straight sequence of
API calls with no fan-out/concurrency to gain from async, so keeping it
synchronous matches msal (which is sync-only anyway) and keeps FastAPI's
plain `def` route handlers (auto-run in FastAPI's thread pool) simple.
"""

import logging
import time
import urllib.parse
from urllib.parse import urlparse

import msal
import requests

from config import settings
from logging_config import get_logger, log_event

log = get_logger(__name__)

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
LARGE_FILE_THRESHOLD = 4 * 1024 * 1024  # Graph's simple-PUT limit
CHUNK_SIZE = 5 * 1024 * 1024  # must be a multiple of 320 KiB

_msal_app: msal.ConfidentialClientApplication | None = None
_cached_token: dict | None = None  # {"access_token": str, "expires_at": float}
_cached_site_id: str | None = None
_cached_drive_id: str | None = None


# ---- Auth ----

def _get_msal_app() -> msal.ConfidentialClientApplication:
    global _msal_app
    if _msal_app is None:
        _msal_app = msal.ConfidentialClientApplication(
            client_id=settings.azure.client_id,
            client_credential=settings.azure.client_secret,
            authority=f"https://login.microsoftonline.com/{settings.azure.tenant_id}",
        )
    return _msal_app


def get_graph_token() -> str:
    global _cached_token
    now = time.time()

    if _cached_token and _cached_token["expires_at"] - now > 60:
        return _cached_token["access_token"]

    app = _get_msal_app()
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        log_event(log, logging.ERROR, "Failed to acquire Graph token", error=result.get("error_description"))
        raise RuntimeError(f"Graph auth failed: {result.get('error')}: {result.get('error_description')}")

    _cached_token = {
        "access_token": result["access_token"],
        "expires_at": now + result.get("expires_in", 3300),
    }
    return _cached_token["access_token"]


def _graph_request(method: str, url: str, **kwargs) -> requests.Response:
    token = get_graph_token()
    headers = kwargs.pop("headers", {}) or {}
    headers["Authorization"] = f"Bearer {token}"
    return requests.request(method, url, headers=headers, timeout=60, **kwargs)


def _encode_path_segments(path: str) -> str:
    return "/".join(urllib.parse.quote(seg) for seg in path.split("/") if seg)


# ---- Site / drive resolution ----

def get_site_id() -> str:
    global _cached_site_id
    if _cached_site_id:
        return _cached_site_id

    if settings.sharepoint.site_id:
        _cached_site_id = settings.sharepoint.site_id
        return _cached_site_id

    parsed = urlparse(settings.sharepoint.site_url)
    hostname = parsed.netloc
    site_path = parsed.path.rstrip("/")
    if not hostname or not site_path:
        raise RuntimeError(
            f'SHAREPOINT_SITE_URL "{settings.sharepoint.site_url}" is not a full site URL '
            f'(expected e.g. "https://yourtenant.sharepoint.com/sites/YourSite")'
        )

    url = f"{GRAPH_BASE}/sites/{hostname}:{site_path}"
    res = _graph_request("GET", url)
    if res.status_code >= 400:
        raise RuntimeError(f"Failed to resolve SharePoint site ({res.status_code}): {res.text}")

    _cached_site_id = res.json()["id"]
    log_event(log, logging.INFO, "Resolved SharePoint site", site_id=_cached_site_id)
    return _cached_site_id


def get_drive_id() -> str:
    global _cached_drive_id
    if _cached_drive_id:
        return _cached_drive_id

    site_id = get_site_id()
    library_name = settings.sharepoint.library

    res = _graph_request("GET", f"{GRAPH_BASE}/sites/{site_id}/drives")
    if res.status_code >= 400:
        raise RuntimeError(f"Failed to list drives ({res.status_code}): {res.text}")

    match = next((d for d in res.json().get("value", []) if d["name"] == library_name), None)
    if not match:
        raise RuntimeError(
            f'Document library "{library_name}" not found on site. '
            f"Check SHAREPOINT_LIBRARY matches the library's display name exactly."
        )
    _cached_drive_id = match["id"]
    log_event(log, logging.INFO, "Resolved SharePoint drive", drive_id=_cached_drive_id, library=library_name)
    return _cached_drive_id


# ---- Folder / file operations ----

def get_item_by_path(path: str) -> dict | None:
    drive_id = get_drive_id()
    encoded = _encode_path_segments(path)
    res = _graph_request("GET", f"{GRAPH_BASE}/drives/{drive_id}/root:/{encoded}")
    if res.status_code == 200:
        return res.json()
    if res.status_code == 404:
        return None
    raise RuntimeError(f'Failed to look up "{path}" ({res.status_code}): {res.text}')


def ensure_folder(parent_path: str, folder_name: str) -> dict:
    """Ensure a folder exists at `parent_path/folder_name` (relative to the
    drive root). Idempotent: if the folder already exists (including a
    concurrent/racing create from a double-fired webhook), this treats
    that as success rather than erroring.

    Returns the folder's DriveItem (id, webUrl, name, ...).
    """
    drive_id = get_drive_id()
    parent_encoded = _encode_path_segments(parent_path)
    children_url = (
        f"{GRAPH_BASE}/drives/{drive_id}/root:/{parent_encoded}:/children"
        if parent_path
        else f"{GRAPH_BASE}/drives/{drive_id}/root/children"
    )

    create_res = _graph_request(
        "POST",
        children_url,
        json={
            "name": folder_name,
            "folder": {},
            # We want to *detect* "already exists", not overwrite it.
            "@microsoft.graph.conflictBehavior": "fail",
        },
    )

    if create_res.status_code == 201:
        log_event(log, logging.INFO, "Created folder", parent_path=parent_path, folder_name=folder_name)
        return create_res.json()

    body = create_res.json() if create_res.headers.get("content-type", "").startswith("application/json") else {}
    if create_res.status_code == 409 or body.get("error", {}).get("code") == "nameAlreadyExists":
        full_path = f"{parent_path}/{folder_name}" if parent_path else folder_name
        existing = get_item_by_path(full_path)
        if existing:
            log_event(log, logging.INFO, "Folder already exists, reusing", parent_path=parent_path, folder_name=folder_name)
            return existing

    raise RuntimeError(
        f'Failed to ensure folder "{folder_name}" under "{parent_path}" '
        f"({create_res.status_code}): {create_res.text}"
    )


def list_folder_file_names(folder_path: str) -> set[str]:
    """List file names currently present in a folder (used to skip re-uploads)."""
    drive_id = get_drive_id()
    encoded = _encode_path_segments(folder_path)
    names: set[str] = set()
    url = f"{GRAPH_BASE}/drives/{drive_id}/root:/{encoded}:/children?$select=name,file&$top=200"

    while url:
        res = _graph_request("GET", url)
        if res.status_code >= 400:
            raise RuntimeError(f"Failed to list folder contents ({res.status_code}): {res.text}")
        data = res.json()
        for child in data.get("value", []):
            if child.get("file"):
                names.add(child["name"])
        url = data.get("@odata.nextLink")

    return names


class FileLockedError(RuntimeError):
    """Graph returned 423 Locked -- e.g. someone has the file open in Excel
    right now. Distinguished from other upload failures so callers can
    retry after a short wait instead of failing outright."""


# A few short retries in case the lock is transient (someone's Excel just
# autosaved, or a sync client briefly held it) rather than someone having
# the file open in a real editing session for a while. None as the final
# entry means "give up, no more waiting" -- see the loop in upload_file.
_LOCK_RETRY_DELAYS_SECONDS = (2, 5, 10, None)


def _raise_for_status(res: requests.Response, action: str) -> None:
    if res.status_code == 423:
        raise FileLockedError(f"{action} ({res.status_code}): {res.text}")
    if res.status_code >= 400:
        raise RuntimeError(f"{action} ({res.status_code}): {res.text}")


def upload_file(folder_path: str, file_name: str, content: bytes, conflict_behavior: str = "replace") -> dict:
    """Upload a file's contents into a folder.

    Conflict handling choice: `replace`. If the same filename is uploaded
    again (e.g. someone re-attached an updated version in monday and
    re-clicked the button), we overwrite the SharePoint copy rather than
    creating "file (1).pdf" duplicates. This is safe here because we
    already skip files whose name is already present in the folder (see
    sync_service.py) — `replace` only kicks in for the rare race where a
    name check and the actual upload interleave with another run.

    Retries a few times with a short wait if Graph reports the file is
    locked (423 -- someone has it open in Excel, most commonly the board
    export .xlsx). Still raises FileLockedError if it's not released
    within that window, rather than retrying forever.
    """
    drive_id = get_drive_id()
    full_path = f"{folder_path}/{file_name}"
    encoded = _encode_path_segments(full_path)

    for attempt, retry_delay in enumerate(_LOCK_RETRY_DELAYS_SECONDS):
        try:
            if len(content) <= LARGE_FILE_THRESHOLD:
                res = _graph_request(
                    "PUT",
                    f"{GRAPH_BASE}/drives/{drive_id}/root:/{encoded}:/content"
                    f"?@microsoft.graph.conflictBehavior={conflict_behavior}",
                    data=content,
                    headers={"Content-Type": "application/octet-stream"},
                )
                _raise_for_status(res, f'Failed to upload "{file_name}"')
                return res.json()

            return _upload_large_file(drive_id, encoded, content, conflict_behavior)
        except FileLockedError:
            if retry_delay is None:
                raise
            log_event(
                log, logging.WARNING, "File locked (likely open in Excel), retrying upload",
                file_name=file_name, attempt=attempt + 1, retry_in_seconds=retry_delay,
            )
            time.sleep(retry_delay)

    raise AssertionError("unreachable")  # loop always returns or raises above


def _upload_large_file(drive_id: str, encoded_path: str, content: bytes, conflict_behavior: str) -> dict:
    session_res = _graph_request(
        "POST",
        f"{GRAPH_BASE}/drives/{drive_id}/root:/{encoded_path}:/createUploadSession",
        json={"item": {"@microsoft.graph.conflictBehavior": conflict_behavior}},
    )
    _raise_for_status(session_res, "Failed to create upload session")

    upload_url = session_res.json()["uploadUrl"]
    total = len(content)
    start = 0
    last_data: dict = {}

    while start < total:
        end = min(start + CHUNK_SIZE, total)
        chunk = content[start:end]
        res = requests.put(
            upload_url,
            data=chunk,
            headers={
                "Content-Length": str(len(chunk)),
                "Content-Range": f"bytes {start}-{end - 1}/{total}",
            },
            timeout=120,
        )
        _raise_for_status(res, f"Chunked upload failed at byte {start}")
        last_data = res.json() if res.content else {}
        start = end

    return last_data
