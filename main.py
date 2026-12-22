"""FastAPI entry point: a single webhook endpoint monday.com calls when
the "Upload to OneDrive" button is clicked on an item.

Run directly for local dev:  uvicorn main:app --reload --port 8080
Run in production via gunicorn + the systemd unit (see README).
"""

import logging

from fastapi import FastAPI, Request
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import JSONResponse

from config import settings
from logging_config import get_logger, log_event, setup_logging
from monday_client import extract_button_click_fields
from sync_service import process_button_click

setup_logging(settings.log_file)
log = get_logger(__name__)

app = FastAPI(title="monday-onedrive-sync")


@app.get("/healthz")
def healthz():
    return {"ok": True}


@app.post("/webhook/upload/{secret}")
async def webhook_upload(secret: str, request: Request):
    # monday's generic Webhooks integration doesn't sign its requests, so
    # the URL's secret path segment is what stands in for auth here. Wrong
    # secret -> 404, not 401/403, so as not to confirm the endpoint exists.
    if secret != settings.webhook.secret:
        log_event(log, logging.WARNING, "Webhook called with wrong secret", remote_addr=request.client.host if request.client else None)
        return JSONResponse(status_code=404, content={"detail": "Not found"})

    try:
        payload = await request.json()
    except Exception:
        log_event(log, logging.WARNING, "Webhook called with non-JSON body")
        return JSONResponse(status_code=400, content={"success": False, "message": "Expected JSON body"})

    # --- Challenge/verification handshake ---
    # monday sends {"challenge": "..."} once when a webhook subscription
    # is created (via the `create_webhook` mutation, or when an
    # Automations "Webhooks" integration recipe is turned on) to confirm
    # the endpoint is live. Echo it back verbatim, don't treat it as a
    # real event.
    if "challenge" in payload:
        log_event(log, logging.INFO, "Webhook challenge received, echoing back")
        return JSONResponse(status_code=200, content={"challenge": payload["challenge"]})

    # Always log the raw payload — this is what you check on the first
    # real button click to confirm field names (see monday_client.py).
    log_event(log, logging.INFO, "Webhook payload received", payload=payload)

    item_id, board_id = extract_button_click_fields(payload)
    if not item_id:
        log_event(log, logging.ERROR, "Could not find an item ID in the webhook payload — see raw payload above")
        return JSONResponse(
            status_code=422,
            content={
                "success": False,
                "message": "Could not find an item ID in the payload. Check logs/app.log for the raw "
                "payload and update extract_button_click_fields() in monday_client.py to match.",
            },
        )

    try:
        # process_button_click is synchronous (requests, msal — see
        # graph_client.py for why) and can take several seconds for
        # multiple files, so it's offloaded to FastAPI's thread pool
        # rather than run directly in this coroutine, which would
        # otherwise block the event loop for the whole upload.
        result = await run_in_threadpool(process_button_click, item_id, board_id)
    except Exception as exc:
        log_event(log, logging.ERROR, "Upload failed", item_id=item_id, board_id=board_id, error=str(exc))
        return JSONResponse(status_code=500, content={"success": False, "message": str(exc) or "Unexpected error"})

    # 200 for full success, 207 for partial (some files failed) so the
    # automation's run history in monday reflects it accurately — that
    # run log is the "feedback" the user sees, there's no client-side
    # toast in this server-to-server model.
    status_code = 200 if result["success"] else 207
    return JSONResponse(status_code=status_code, content=result)
