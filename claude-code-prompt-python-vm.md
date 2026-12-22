Build a Python web service that runs on my own VM and syncs job folders between monday.com and a SharePoint document library, triggered by a manual "Upload to OneDrive" button on each monday.com item. No Power Automate, no monday code — this is a self-hosted service I run myself.

## Context

**SharePoint target:**
- A **dedicated SharePoint site** created specifically for this integration (separate from any other client-facing sites). The site URL, document library name, and base folder path must all be configurable via environment variables — don't hardcode any of them, since the site is still being provisioned and its exact URL/library name isn't finalized yet.
- Suggested env vars: `SHAREPOINT_SITE_URL`, `SHAREPOINT_LIBRARY` (default `Documents` if unset), `SHAREPOINT_BASE_PATH` (default empty string / library root if unset, so the folder structure below can start right at the library root rather than requiring a nested `Internal/Monday.com/` path — that nesting was only needed when sharing a site with other content).

**Folder structure to maintain (relative to `SHAREPOINT_BASE_PATH`, or library root if unset):**
```
<base path>/
  <Board Name>/
    <Item Name>/
      (uploaded files land here)
```

**monday.com:**
- Multiple boards; app should work generically across any board, not hardcoded to one.
- Existing "OneDrive Folder" Link column, column ID `link_mm5pjss5` on at least one board — reuse this pattern, make the column ID configurable per board via a config file or env var.

## Trigger model

- **Manual only** — triggered by a button click on a monday.com item, not automatic on item creation/rename/upload.
- monday.com needs to call this service over the internet when the button is clicked, so the service needs a public HTTPS endpoint. Since this runs on my own VM, that means I'll need to handle port forwarding/reverse proxy/TLS myself — call this out clearly in the README as something I need to set up (e.g. via nginx + Let's Encrypt, or a tunnel service if I don't have a static public IP), don't assume it's already solved.

## What the service needs to do

### 1. Webhook endpoint for the button click
- A single HTTP endpoint (e.g. `POST /webhook/upload`) that monday.com calls when the "Upload to OneDrive" button is clicked on an item.
- Handle monday.com's webhook verification/challenge handshake on setup (monday.com sends a `challenge` field on first connection — echo it back as `{"challenge": "..."}` with a 200, same pattern regardless of framework).
- Parse the incoming payload for item ID, board ID, item name, board name (verify actual field names against a real test payload rather than assuming — monday.com's button-column webhook payload shape should be confirmed empirically, same lesson learned from the Power Automate build).

### 2. Core sync logic
On receiving a valid button-click event:
1. Sanitize the board name and item name for use as folder names (strip `" * : < > ? / \ |`, trim leading/trailing spaces and periods).
2. Check whether a board-level folder exists under `Internal/Monday.com/`; create it if not.
3. Check whether an item-level folder exists inside the board folder; create it if not.
4. Query monday.com's API for any files attached to the item (Files column or a configurable column ID).
5. For each file not already in the SharePoint folder (check by filename), download it from monday.com (via the asset's `public_url`) and upload it to the item's SharePoint folder via Graph API.
6. Write/update the item's "OneDrive Folder" column with a link to the folder.
7. Return a clear success/failure response so monday.com's button UI can show appropriate feedback.

### 3. Idempotency
- Re-clicking the button on an already-synced item should not error, duplicate folders, or re-upload files that are already present — check-before-create/upload throughout.

## Technical requirements

- **Language/framework**: Python, using **FastAPI** or **Flask** for the webhook endpoint (pick one, FastAPI preferred for built-in async and request validation).
- **Auth to Microsoft Graph**: use `msal` (Microsoft's official Python auth library) for client-credentials flow against an Azure AD app registration — application permissions `Sites.ReadWrite.All` and `Files.ReadWrite.All`. Cache tokens in memory, refresh only when expired.
- **Auth to monday.com**: API token via environment variable, GraphQL requests to `https://api.monday.com/v2` using the `requests` library.
- **Config/secrets**: all credentials (Azure client ID/secret/tenant ID, monday.com API token, SharePoint site ID) via environment variables or a `.env` file (use `python-dotenv`), never hardcoded. Provide a `.env.example` template.
- **Running as a service**: include a systemd unit file (or equivalent) so this runs persistently on the VM and restarts on failure/reboot, not just `python app.py` in a terminal session.
- **Logging**: proper structured logging (Python's `logging` module) to a file, with enough detail per request to debug failures after the fact (item ID, operation, timestamps, errors).
- **HTTPS**: the app itself can run plain HTTP internally; document that it should sit behind a reverse proxy (nginx) handling TLS termination, rather than trying to handle certificates inside the Python app itself.
- **Public domain**: not finalized yet — don't hardcode any domain/URL into config files or examples. Use a placeholder like `your-domain-here.com` throughout the README and nginx example config, clearly marked as something to fill in once the domain is decided. The webhook endpoint path (e.g. `/webhook/upload`) should be the only fixed part monday.com's button config needs, appended to whatever domain is chosen later.

## Deliverables

1. Project structure: `app.py` (or `main.py`), a `graph_client.py` module (Graph API auth + folder/file operations), a `monday_client.py` module (GraphQL helpers), `config.py` or `.env.example`.
2. `requirements.txt` with pinned versions.
3. A systemd service file template.
4. An nginx reverse-proxy config example (HTTPS termination, proxy to the local Python port).
5. A README covering: Azure AD app registration steps + permissions needed, monday.com button-column setup instructions (what to configure in the Developer Center to point the button at this endpoint), environment variables required, and how to deploy/run this on a fresh VM (systemd + nginx setup steps).

The SharePoint site URL/library/base path and the public domain are all intentionally left as configuration (env vars / `.env` values), not hardcoded — I'll fill those in once the new SharePoint site and domain are finalized. Ask me only for the Azure AD tenant ID if you need a concrete example value; everything else should stay a placeholder in the code and docs.
