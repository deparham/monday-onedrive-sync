# monday-onedrive-sync

A self-hosted Python service that syncs a monday.com board to SharePoint,
in two parts:

1. **Per-item files** → a folder structure:
   ```
   <SHAREPOINT_BASE_PATH or library root>/<Board Name>/<Item Name>/
   ```
2. **The whole board** → a single always-current `.xlsx` snapshot (every
   item, every column's value, every update) uploaded next to the item
   folders: `<Board Name>/<Board Name> - Export.xlsx`

Sync is **manual and on-demand only** — nothing runs on item creation,
rename, or file upload automatically. Both parts run together, triggered
by clicking a native monday.com **Button column** on an item, which fires
an **Automation recipe** that sends a webhook to this service. No Power
Automate, no monday code (that's Node-only) — just this service talking
to Microsoft Graph and the monday.com API directly.

## Trigger model

```
[Button column click] -> [monday Automation recipe] -> webhook POST -> this service
                                                                          |
                                                                          v
                                    ensure folders -> upload new files -> write back link column
                                                                          |
                                                                          v
                                          re-export whole board -> upload .xlsx to SharePoint
```

There's no custom monday app and no client-side code running inside
monday's UI — the button is monday's built-in native column type, and the
"send a webhook on click" wiring lives entirely in an Automation recipe.
That also means there's no toast/notification on click; feedback surfaces
in the **Automation's run history** in monday (success/failed runs),
driven by this service's HTTP status code.

The board export piggybacks on this same button rather than having its
own trigger — see the note in `sync_service.py` and `board_export.py` for
the tradeoff that comes with that (the whole board re-exports on *every*
item click, not just when its contents actually change).

## The webhook payload shape

**Confirmed against a real button click** (see the comment at the top of
`extract_button_click_fields()` in [monday_client.py](monday_client.py))
— when wired up via the `create_webhook` mutation with
`event: change_specific_column_value`, the real payload is
`{"event": {"pulseId": ..., "boardId": ..., "pulseName": ..., ...}}`,
which the code already handles. If you instead wire the button through
monday's no-code Automations "Webhooks" integration (a different setup
path, see step 3 below), the body shape depends on what you configure
there — check `logs/app.log` for the `"Webhook payload received"` line on
your first real click and adjust if needed.

## Project structure

| File | Purpose |
|---|---|
| [main.py](main.py) | FastAPI app: `POST /webhook/upload/{secret}`, challenge handshake, `GET /healthz` |
| [config.py](config.py) | Env-var-driven settings — nothing SharePoint-related is hardcoded/defaulted, since the site isn't provisioned yet |
| [graph_client.py](graph_client.py) | Azure AD auth (`msal`) + all SharePoint/Graph calls (resolve site/drive, ensure folders idempotently, list files, upload small + chunked large files) |
| [monday_client.py](monday_client.py) | monday.com GraphQL calls (`requests`) + the webhook payload field extraction described above |
| [sync_service.py](sync_service.py) | The actual ensure-board-folder → ensure-item-folder → upload-new-files → write-back-column → re-export-board flow |
| [board_export.py](board_export.py) | Pulls every item/column/update for a board (paginated) and builds + uploads the `.xlsx` snapshot |
| [utils.py](utils.py) | Name sanitization + collision disambiguation, per-item lock |
| [logging_config.py](logging_config.py) | File + stdout logging setup |
| [requirements.txt](requirements.txt) | Pinned dependencies |
| [monday-onedrive-sync.service](monday-onedrive-sync.service) | systemd unit template |
| [nginx.conf.example](nginx.conf.example) | Reverse-proxy/TLS-termination config template |

## Setup

### 1. Azure AD app registration (Microsoft Graph)

1. Azure Portal → **Azure Active Directory → App registrations → New
   registration**. Any name (e.g. `monday-onedrive-sync`). Single tenant.
2. **API permissions → Add a permission → Microsoft Graph → Application
   permissions**, add:
   - `Sites.ReadWrite.All`
   - `Files.ReadWrite.All`
   Then **Grant admin consent** for your tenant (application permissions
   don't work without this).
3. **Certificates & secrets → New client secret**. Copy the value
   immediately — it's shown once.
4. From the app's **Overview** page, note:
   - **Application (client) ID** → `AZURE_CLIENT_ID`
   - **Directory (tenant) ID** → `AZURE_TENANT_ID`
   - The client secret value → `AZURE_CLIENT_SECRET`

### 2. SharePoint site

Once the dedicated site is provisioned, set:
- `SHAREPOINT_SITE_URL` — full URL, e.g. `https://yourtenant.sharepoint.com/sites/YourSiteName`
- `SHAREPOINT_LIBRARY` — document library display name (defaults to `Documents`)
- `SHAREPOINT_BASE_PATH` — leave empty to start the folder tree at the library root

If you'd rather skip the site-URL → site-ID resolution at startup, set
`SHAREPOINT_SITE_ID` directly (find it via Graph Explorer:
`GET /sites/{hostname}:/sites/{site-name}`).

### 3. monday.com

1. **API token**: Admin → API in your monday.com account → `MONDAY_API_TOKEN`.
2. **Button column**: add monday's native **Button** column type to the
   board(s) this should run on (Column settings → Add column → Button).
3. **OneDrive Folder link column**: if a board doesn't already have one,
   the service creates it automatically on first successful run — no
   setup needed, but you can pre-create a Link column and put its ID in
   `DEFAULT_ONEDRIVE_COLUMN_ID` / `BOARD_COLUMN_CONFIG` if you want a
   specific ID or title.
4. **Wire the button to this service** — two ways, pick one:

   **Option A — Automation recipe with the built-in Webhooks integration (no-code)**
   - Automations → Create custom automation → trigger: *when button is
     clicked* on your button column → action: *Integrations → Webhooks →
     send webhook*.
   - Set the URL to `https://your-domain-here.com/webhook/upload/<WEBHOOK_SECRET>`.
   - In the body/fields the recipe builder lets you configure, include the
     item ID and board ID explicitly (labeled something like "Item ID" /
     "Board ID" in the pill picker) — whatever keys you end up with are
     what you'll confirm/adjust in `extract_button_click_fields()`.

   **Option B — `create_webhook` GraphQL mutation (more predictable payload)**
   ```graphql
   mutation {
     create_webhook(
       board_id: YOUR_BOARD_ID
       url: "https://your-domain-here.com/webhook/upload/YOUR_WEBHOOK_SECRET"
       event: change_column_value
       config: "{\"columnId\":\"YOUR_BUTTON_COLUMN_ID\"}"
     ) { id }
   }
   ```
   Run this once (via the API playground or a one-off script) after the
   service is deployed and reachable — monday immediately sends the
   challenge handshake to the URL, which this service must be live to
   answer. This path's payload is monday's documented `change_column_value`
   webhook shape (`event.pulseId`, `event.boardId`, `event.pulseName`,
   ...), which `extract_button_click_fields()` already tries first —
   still confirm it against a real click before trusting it blindly.

Either way: the **first** call to the URL (whichever option) is monday's
challenge handshake — this service must already be deployed and reachable
over HTTPS before you turn the recipe/webhook on, or the handshake fails
and the subscription doesn't get created.

### 4. Environment variables

Copy `.env.example` to `.env` and fill in real values. In production,
prefer real environment variables (the systemd unit's `EnvironmentFile=`)
over shipping a loose `.env` file with production secrets in it.

| Variable | Purpose |
|---|---|
| `AZURE_TENANT_ID`, `AZURE_CLIENT_ID`, `AZURE_CLIENT_SECRET` | Graph app-only auth |
| `SHAREPOINT_SITE_URL`, `SHAREPOINT_LIBRARY`, `SHAREPOINT_BASE_PATH` | Where folders get created — no defaults, fill in once the site exists |
| `SHAREPOINT_SITE_ID` | Optional shortcut to skip resolving the site ID from the URL |
| `MONDAY_API_TOKEN` | monday GraphQL API auth |
| `WEBHOOK_SECRET` | Shared secret embedded in the webhook URL path (monday's generic webhook integration doesn't sign requests, so this is the substitute) |
| `DEFAULT_ONEDRIVE_COLUMN_ID` | Link column ID to reuse/create (defaults to `link_mm5pjss5`) |
| `DEFAULT_FILE_COLUMN_ID` | If set, only files in this specific file column are synced; if blank, every file attached anywhere on the item is synced |
| `BOARD_COLUMN_CONFIG` | JSON map for per-board column-ID overrides |
| `LOG_FILE` | Path to the rotating log file (defaults to `logs/app.log`) |
| `PORT` | Local port the app listens on (defaults to `8080`; nginx proxies to this) |

## Deployment (your VM)

monday's webhook call needs a public **HTTPS** endpoint — that's on you
to provide, since this is self-hosted. Below is systemd + Nginx +
Certbot; swap in Docker/Caddy/a tunnel service if you'd rather.

Requires **Python 3.10+** (the code uses `X | None` union-type syntax).

### Install

```bash
sudo apt-get update && sudo apt-get install -y python3.11 python3.11-venv nginx
cd /opt
sudo git clone <this-repo-or-copy-the-files> monday-onedrive-sync
cd monday-onedrive-sync
python3.11 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env   # fill in real values
```

### Run it as a service (systemd)

```bash
sudo cp monday-onedrive-sync.service /etc/systemd/system/
sudo systemctl daemon-reload
sudo systemctl enable --now monday-onedrive-sync
sudo systemctl status monday-onedrive-sync
journalctl -u monday-onedrive-sync -f   # tail logs live
```

Edit the `User`/`WorkingDirectory`/paths in
[monday-onedrive-sync.service](monday-onedrive-sync.service) first if
your deploy path or user differs from `/opt/monday-onedrive-sync` /
`www-data`.

> **On the in-memory per-item lock and Graph token cache**: both live in
> process memory (see the comments in `utils.py` / `graph_client.py`).
> With `--workers 2` (or more) each worker has its own copy — that's
> fine, since real duplicate-prevention comes from Graph's own idempotent
> folder creation and the existing-filename check, not from the lock. If
> you want the lock to cover all workers, run a single worker (this
> app's click volume doesn't need more) or swap it for a Redis-backed
> lock.

### Reverse proxy (Nginx) + TLS

```bash
sudo cp nginx.conf.example /etc/nginx/sites-available/monday-onedrive-sync
# edit your-domain-here.com -> your real domain first
sudo ln -s /etc/nginx/sites-available/monday-onedrive-sync /etc/nginx/sites-enabled/
sudo nginx -t && sudo systemctl reload nginx
sudo apt-get install -y certbot python3-certbot-nginx
sudo certbot --nginx -d your-domain-here.com
```

Certbot rewrites the Nginx config to redirect port 80 → 443 and installs
the cert (and handles renewal). No static public IP / can't port-forward
443? Use a tunnel service (Cloudflare Tunnel, ngrok) pointed at
`127.0.0.1:8080` instead, and use the tunnel's HTTPS URL wherever this
doc says `your-domain-here.com`.

Once live, point monday's webhook (Option A or B in Setup step 3) at
`https://your-domain-here.com/webhook/upload/<WEBHOOK_SECRET>`.

### Updating

```bash
cd /opt/monday-onedrive-sync
git pull   # or copy new files over
source .venv/bin/activate
pip install -r requirements.txt
sudo systemctl restart monday-onedrive-sync
```

## Design decisions worth knowing about

- **Sync (`requests`), not async (`httpx`)**: each webhook call handles
  exactly one item, running a straight sequence of API calls with no
  fan-out to gain from concurrency — so there's nothing async buys here.
  Staying sync also matches `msal` (which is sync-only). The route handler
  itself is still `async def` (needed to `await request.json()`), but the
  one call into synchronous code — `process_button_click()` — is offloaded
  via `run_in_threadpool` so a slow multi-file upload doesn't block that
  worker's event loop for other requests.
- **Webhook auth via URL secret, not payload signing**: monday's generic
  webhook mechanisms don't sign requests the way a registered app's
  session token does, so `WEBHOOK_SECRET` embedded in the URL path is the
  practical substitute. Treat it like a password.
- **Column ID configurability**: rather than hardcoding
  `link_mm5pjss5`, the OneDrive-link column ID (and optional
  file-column-to-watch) is resolved per board via `BOARD_COLUMN_CONFIG`,
  falling back to `DEFAULT_ONEDRIVE_COLUMN_ID`.
- **Folder idempotency**: folder creation uses
  `@microsoft.graph.conflictBehavior: fail` plus a fetch-on-409 fallback,
  so "already exists" is treated as success. Safe under concurrent/
  double-fired webhook deliveries since it relies on Graph's own atomic
  conflict detection, not a check-then-create race.
- **File conflict handling**: `@microsoft.graph.conflictBehavior: replace`.
  The orchestrator first skips any file whose name is already present in
  the target folder (so a normal re-click doesn't re-upload anything);
  `replace` is the fallback for the rare race where a re-attached file
  with the same name should overwrite rather than pile up as
  `file (1).pdf`. Switch to `rename` in `graph_client.upload_file` if you'd
  rather always keep both versions.
- **Name collisions**: two items with the same sanitized title on the
  same board — the second one to sync gets `Name (itemId)` instead of
  reusing the first item's folder. Ownership is tracked via whether the
  item already has a value in its OneDrive Folder column ("have I synced
  before"), not by re-deriving it from the current title, so a later
  rename doesn't orphan an existing folder.
- **Feedback surface**: since there's no client-side code running inside
  monday anymore, there's no toast. HTTP status codes (200 success, 207
  partial, 4xx/5xx failure) drive what shows up in the Automation's run
  history in monday — that's where you check outcomes now.
- **Board export piggybacks on the per-item button** rather than getting
  its own trigger — a deliberate tradeoff (see [board_export.py](board_export.py))
  to avoid wiring up a second monday button/webhook. The cost is that the
  whole board (every item, every column, every update — paginated via
  `items_page`/`next_items_page`) gets re-*fetched* on *every* single item
  click, not just when the board's contents actually change. Fine at
  normal click volume; if the board grows large or gets clicked very
  frequently, this fetch is the first thing that'll show up as slow,
  since it's the expensive part of the request.
- **Board export only re-uploads when something changed**: the fetched
  data is hashed and compared against the hash from the last export
  (stored per-board under `logs/export_state/`, not in-process memory —
  needs to survive a restart and be shared across gunicorn workers). An
  identical board skips the `.xlsx` rebuild and upload entirely — no
  pointless new SharePoint file version on every click. When it does
  change, the `.xlsx` always replaces the same filename (one current
  snapshot, not a history per click) — same `conflictBehavior: replace`
  reasoning as file uploads.
- **Board export failure doesn't roll back the per-item work**: they're
  reported as separate outcomes in the response (`failed`/`uploadedCount`
  for the file sync, `boardExport.success`/`boardExport.error` for the
  export) so a transient failure in one doesn't make the other look
  broken. Overall `success` is `true` only if both succeeded.

## Local development

```bash
python3.11 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env   # fill in real values
uvicorn main:app --reload --port 8080
```

Point a tunnel (`ngrok http 8080`) at your local instance and use its
HTTPS URL as the webhook target while iterating — monday needs to reach
the endpoint from the internet even during dev, both for the challenge
handshake and real clicks.
