"""App configuration, loaded from environment variables (.env in dev, real
env vars / a systemd EnvironmentFile in production).

Nothing about the SharePoint site is hardcoded here — the target site is
still being provisioned, so every value comes from the environment with
no site-specific fallback. `SHAREPOINT_LIBRARY` and `SHAREPOINT_BASE_PATH`
get sensible generic defaults (a plain document library, folder tree
starting at the library root) since this is a dedicated site with nothing
else on it.
"""

import json
import logging
import os
from dataclasses import dataclass, field

from dotenv import load_dotenv

load_dotenv()

logger = logging.getLogger("monday_onedrive_sync")


def _required(name: str) -> str:
    value = os.environ.get(name, "")
    if not value:
        # Don't hard-crash at import time (e.g. running tests without
        # secrets set) — callers that actually need it will fail loudly.
        logger.warning("Missing required env var: %s", name)
    return value


def _parse_board_column_config() -> dict:
    raw = os.environ.get("BOARD_COLUMN_CONFIG", "{}")
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        logger.warning("BOARD_COLUMN_CONFIG is not valid JSON — ignoring it (%s)", exc)
        return {}


@dataclass(frozen=True)
class AzureSettings:
    tenant_id: str = field(default_factory=lambda: _required("AZURE_TENANT_ID"))
    client_id: str = field(default_factory=lambda: _required("AZURE_CLIENT_ID"))
    client_secret: str = field(default_factory=lambda: _required("AZURE_CLIENT_SECRET"))


@dataclass(frozen=True)
class SharePointSettings:
    # Full site URL, e.g. https://yourtenant.sharepoint.com/sites/MondaySync
    # Not hardcoded/defaulted — the dedicated site isn't provisioned yet.
    site_url: str = field(default_factory=lambda: _required("SHAREPOINT_SITE_URL"))
    library: str = field(default_factory=lambda: os.environ.get("SHAREPOINT_LIBRARY", "Documents"))
    # Empty = folder tree starts at the library root. Only needed as a
    # non-empty value if this site is ever shared with other content.
    base_path: str = field(default_factory=lambda: os.environ.get("SHAREPOINT_BASE_PATH", ""))
    # Optional shortcut: if you already know the Graph site ID, set this
    # to skip resolving it from site_url at startup.
    site_id: str = field(default_factory=lambda: os.environ.get("SHAREPOINT_SITE_ID", ""))


@dataclass(frozen=True)
class MondaySettings:
    api_token: str = field(default_factory=lambda: _required("MONDAY_API_TOKEN"))
    api_url: str = field(default_factory=lambda: os.environ.get("MONDAY_API_URL", "https://api.monday.com/v2"))


@dataclass(frozen=True)
class ColumnSettings:
    default_onedrive_column_id: str = field(default_factory=lambda: os.environ.get("DEFAULT_ONEDRIVE_COLUMN_ID", "link_mm5pjss5"))
    default_file_column_id: str = field(default_factory=lambda: os.environ.get("DEFAULT_FILE_COLUMN_ID", ""))
    board_overrides: dict = field(default_factory=_parse_board_column_config)

    def for_board(self, board_id) -> dict:
        override = self.board_overrides.get(str(board_id), {})
        return {
            "onedrive_column_id": override.get("oneDriveColumnId") or self.default_onedrive_column_id,
            "file_column_id": override.get("fileColumnId") or self.default_file_column_id or None,
        }


@dataclass(frozen=True)
class WebhookSettings:
    # monday's generic "Webhooks" automation integration doesn't sign its
    # requests, so the endpoint path itself carries a shared secret:
    # POST /webhook/upload/<secret>. Treat this like a password — put it
    # in the automation's webhook URL, don't commit it anywhere public.
    secret: str = field(default_factory=lambda: _required("WEBHOOK_SECRET"))


@dataclass(frozen=True)
class Settings:
    port: int = field(default_factory=lambda: int(os.environ.get("PORT", "8080")))
    log_file: str = field(default_factory=lambda: os.environ.get("LOG_FILE", "logs/app.log"))
    azure: AzureSettings = field(default_factory=AzureSettings)
    sharepoint: SharePointSettings = field(default_factory=SharePointSettings)
    monday: MondaySettings = field(default_factory=MondaySettings)
    columns: ColumnSettings = field(default_factory=ColumnSettings)
    webhook: WebhookSettings = field(default_factory=WebhookSettings)


settings = Settings()
