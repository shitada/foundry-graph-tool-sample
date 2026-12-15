"""Application configuration loaded from environment variables."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from functools import lru_cache

from dotenv import load_dotenv

load_dotenv()

GRAPH_SCOPES: tuple[str, ...] = (
    "User.Read",
    "Calendars.Read",
    "Chat.Read",
    "Channel.ReadBasic.All",
    "ChannelMessage.Read.All",
    "Team.ReadBasic.All",
    "OnlineMeetings.Read",
    "OnlineMeetingTranscript.Read.All",
    "Files.Read.All",
    "Files.ReadWrite.All",
    "Sites.Read.All",
)

# Minimal scopes used when only testing calendar + OneDrive without admin consent on Teams/Transcripts
MINIMAL_TEST_SCOPES: tuple[str, ...] = (
    "User.Read",
    "Calendars.Read",
    "Files.Read.All",
)


def _parse_bool(value: str | None, default: bool = False) -> bool:
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


@dataclass(frozen=True)
class Settings:
    foundry_project_endpoint: str = ""
    foundry_model_deployment: str = "gpt-4.1-mini"
    foundry_agent_name: str = "graph-daily-report-agent"

    azure_subscription_id: str = ""
    entra_tenant_id: str = ""
    entra_client_id: str = ""
    entra_client_secret: str = ""
    entra_redirect_uri: str = "http://localhost:8000/auth/callback"
    graph_scopes: tuple[str, ...] = field(default_factory=lambda: GRAPH_SCOPES)

    graph_access_token: str = ""
    mock_mode: bool = False
    session_secret: str = "change-me-for-local-dev"

    @property
    def authority(self) -> str:
        return f"https://login.microsoftonline.com/{self.entra_tenant_id}"

    @property
    def is_oauth_configured(self) -> bool:
        return bool(self.entra_tenant_id and self.entra_client_id and self.entra_client_secret)

    @property
    def is_foundry_configured(self) -> bool:
        return bool(self.foundry_project_endpoint and self.foundry_agent_name)


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    raw_scopes = os.getenv("GRAPH_SCOPES", "").strip()
    scopes = (
        tuple(s.strip() for s in raw_scopes.split(",") if s.strip())
        if raw_scopes
        else GRAPH_SCOPES
    )
    return Settings(
        foundry_project_endpoint=os.getenv("FOUNDRY_PROJECT_ENDPOINT", "").strip(),
        foundry_model_deployment=os.getenv("FOUNDRY_MODEL_DEPLOYMENT", "gpt-4.1-mini").strip(),
        foundry_agent_name=os.getenv("FOUNDRY_AGENT_NAME", "graph-daily-report-agent").strip(),
        azure_subscription_id=os.getenv("AZURE_SUBSCRIPTION_ID", "").strip(),
        entra_tenant_id=os.getenv("ENTRA_TENANT_ID", "").strip(),
        entra_client_id=os.getenv("ENTRA_CLIENT_ID", "").strip(),
        entra_client_secret=os.getenv("ENTRA_CLIENT_SECRET", "").strip(),
        entra_redirect_uri=os.getenv(
            "ENTRA_REDIRECT_URI", "http://localhost:8000/auth/callback"
        ).strip(),
        graph_scopes=scopes,
        graph_access_token=os.getenv("GRAPH_ACCESS_TOKEN", "").strip(),
        mock_mode=_parse_bool(os.getenv("MOCK_MODE"), default=False),
        session_secret=os.getenv("SESSION_SECRET", "change-me-for-local-dev").strip(),
    )
