"""MSAL OAuth2 delegated authentication manager for Microsoft Graph."""

from __future__ import annotations

import secrets
from dataclasses import dataclass, field
from typing import Any

import msal

from app.config import Settings


@dataclass
class UserSession:
    session_id: str
    cache: msal.SerializableTokenCache = field(default_factory=msal.SerializableTokenCache)
    flow: dict[str, Any] | None = None
    user_name: str | None = None
    user_principal_name: str | None = None
    conversation_id: str | None = None


class AuthManager:
    """In-memory session & MSAL delegated token manager.

    Suitable for single-replica sample / verification workloads on localhost or Container Apps.
    """

    def __init__(self, settings: Settings) -> None:
        self._settings = settings
        self._sessions: dict[str, UserSession] = {}

    def get_or_create_session(self, session_id: str | None) -> UserSession:
        if session_id and session_id in self._sessions:
            return self._sessions[session_id]
        new_id = secrets.token_urlsafe(24)
        session = UserSession(session_id=new_id)
        self._sessions[new_id] = session
        return session

    def _build_msal_app(self, cache: msal.SerializableTokenCache) -> msal.ConfidentialClientApplication:
        return msal.ConfidentialClientApplication(
            client_id=self._settings.entra_client_id,
            client_credential=self._settings.entra_client_secret,
            authority=self._settings.authority,
            token_cache=cache,
        )

    def start_auth_flow(self, session: UserSession) -> str:
        if not self._settings.is_oauth_configured:
            raise RuntimeError(
                "Entra ID OAuth is not configured. Set ENTRA_TENANT_ID, ENTRA_CLIENT_ID, and ENTRA_CLIENT_SECRET."
            )
        app = self._build_msal_app(session.cache)
        flow = app.initiate_auth_code_flow(
            scopes=list(self._settings.graph_scopes),
            redirect_uri=self._settings.entra_redirect_uri,
        )
        if "auth_uri" not in flow:
            raise RuntimeError(f"Failed to initiate auth flow: {flow}")
        session.flow = flow
        return str(flow["auth_uri"])

    def complete_auth_flow(self, session: UserSession, query_params: dict[str, str]) -> dict[str, Any]:
        if not session.flow:
            raise RuntimeError("No active login flow found for this session.")
        app = self._build_msal_app(session.cache)
        result = app.acquire_token_by_auth_code_flow(session.flow, query_params)
        session.flow = None
        if "access_token" not in result:
            error_desc = result.get("error_description") or result.get("error") or "Unknown auth error"
            raise RuntimeError(f"Entra ID sign-in failed: {error_desc}")

        claims = result.get("id_token_claims") or {}
        session.user_name = claims.get("name") or claims.get("preferred_username")
        session.user_principal_name = claims.get("preferred_username") or claims.get("upn")
        return result

    def get_access_token(self, session: UserSession) -> str | None:
        if self._settings.graph_access_token:
            return self._settings.graph_access_token

        if not self._settings.is_oauth_configured:
            return None

        app = self._build_msal_app(session.cache)
        accounts = app.get_accounts()
        if not accounts:
            return None

        result = app.acquire_token_silent(
            scopes=list(self._settings.graph_scopes),
            account=accounts[0],
        )
        if result and "access_token" in result:
            return str(result["access_token"])
        return None

    def logout(self, session_id: str | None) -> None:
        if session_id and session_id in self._sessions:
            del self._sessions[session_id]

    def get_status(self, session: UserSession) -> dict[str, Any]:
        token = self.get_access_token(session)
        if self._settings.mock_mode:
            mode = "mock"
        elif self._settings.graph_access_token:
            mode = "static_token"
        elif self._settings.is_oauth_configured:
            mode = "oauth"
        else:
            mode = "unconfigured"

        return {
            "authenticated": bool(token) or self._settings.mock_mode,
            "mode": mode,
            "user_name": session.user_name or ("Static Token User" if self._settings.graph_access_token else None),
            "user_principal_name": session.user_principal_name,
            "oauth_configured": self._settings.is_oauth_configured,
            "foundry_configured": self._settings.is_foundry_configured,
            "mock_mode": self._settings.mock_mode,
            "scopes": list(self._settings.graph_scopes),
        }
