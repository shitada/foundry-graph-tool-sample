"""Async Microsoft Graph v1.0 HTTP client."""

from __future__ import annotations

from typing import Any

import httpx

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"


class GraphAPIError(RuntimeError):
    """Raised when Microsoft Graph API returns an HTTP error."""

    def __init__(self, status_code: int, message: str, path: str) -> None:
        super().__init__(f"Graph API error ({status_code}) on {path}: {message}")
        self.status_code = status_code
        self.message = message
        self.path = path


class GraphClient:
    """Thin async client for calling Microsoft Graph REST API with a delegated bearer token."""

    def __init__(self, access_token: str, timeout: float = 30.0) -> None:
        self._access_token = access_token
        self._timeout = timeout

    def _headers(self, extra: dict[str, str] | None = None) -> dict[str, str]:
        headers = {
            "Authorization": f"Bearer {self._access_token}",
            "Accept": "application/json",
        }
        if extra:
            headers.update(extra)
        return headers

    @staticmethod
    def _extract_error(response: httpx.Response) -> str:
        try:
            payload = response.json()
            err = payload.get("error")
            if isinstance(err, dict):
                code = err.get("code", "")
                msg = err.get("message", "")
                return f"{code}: {msg}".strip(": ")
        except ValueError:
            return response.text[:500] or response.reason_phrase
        return response.text[:500] or response.reason_phrase

    async def get_json(
        self,
        path: str,
        params: dict[str, Any] | None = None,
        headers: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        url = path if path.startswith("https://") else f"{GRAPH_BASE_URL}{path}"
        async with httpx.AsyncClient(timeout=self._timeout) as client:
            response = await client.get(url, params=params, headers=self._headers(headers))
        if response.status_code >= 400:
            raise GraphAPIError(response.status_code, self._extract_error(response), path)
        return response.json()

    async def get_text(
        self,
        path: str,
        params: dict[str, Any] | None = None,
        headers: dict[str, str] | None = None,
    ) -> str:
        url = path if path.startswith("https://") else f"{GRAPH_BASE_URL}{path}"
        merged_headers = {"Accept": "*/*"}
        if headers:
            merged_headers.update(headers)
        async with httpx.AsyncClient(timeout=self._timeout, follow_redirects=True) as client:
            response = await client.get(url, params=params, headers=self._headers(merged_headers))
        if response.status_code >= 400:
            raise GraphAPIError(response.status_code, self._extract_error(response), path)
        return response.text

    async def put_text(
        self,
        path: str,
        content: str,
        content_type: str = "text/markdown; charset=utf-8",
    ) -> dict[str, Any]:
        url = path if path.startswith("https://") else f"{GRAPH_BASE_URL}{path}"
        headers = self._headers({"Content-Type": content_type})
        async with httpx.AsyncClient(timeout=self._timeout) as client:
            response = await client.put(url, content=content.encode("utf-8"), headers=headers)
        if response.status_code >= 400:
            raise GraphAPIError(response.status_code, self._extract_error(response), path)
        return response.json()
