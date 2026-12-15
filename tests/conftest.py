"""Shared pytest fixtures and fake Microsoft Graph client."""

from __future__ import annotations

from typing import Any

import pytest


class FakeGraphClient:
    """In-memory stub matching GraphClient's async interface."""

    def __init__(
        self,
        json_responses: dict[str, dict[str, Any]] | None = None,
        text_responses: dict[str, str] | None = None,
        put_responses: dict[str, dict[str, Any]] | None = None,
    ) -> None:
        self.json_responses = json_responses or {}
        self.text_responses = text_responses or {}
        self.put_responses = put_responses or {}
        self.calls: list[tuple[str, str, Any]] = []

    async def get_json(
        self,
        path: str,
        params: dict[str, Any] | None = None,
        headers: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        self.calls.append(("GET_JSON", path, params))
        if path not in self.json_responses:
            raise AssertionError(f"Unexpected GET_JSON path: {path}")
        return self.json_responses[path]

    async def get_text(
        self,
        path: str,
        params: dict[str, Any] | None = None,
        headers: dict[str, str] | None = None,
    ) -> str:
        self.calls.append(("GET_TEXT", path, params))
        if path not in self.text_responses:
            raise AssertionError(f"Unexpected GET_TEXT path: {path}")
        return self.text_responses[path]

    async def put_text(
        self,
        path: str,
        content: str,
        content_type: str = "text/markdown; charset=utf-8",
    ) -> dict[str, Any]:
        self.calls.append(("PUT_TEXT", path, content))
        return self.put_responses.get(
            path,
            {"id": "saved-1", "name": path.split("/")[-1].replace(":", ""), "size": len(content), "webUrl": "https://sp/file"},
        )


@pytest.fixture
def fake_graph_factory():
    return FakeGraphClient
