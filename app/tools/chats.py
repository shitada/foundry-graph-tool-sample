"""Teams Chat tool: GET /me/chats and GET /me/chats/{id}/messages."""

from __future__ import annotations

from typing import Any

from app.graph_client import GraphClient
from app.tools._common import default_date_range, is_within_range, strip_html

TOOL_DEFINITION: dict[str, Any] = {
    "name": "get_teams_chats",
    "description": (
        "サインインユーザーの Teams チャット一覧および最新メッセージを "
        "Microsoft Graph API (GET /me/chats, /me/chats/{id}/messages) で取得し、"
        "指定期間内のメッセージだけを抽出して返します。"
    ),
    "parameters": {
        "type": "object",
        "properties": {
            "start_date": {
                "type": "string",
                "description": "対象開始日時（例: 2026-12-15）。省略時は過去7日間。",
            },
            "end_date": {
                "type": "string",
                "description": "対象終了日時（例: 2026-12-15）。省略時は本日23:59:59Z。",
            },
            "max_chats": {
                "type": "integer",
                "description": "取得するチャット数の上限（既定: 10、最大: 50）。",
            },
            "messages_per_chat": {
                "type": "integer",
                "description": "各チャットから取得するメッセージ数（既定: 20、最大: 20）。",
            },
        },
        "additionalProperties": False,
    },
}


async def get_teams_chats(
    graph: GraphClient,
    start_date: str | None = None,
    end_date: str | None = None,
    max_chats: int = 10,
    messages_per_chat: int = 20,
) -> dict[str, Any]:
    start_iso, end_iso = default_date_range(start_date, end_date, default_days_back=7)
    chat_limit = max(1, min(int(max_chats), 50))
    msg_limit = max(1, min(int(messages_per_chat), 20))

    chats_resp = await graph.get_json("/me/chats", params={"$top": chat_limit})
    results: list[dict[str, Any]] = []

    for chat in chats_resp.get("value", []):
        chat_id = chat.get("id")
        if not chat_id:
            continue
        msg_resp = await graph.get_json(
            f"/me/chats/{chat_id}/messages",
            params={"$top": msg_limit},
        )
        filtered_messages: list[dict[str, Any]] = []
        for msg in msg_resp.get("value", []):
            created = msg.get("createdDateTime")
            if not is_within_range(created, start_iso, end_iso):
                continue
            if msg.get("messageType") and msg.get("messageType") != "message":
                continue
            body_text = strip_html((msg.get("body") or {}).get("content"), max_chars=400)
            if not body_text:
                continue
            sender = ((msg.get("from") or {}).get("user") or {}).get("displayName") or "Unknown"
            filtered_messages.append(
                {
                    "created_at": created,
                    "sender": sender,
                    "content": body_text,
                }
            )

        if filtered_messages:
            results.append(
                {
                    "chat_id": chat_id,
                    "chat_type": chat.get("chatType"),
                    "topic": chat.get("topic") or "(トピックなし)",
                    "messages": filtered_messages,
                }
            )

    return {
        "range": {"start": start_iso, "end": end_iso},
        "chat_count": len(results),
        "chats": results,
    }
