"""Teams / Channels tool: GET /me/joinedTeams, /teams/{id}/channels, .../messages."""

from __future__ import annotations

from typing import Any

from app.graph_client import GraphClient
from app.tools._common import default_date_range, is_within_range, strip_html

TOOL_DEFINITION: dict[str, Any] = {
    "name": "get_team_channel_messages",
    "description": (
        "参加している Teams のチーム・チャネルの投稿メッセージを "
        "Microsoft Graph API (GET /me/joinedTeams, /teams/{id}/channels, "
        "/teams/{id}/channels/{id}/messages) で取得し、指定期間内の投稿を返します。"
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
            "team_name_filter": {
                "type": "string",
                "description": "チーム名の部分一致フィルタ（任意）。",
            },
            "channel_name_filter": {
                "type": "string",
                "description": "チャネル名の部分一致フィルタ（任意）。",
            },
            "messages_per_channel": {
                "type": "integer",
                "description": "各チャネルから取得するメッセージ数（既定: 10、上限: 20）。",
            },
        },
        "additionalProperties": False,
    },
}


async def get_team_channel_messages(
    graph: GraphClient,
    start_date: str | None = None,
    end_date: str | None = None,
    team_name_filter: str | None = None,
    channel_name_filter: str | None = None,
    messages_per_channel: int = 10,
) -> dict[str, Any]:
    start_iso, end_iso = default_date_range(start_date, end_date, default_days_back=7)
    msg_limit = max(1, min(int(messages_per_channel), 20))

    teams_resp = await graph.get_json("/me/joinedTeams")
    channel_results: list[dict[str, Any]] = []

    for team in teams_resp.get("value", []):
        team_id = team.get("id")
        team_name = team.get("displayName") or ""
        if not team_id:
            continue
        if team_name_filter and team_name_filter.lower() not in team_name.lower():
            continue

        channels_resp = await graph.get_json(f"/teams/{team_id}/channels")
        for channel in channels_resp.get("value", []):
            channel_id = channel.get("id")
            channel_name = channel.get("displayName") or ""
            if not channel_id:
                continue
            if channel_name_filter and channel_name_filter.lower() not in channel_name.lower():
                continue

            msg_resp = await graph.get_json(
                f"/teams/{team_id}/channels/{channel_id}/messages",
                params={"$top": msg_limit},
            )
            messages: list[dict[str, Any]] = []
            for msg in msg_resp.get("value", []):
                created = msg.get("createdDateTime")
                if not is_within_range(created, start_iso, end_iso):
                    continue
                body_text = strip_html((msg.get("body") or {}).get("content"), max_chars=400)
                if not body_text:
                    continue
                sender = ((msg.get("from") or {}).get("user") or {}).get("displayName") or "Unknown"
                messages.append(
                    {
                        "created_at": created,
                        "subject": msg.get("subject") or "",
                        "sender": sender,
                        "content": body_text,
                    }
                )

            if messages:
                channel_results.append(
                    {
                        "team_name": team_name,
                        "channel_name": channel_name,
                        "messages": messages,
                    }
                )

    return {
        "range": {"start": start_iso, "end": end_iso},
        "channel_count": len(channel_results),
        "channels": channel_results,
    }
