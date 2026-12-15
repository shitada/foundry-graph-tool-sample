"""Online Meeting Transcripts tool: GET /me/onlineMeetings, .../transcripts, .../content."""

from __future__ import annotations

from typing import Any

from app.graph_client import GraphClient
from app.tools._common import default_date_range, is_within_range, truncate_text

TOOL_DEFINITION: dict[str, Any] = {
    "name": "get_meeting_transcripts",
    "description": (
        "オンライン会議の文字起こし（Transcript）を Microsoft Graph API "
        "(GET /me/onlineMeetings, /me/onlineMeetings/{id}/transcripts, .../content) で取得します。"
        "Transcript が存在する会議のみを対象とし、LLM 向けに長文を適切にトリミングして返します。"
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
            "join_web_url": {
                "type": "string",
                "description": "特定の会議の joinWebUrl で絞り込む場合に指定（任意）。",
            },
            "max_chars_per_transcript": {
                "type": "integer",
                "description": "1件あたりの文字起こし最大文字数（既定: 3000、上限: 10000）。",
            },
        },
        "additionalProperties": False,
    },
}


async def get_meeting_transcripts(
    graph: GraphClient,
    start_date: str | None = None,
    end_date: str | None = None,
    join_web_url: str | None = None,
    max_chars_per_transcript: int = 3000,
) -> dict[str, Any]:
    start_iso, end_iso = default_date_range(start_date, end_date, default_days_back=7)
    char_limit = max(200, min(int(max_chars_per_transcript), 10000))

    params: dict[str, Any] = {}
    if join_web_url:
        escaped = join_web_url.replace("'", "''")
        params["$filter"] = f"JoinWebUrl eq '{escaped}'"

    meetings_resp = await graph.get_json("/me/onlineMeetings", params=params or None)
    results: list[dict[str, Any]] = []

    for meeting in meetings_resp.get("value", []):
        meeting_id = meeting.get("id")
        if not meeting_id:
            continue
        start_time = meeting.get("startDateTime")
        if start_time and not is_within_range(start_time, start_iso, end_iso):
            continue

        transcripts_resp = await graph.get_json(f"/me/onlineMeetings/{meeting_id}/transcripts")
        transcript_items = transcripts_resp.get("value", [])
        if not transcript_items:
            continue

        for tr in transcript_items:
            tr_id = tr.get("id")
            if not tr_id:
                continue
            content = await graph.get_text(
                f"/me/onlineMeetings/{meeting_id}/transcripts/{tr_id}/content",
                params={"$format": "text/vtt"},
                headers={"Accept": "text/vtt"},
            )
            results.append(
                {
                    "meeting_id": meeting_id,
                    "subject": meeting.get("subject") or "(会議名なし)",
                    "start_time": start_time,
                    "transcript_id": tr_id,
                    "created_at": tr.get("createdDateTime"),
                    "content": truncate_text(content.strip(), max_chars=char_limit),
                }
            )

    return {
        "range": {"start": start_iso, "end": end_iso},
        "transcript_count": len(results),
        "transcripts": results,
    }
