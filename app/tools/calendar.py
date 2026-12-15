"""Calendar tool: GET /me/calendarView."""

from __future__ import annotations

from typing import Any

from app.graph_client import GraphClient
from app.tools._common import default_date_range, truncate_text

TOOL_DEFINITION: dict[str, Any] = {
    "name": "get_calendar_events",
    "description": (
        "指定期間におけるサインインユーザーの予定表（会議・スケジュール）を "
        "Microsoft Graph API (GET /me/calendarView) で取得します。"
    ),
    "parameters": {
        "type": "object",
        "properties": {
            "start_date": {
                "type": "string",
                "description": "取得開始日時（例: 2026-12-15 または 2026-12-15T00:00:00Z）。省略時は過去7日前。",
            },
            "end_date": {
                "type": "string",
                "description": "取得終了日時（例: 2026-12-15 または 2026-12-15T23:59:59Z）。省略時は本日23:59:59Z。",
            },
            "top": {
                "type": "integer",
                "description": "最大取得件数（既定: 30、上限: 100）。",
            },
            "include_cancelled": {
                "type": "boolean",
                "description": "キャンセル済み予定を含めるか（既定: false）。",
            },
        },
        "additionalProperties": False,
    },
}


async def get_calendar_events(
    graph: GraphClient,
    start_date: str | None = None,
    end_date: str | None = None,
    top: int = 30,
    include_cancelled: bool = False,
) -> dict[str, Any]:
    start_iso, end_iso = default_date_range(start_date, end_date, default_days_back=7)
    limit = max(1, min(int(top), 100))

    data = await graph.get_json(
        "/me/calendarView",
        params={
            "startDateTime": start_iso,
            "endDateTime": end_iso,
            "$top": limit,
            "$orderby": "start/dateTime",
            "$select": "id,subject,start,end,organizer,attendees,location,isCancelled,isOnlineMeeting,bodyPreview",
        },
        headers={"Prefer": 'outlook.timezone="Tokyo Standard Time"'},
    )

    events: list[dict[str, Any]] = []
    for item in data.get("value", []):
        if not include_cancelled and item.get("isCancelled"):
            continue
        organizer = (item.get("organizer") or {}).get("emailAddress") or {}
        attendees = [
            (a.get("emailAddress") or {}).get("name") or (a.get("emailAddress") or {}).get("address")
            for a in (item.get("attendees") or [])[:10]
        ]
        events.append(
            {
                "subject": item.get("subject") or "(件名なし)",
                "start": (item.get("start") or {}).get("dateTime"),
                "end": (item.get("end") or {}).get("dateTime"),
                "organizer": organizer.get("name") or organizer.get("address"),
                "attendees": [a for a in attendees if a],
                "location": (item.get("location") or {}).get("displayName") or "",
                "is_online_meeting": bool(item.get("isOnlineMeeting")),
                "summary": truncate_text(item.get("bodyPreview"), max_chars=240),
            }
        )

    return {
        "range": {"start": start_iso, "end": end_iso},
        "count": len(events),
        "events": events,
    }
