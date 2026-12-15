"""OneDrive tool: GET /me/drive/recent."""

from __future__ import annotations

from typing import Any

from app.graph_client import GraphClient

TOOL_DEFINITION: dict[str, Any] = {
    "name": "get_recent_onedrive_files",
    "description": (
        "サインインユーザーの OneDrive で最近使用したファイル一覧を "
        "Microsoft Graph API (GET /me/drive/recent) で取得します。"
    ),
    "parameters": {
        "type": "object",
        "properties": {
            "top": {
                "type": "integer",
                "description": "最大取得件数（既定: 20、上限: 50）。",
            },
        },
        "additionalProperties": False,
    },
}


async def get_recent_onedrive_files(
    graph: GraphClient,
    top: int = 20,
) -> dict[str, Any]:
    limit = max(1, min(int(top), 50))
    data = await graph.get_json("/me/drive/recent", params={"$top": limit})

    files: list[dict[str, Any]] = []
    for item in data.get("value", [])[:limit]:
        remote = item.get("remoteItem") or {}
        files.append(
            {
                "name": item.get("name") or remote.get("name") or "(無題)",
                "last_modified": item.get("lastModifiedDateTime") or remote.get("lastModifiedDateTime"),
                "size": item.get("size") or remote.get("size"),
                "web_url": item.get("webUrl") or remote.get("webUrl"),
                "last_modified_by": (
                    ((item.get("lastModifiedBy") or {}).get("user") or {}).get("displayName")
                ),
            }
        )

    return {
        "count": len(files),
        "files": files,
    }
