"""SharePoint / Files tools: read and save daily/weekly reports via Graph Sites & Drives APIs."""

from __future__ import annotations

from typing import Any
from urllib.parse import quote

from app.graph_client import GraphClient
from app.tools._common import truncate_text

GET_FILES_TOOL_DEFINITION: dict[str, Any] = {
    "name": "get_sharepoint_files",
    "description": (
        "SharePoint サイトの指定フォルダ配下のファイル一覧（および必要に応じて本文）を "
        "Microsoft Graph API (GET /sites/{host}:{path}, /sites/{id}/drives, "
        "/drives/{id}/root:/{path}, /items/{id}/children, /items/{id}/content) で取得します。"
    ),
    "parameters": {
        "type": "object",
        "properties": {
            "site_host": {
                "type": "string",
                "description": "SharePoint ホスト名（例: contoso.sharepoint.com）。",
            },
            "site_path": {
                "type": "string",
                "description": "サイトパス（例: /sites/daily-reports）。",
            },
            "folder_path": {
                "type": "string",
                "description": "ドキュメントライブラリ内のフォルダパス（例: Reports/2026）。省略時はルート。",
            },
            "drive_name": {
                "type": "string",
                "description": "対象ドライブ名（省略時は先頭のドライブを使用）。",
            },
            "include_content": {
                "type": "boolean",
                "description": "テキスト/Markdownファイルの本文も取得するか（既定: false）。",
            },
            "max_files": {
                "type": "integer",
                "description": "最大取得ファイル数（既定: 20、上限: 50）。",
            },
        },
        "required": ["site_host", "site_path"],
        "additionalProperties": False,
    },
}

SAVE_FILE_TOOL_DEFINITION: dict[str, Any] = {
    "name": "save_sharepoint_file",
    "description": (
        "生成した日報・週報などのテキストファイルを SharePoint サイトの指定パスに保存・上書きします "
        "(PUT /drives/{id}/root:/{path}/{file}:/content)。"
    ),
    "parameters": {
        "type": "object",
        "properties": {
            "site_host": {
                "type": "string",
                "description": "SharePoint ホスト名（例: contoso.sharepoint.com）。",
            },
            "site_path": {
                "type": "string",
                "description": "サイトパス（例: /sites/daily-reports）。",
            },
            "folder_path": {
                "type": "string",
                "description": "保存先フォルダパス（例: Reports/2026）。",
            },
            "file_name": {
                "type": "string",
                "description": "保存するファイル名（例: 2026-12-15-daily-report.md）。",
            },
            "content": {
                "type": "string",
                "description": "保存するテキスト本文（UTF-8）。",
            },
            "drive_name": {
                "type": "string",
                "description": "対象ドライブ名（省略時は先頭のドライブを使用）。",
            },
        },
        "required": ["site_host", "site_path", "folder_path", "file_name", "content"],
        "additionalProperties": False,
    },
}


async def _resolve_drive_id(
    graph: GraphClient,
    site_host: str,
    site_path: str,
    drive_name: str | None = None,
) -> tuple[str, str]:
    normalized_site_path = site_path if site_path.startswith("/") else f"/{site_path}"
    site = await graph.get_json(f"/sites/{site_host}:{normalized_site_path}")
    site_id = site["id"]

    drives_resp = await graph.get_json(f"/sites/{site_id}/drives")
    drives = drives_resp.get("value", [])
    if not drives:
        raise ValueError(f"No document drives found for site {site_host}{normalized_site_path}")

    if drive_name:
        for d in drives:
            if (d.get("name") or "").lower() == drive_name.lower():
                return site_id, d["id"]
        raise ValueError(f"Drive '{drive_name}' not found in site {site_host}{normalized_site_path}")

    return site_id, drives[0]["id"]


async def get_sharepoint_files(
    graph: GraphClient,
    site_host: str,
    site_path: str,
    folder_path: str = "",
    drive_name: str | None = None,
    include_content: bool = False,
    max_files: int = 20,
) -> dict[str, Any]:
    _, drive_id = await _resolve_drive_id(graph, site_host, site_path, drive_name)
    limit = max(1, min(int(max_files), 50))

    cleaned_folder = folder_path.strip("/")
    if cleaned_folder:
        encoded = quote(cleaned_folder, safe="/")
        folder_item = await graph.get_json(f"/drives/{drive_id}/root:/{encoded}")
        folder_id = folder_item["id"]
        children_resp = await graph.get_json(
            f"/drives/{drive_id}/items/{folder_id}/children",
            params={"$top": limit},
        )
    else:
        children_resp = await graph.get_json(
            f"/drives/{drive_id}/root/children",
            params={"$top": limit},
        )

    files: list[dict[str, Any]] = []
    for item in children_resp.get("value", [])[:limit]:
        entry: dict[str, Any] = {
            "id": item.get("id"),
            "name": item.get("name"),
            "is_folder": "folder" in item,
            "size": item.get("size"),
            "last_modified": item.get("lastModifiedDateTime"),
            "web_url": item.get("webUrl"),
        }
        if include_content and not entry["is_folder"] and entry["id"]:
            text = await graph.get_text(f"/drives/{drive_id}/items/{entry['id']}/content")
            entry["content"] = truncate_text(text, max_chars=3000)
        files.append(entry)

    return {
        "drive_id": drive_id,
        "folder_path": cleaned_folder or "/",
        "count": len(files),
        "files": files,
    }


async def save_sharepoint_file(
    graph: GraphClient,
    site_host: str,
    site_path: str,
    folder_path: str,
    file_name: str,
    content: str,
    drive_name: str | None = None,
) -> dict[str, Any]:
    _, drive_id = await _resolve_drive_id(graph, site_host, site_path, drive_name)
    cleaned_folder = folder_path.strip("/")
    target_path = f"{cleaned_folder}/{file_name}" if cleaned_folder else file_name
    encoded = quote(target_path, safe="/")

    saved = await graph.put_text(
        f"/drives/{drive_id}/root:/{encoded}:/content",
        content=content,
    )
    return {
        "status": "saved",
        "drive_id": drive_id,
        "id": saved.get("id"),
        "name": saved.get("name") or file_name,
        "size": saved.get("size"),
        "web_url": saved.get("webUrl"),
    }
