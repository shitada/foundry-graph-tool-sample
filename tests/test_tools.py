"""Unit tests covering all 6 Microsoft Graph API tool domains and payload filtering."""

from __future__ import annotations

import pytest

from app.tools import TOOL_HANDLERS, TOOL_SCHEMAS, execute_tool, get_foundry_function_tools


def test_tool_registry_has_all_seven_tools() -> None:
    names = [s["name"] for s in TOOL_SCHEMAS]
    assert names == [
        "get_calendar_events",
        "get_teams_chats",
        "get_team_channel_messages",
        "get_meeting_transcripts",
        "get_sharepoint_files",
        "save_sharepoint_file",
        "get_recent_onedrive_files",
    ]
    assert set(names) == set(TOOL_HANDLERS.keys())
    foundry_tools = get_foundry_function_tools()
    assert len(foundry_tools) == 7


@pytest.mark.asyncio
async def test_get_calendar_events_filters_cancelled(fake_graph_factory) -> None:
    graph = fake_graph_factory(
        json_responses={
            "/me/calendarView": {
                "value": [
                    {
                        "subject": "朝会",
                        "start": {"dateTime": "2026-12-15T09:30:00"},
                        "end": {"dateTime": "2026-12-15T10:00:00"},
                        "organizer": {"emailAddress": {"name": "山田 太郎"}},
                        "attendees": [{"emailAddress": {"name": "佐藤 花子"}}],
                        "location": {"displayName": "Teams"},
                        "isCancelled": False,
                        "isOnlineMeeting": True,
                        "bodyPreview": "進捗確認",
                    },
                    {
                        "subject": "中止会議",
                        "isCancelled": True,
                    },
                ]
            }
        }
    )

    result = await execute_tool(
        "get_calendar_events",
        {"start_date": "2026-12-15", "end_date": "2026-12-15"},
        graph,
    )
    assert result["count"] == 1
    assert result["events"][0]["subject"] == "朝会"
    assert result["events"][0]["organizer"] == "山田 太郎"


@pytest.mark.asyncio
async def test_get_teams_chats_strips_html_and_filters_date(fake_graph_factory) -> None:
    graph = fake_graph_factory(
        json_responses={
            "/me/chats": {"value": [{"id": "chat-1", "chatType": "group", "topic": "開発"}]},
            "/me/chats/chat-1/messages": {
                "value": [
                    {
                        "createdDateTime": "2026-12-15T03:00:00Z",
                        "messageType": "message",
                        "from": {"user": {"displayName": "鈴木"}},
                        "body": {"content": "<p>PR <b>レビュー</b> お願いします</p>"},
                    },
                    {
                        "createdDateTime": "2026-11-01T03:00:00Z",
                        "messageType": "message",
                        "from": {"user": {"displayName": "古い投稿"}},
                        "body": {"content": "<p>期間外</p>"},
                    },
                ]
            },
        }
    )

    result = await execute_tool(
        "get_teams_chats",
        {"start_date": "2026-12-14", "end_date": "2026-12-15"},
        graph,
    )
    assert result["chat_count"] == 1
    msgs = result["chats"][0]["messages"]
    assert len(msgs) == 1
    assert msgs[0]["content"] == "PR レビュー お願いします"


@pytest.mark.asyncio
async def test_get_team_channel_messages(fake_graph_factory) -> None:
    graph = fake_graph_factory(
        json_responses={
            "/me/joinedTeams": {"value": [{"id": "t1", "displayName": "AI基盤"}]},
            "/teams/t1/channels": {"value": [{"id": "c1", "displayName": "General"}]},
            "/teams/t1/channels/c1/messages": {
                "value": [
                    {
                        "createdDateTime": "2026-12-15T05:00:00Z",
                        "subject": "リリース連絡",
                        "from": {"user": {"displayName": "高橋"}},
                        "body": {"content": "<div>検証完了しました</div>"},
                    }
                ]
            },
        }
    )

    result = await execute_tool(
        "get_team_channel_messages",
        {"start_date": "2026-12-15", "end_date": "2026-12-15", "team_name_filter": "AI"},
        graph,
    )
    assert result["channel_count"] == 1
    assert result["channels"][0]["messages"][0]["content"] == "検証完了しました"


@pytest.mark.asyncio
async def test_get_meeting_transcripts_skips_meetings_without_transcripts(fake_graph_factory) -> None:
    graph = fake_graph_factory(
        json_responses={
            "/me/onlineMeetings": {
                "value": [
                    {"id": "m1", "subject": "設計会議", "startDateTime": "2026-12-15T01:00:00Z"},
                    {"id": "m2", "subject": "雑談", "startDateTime": "2026-12-15T02:00:00Z"},
                ]
            },
            "/me/onlineMeetings/m1/transcripts": {
                "value": [{"id": "tr1", "createdDateTime": "2026-12-15T02:00:00Z"}]
            },
            "/me/onlineMeetings/m2/transcripts": {"value": []},
        },
        text_responses={
            "/me/onlineMeetings/m1/transcripts/tr1/content": "WEBVTT\n\n00:00:01.000 --> 00:00:03.000\n本日の議題です"
        },
    )

    result = await execute_tool(
        "get_meeting_transcripts",
        {"start_date": "2026-12-15", "end_date": "2026-12-15"},
        graph,
    )
    assert result["transcript_count"] == 1
    assert "本日の議題です" in result["transcripts"][0]["content"]


@pytest.mark.asyncio
async def test_sharepoint_get_and_save_files(fake_graph_factory) -> None:
    graph = fake_graph_factory(
        json_responses={
            "/sites/contoso.sharepoint.com:/sites/reports": {"id": "site-1"},
            "/sites/site-1/drives": {"value": [{"id": "drive-1", "name": "Documents"}]},
            "/drives/drive-1/root:/Daily": {"id": "folder-1"},
            "/drives/drive-1/items/folder-1/children": {
                "value": [
                    {
                        "id": "file-1",
                        "name": "2026-12-14.md",
                        "size": 120,
                        "lastModifiedDateTime": "2026-12-14T10:00:00Z",
                        "webUrl": "https://contoso.sharepoint.com/Daily/2026-12-14.md",
                    }
                ]
            },
        },
        text_responses={
            "/drives/drive-1/items/file-1/content": "# 日報\n予定通り完了",
        },
    )

    read_res = await execute_tool(
        "get_sharepoint_files",
        {
            "site_host": "contoso.sharepoint.com",
            "site_path": "/sites/reports",
            "folder_path": "Daily",
            "include_content": True,
        },
        graph,
    )
    assert read_res["count"] == 1
    assert read_res["files"][0]["content"] == "# 日報\n予定通り完了"

    save_res = await execute_tool(
        "save_sharepoint_file",
        {
            "site_host": "contoso.sharepoint.com",
            "site_path": "/sites/reports",
            "folder_path": "Daily",
            "file_name": "2026-12-15.md",
            "content": "# 12/15 日報",
        },
        graph,
    )
    assert save_res["status"] == "saved"
    assert any(c[0] == "PUT_TEXT" and "2026-12-15.md" in c[1] for c in graph.calls)


@pytest.mark.asyncio
async def test_get_recent_onedrive_files(fake_graph_factory) -> None:
    graph = fake_graph_factory(
        json_responses={
            "/me/drive/recent": {
                "value": [
                    {
                        "name": "週報テンプレート.docx",
                        "lastModifiedDateTime": "2026-12-15T06:00:00Z",
                        "size": 4096,
                        "webUrl": "https://contoso-my.sharepoint.com/doc.docx",
                        "lastModifiedBy": {"user": {"displayName": "高橋"}},
                    }
                ]
            }
        }
    )

    result = await execute_tool("get_recent_onedrive_files", {"top": 5}, graph)
    assert result["count"] == 1
    assert result["files"][0]["name"] == "週報テンプレート.docx"
    assert result["files"][0]["last_modified_by"] == "高橋"
