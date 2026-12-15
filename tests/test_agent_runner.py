"""Unit tests for the Foundry Function Calling loop and FastAPI endpoints."""

from __future__ import annotations

import json
from types import SimpleNamespace

import pytest
from fastapi.testclient import TestClient

from app.agent_runner import run_function_calling_loop
from app.config import Settings
from app.main import create_app


class _FakeConversations:
    def create(self):
        return SimpleNamespace(id="conv-test-1")


class _FakeResponses:
    def __init__(self, turns):
        self._turns = list(turns)
        self.received_inputs = []

    def create(self, input, conversation):
        self.received_inputs.append((conversation, input))
        return self._turns.pop(0)


class _FakeOpenAIClient:
    def __init__(self, turns):
        self.conversations = _FakeConversations()
        self.responses = _FakeResponses(turns)


@pytest.mark.asyncio
async def test_function_calling_loop_dispatches_two_tools_and_returns_final_text(fake_graph_factory) -> None:
    graph = fake_graph_factory(
        json_responses={
            "/me/calendarView": {
                "value": [
                    {
                        "subject": "定例会議",
                        "start": {"dateTime": "2026-12-15T10:00:00"},
                        "end": {"dateTime": "2026-12-15T11:00:00"},
                        "isCancelled": False,
                        "isOnlineMeeting": True,
                    }
                ]
            },
            "/me/drive/recent": {
                "value": [{"name": "日報.md", "lastModifiedDateTime": "2026-12-15T08:00:00Z"}]
            },
        }
    )

    first_turn = SimpleNamespace(
        output=[
            SimpleNamespace(
                type="function_call",
                call_id="call_cal_1",
                name="get_calendar_events",
                arguments=json.dumps({"start_date": "2026-12-15", "end_date": "2026-12-15"}),
            ),
            SimpleNamespace(
                type="function_call",
                call_id="call_od_2",
                name="get_recent_onedrive_files",
                arguments=json.dumps({"top": 5}),
            ),
        ],
        output_text="",
    )
    second_turn = SimpleNamespace(
        output=[],
        output_text="本日は「定例会議」があり、最近のファイルは「日報.md」です。",
    )

    fake_openai = _FakeOpenAIClient([first_turn, second_turn])
    result = await run_function_calling_loop(
        openai_client=fake_openai,
        user_message="今日の予定と最近のファイルを教えて",
        graph_client=graph,
    )

    assert result.conversation_id == "conv-test-1"
    assert "定例会議" in result.reply
    assert len(result.tool_calls) == 2
    assert [t.call_id for t in result.tool_calls] == ["call_cal_1", "call_od_2"]
    assert all(t.ok for t in result.tool_calls)

    # Verify the second responses.create call sent function_call_output with matching call_ids
    _, submitted = fake_openai.responses.received_inputs[1]
    assert [item["call_id"] for item in submitted] == ["call_cal_1", "call_od_2"]
    assert all(item["type"] == "function_call_output" for item in submitted)


def test_fastapi_endpoints_in_mock_mode() -> None:
    app = create_app(Settings(mock_mode=True))
    client = TestClient(app)

    health = client.get("/health")
    assert health.status_code == 200
    assert health.json()["mock_mode"] is True

    tools = client.get("/api/tools")
    assert tools.status_code == 200
    assert tools.json()["count"] == 7

    chat = client.post(
        "/api/chat",
        json={"message": "今週の予定と OneDrive の最近のファイルを教えて"},
    )
    assert chat.status_code == 200
    body = chat.json()
    assert len(body["tool_calls"]) == 2
    assert {tc["name"] for tc in body["tool_calls"]} == {
        "get_calendar_events",
        "get_recent_onedrive_files",
    }
