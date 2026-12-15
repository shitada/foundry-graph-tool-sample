"""Foundry Prompt Agent runner implementing the Function Calling loop without an agent framework."""

from __future__ import annotations

import asyncio
import json
from dataclasses import asdict, dataclass
from typing import Any

from azure.ai.projects import AIProjectClient
from azure.identity import DefaultAzureCredential
from openai.types.responses.response_input_param import FunctionCallOutput, ResponseInputParam

from app.config import Settings
from app.graph_client import GraphAPIError, GraphClient
from app.tools import execute_tool

MAX_TOOL_ROUNDS = 8

DEFAULT_AGENT_INSTRUCTIONS = (
    "あなたは Microsoft 365 の業務情報をもとにユーザーを支援するアシスタントです。"
    "必要に応じて提供されている Microsoft Graph 関数ツール（予定表、Teams チャット、"
    "チームチャネル、会議文字起こし、SharePoint、OneDrive）を呼び出して正確な情報を取得し、"
    "日本語で分かりやすく回答してください。ツールからエラーが返った場合は、原因と不足権限を簡潔に伝えてください。"
)


@dataclass
class ToolCallTrace:
    call_id: str
    name: str
    arguments: dict[str, Any]
    output: dict[str, Any]
    ok: bool = True

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class AgentTurnResult:
    reply: str
    conversation_id: str
    tool_calls: list[ToolCallTrace]


async def run_function_calling_loop(
    openai_client: Any,
    user_message: str,
    graph_client: GraphClient,
    conversation_id: str | None = None,
    max_rounds: int = MAX_TOOL_ROUNDS,
) -> AgentTurnResult:
    """Execute a Prompt Agent turn, resolving all function_call items in a loop."""
    if not conversation_id:
        conversation = await asyncio.to_thread(openai_client.conversations.create)
        conversation_id = conversation.id

    response = await asyncio.to_thread(
        openai_client.responses.create,
        input=user_message,
        conversation=conversation_id,
    )

    traces: list[ToolCallTrace] = []

    for _ in range(max_rounds):
        function_calls = [
            item for item in (getattr(response, "output", None) or []) if getattr(item, "type", None) == "function_call"
        ]
        if not function_calls:
            break

        tool_outputs: ResponseInputParam = []
        for fc in function_calls:
            call_id = fc.call_id
            tool_name = fc.name
            raw_args = fc.arguments or "{}"
            try:
                parsed_args = json.loads(raw_args) if isinstance(raw_args, str) else dict(raw_args)
            except json.JSONDecodeError:
                parsed_args = {}

            ok = True
            try:
                result = await execute_tool(tool_name, parsed_args, graph_client)
            except GraphAPIError as exc:
                ok = False
                result = {"error": str(exc), "status_code": exc.status_code}
            except (TypeError, ValueError, KeyError) as exc:
                ok = False
                result = {"error": str(exc)}

            traces.append(
                ToolCallTrace(
                    call_id=call_id,
                    name=tool_name,
                    arguments=parsed_args,
                    output=result,
                    ok=ok,
                )
            )
            tool_outputs.append(
                FunctionCallOutput(
                    type="function_call_output",
                    call_id=call_id,
                    output=json.dumps(result, ensure_ascii=False),
                )
            )

        response = await asyncio.to_thread(
            openai_client.responses.create,
            input=tool_outputs,
            conversation=conversation_id,
        )

    reply_text = getattr(response, "output_text", "") or ""
    return AgentTurnResult(
        reply=reply_text,
        conversation_id=conversation_id,
        tool_calls=traces,
    )


class FoundryAgentRunner:
    """Connects to a Microsoft Foundry Prompt Agent and executes Graph Function Calling turns."""

    def __init__(self, settings: Settings) -> None:
        self._settings = settings

    async def run_turn(
        self,
        user_message: str,
        graph_access_token: str | None,
        conversation_id: str | None = None,
    ) -> AgentTurnResult:
        if self._settings.mock_mode:
            return self._run_mock_turn(user_message, conversation_id)

        if not self._settings.is_foundry_configured:
            raise RuntimeError(
                "Foundry が未設定です。FOUNDRY_PROJECT_ENDPOINT と FOUNDRY_AGENT_NAME を設定してください。"
            )
        if not graph_access_token:
            raise RuntimeError(
                "Microsoft Graph のアクセストークンがありません。先に Entra ID でサインインしてください。"
            )

        graph_client = GraphClient(access_token=graph_access_token)

        with (
            AIProjectClient(
                endpoint=self._settings.foundry_project_endpoint,
                credential=DefaultAzureCredential(),
            ) as project,
            project.get_openai_client(agent_name=self._settings.foundry_agent_name) as openai_client,
        ):
            return await run_function_calling_loop(
                openai_client=openai_client,
                user_message=user_message,
                graph_client=graph_client,
                conversation_id=conversation_id,
            )

    @staticmethod
    def _run_mock_turn(user_message: str, conversation_id: str | None) -> AgentTurnResult:
        conv_id = conversation_id or "mock-conv-001"
        traces: list[ToolCallTrace] = []
        lower = user_message.lower()

        if any(k in lower for k in ("予定", "カレンダー", "calendar", "会議", "日報")):
            traces.append(
                ToolCallTrace(
                    call_id="mock_call_calendar",
                    name="get_calendar_events",
                    arguments={"top": 10},
                    output={
                        "count": 2,
                        "events": [
                            {
                                "subject": "週次定例ミーティング",
                                "start": "2026-12-15T10:00:00",
                                "end": "2026-12-15T11:00:00",
                                "is_online_meeting": True,
                            },
                            {
                                "subject": "Foundry Graph 連携検証",
                                "start": "2026-12-15T15:00:00",
                                "end": "2026-12-15T16:00:00",
                                "is_online_meeting": True,
                            },
                        ],
                    },
                )
            )
        if any(k in lower for k in ("onedrive", "ファイル", "file", "最近", "日報")):
            traces.append(
                ToolCallTrace(
                    call_id="mock_call_onedrive",
                    name="get_recent_onedrive_files",
                    arguments={"top": 5},
                    output={
                        "count": 2,
                        "files": [
                            {"name": "2026-12-15_日報下書き.md", "last_modified": "2026-12-15T08:30:00Z"},
                            {"name": "Foundry_Architecture_Memo.pptx", "last_modified": "2026-12-14T11:20:00Z"},
                        ],
                    },
                )
            )

        if traces:
            called = "、".join(t.name for t in traces)
            reply = f"[MOCK MODE] ツール（{called}）を実行しました。下の「ツール実行履歴」で引数と返却データを確認できます。"
        else:
            reply = "[MOCK MODE] メッセージを受信しました。「今日の予定と最近使った OneDrive ファイルを教えて」のように聞くとツール実行をシミュレーションします。"

        return AgentTurnResult(reply=reply, conversation_id=conv_id, tool_calls=traces)
