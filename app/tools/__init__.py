"""Registry of all Microsoft Graph Function Calling tools (6 domains, 7 functions)."""

from __future__ import annotations

from collections.abc import Awaitable, Callable
from typing import Any

from azure.ai.projects.models import FunctionTool

from app.graph_client import GraphClient
from app.tools import calendar, chats, onedrive, sharepoint, teams, transcripts

ToolHandler = Callable[..., Awaitable[dict[str, Any]]]

TOOL_SCHEMAS: list[dict[str, Any]] = [
    calendar.TOOL_DEFINITION,
    chats.TOOL_DEFINITION,
    teams.TOOL_DEFINITION,
    transcripts.TOOL_DEFINITION,
    sharepoint.GET_FILES_TOOL_DEFINITION,
    sharepoint.SAVE_FILE_TOOL_DEFINITION,
    onedrive.TOOL_DEFINITION,
]

TOOL_HANDLERS: dict[str, ToolHandler] = {
    "get_calendar_events": calendar.get_calendar_events,
    "get_teams_chats": chats.get_teams_chats,
    "get_team_channel_messages": teams.get_team_channel_messages,
    "get_meeting_transcripts": transcripts.get_meeting_transcripts,
    "get_sharepoint_files": sharepoint.get_sharepoint_files,
    "save_sharepoint_file": sharepoint.save_sharepoint_file,
    "get_recent_onedrive_files": onedrive.get_recent_onedrive_files,
}


def get_foundry_function_tools() -> list[FunctionTool]:
    """Build azure-ai-projects FunctionTool definitions for PromptAgentDefinition."""
    return [
        FunctionTool(
            name=schema["name"],
            description=schema["description"],
            parameters=schema["parameters"],
            strict=False,
        )
        for schema in TOOL_SCHEMAS
    ]


async def execute_tool(
    name: str,
    arguments: dict[str, Any],
    graph: GraphClient,
) -> dict[str, Any]:
    """Dispatch a single Foundry function_call to the matching Graph API handler."""
    handler = TOOL_HANDLERS.get(name)
    if handler is None:
        return {"error": f"Unknown tool: {name}"}
    return await handler(graph, **arguments)
