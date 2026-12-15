"""Create or update the Microsoft Foundry Prompt Agent with all 7 Microsoft Graph FunctionTools."""

from __future__ import annotations

import sys

from azure.ai.projects import AIProjectClient
from azure.ai.projects.models import PromptAgentDefinition
from azure.identity import DefaultAzureCredential

from app.agent_runner import DEFAULT_AGENT_INSTRUCTIONS
from app.config import get_settings
from app.tools import get_foundry_function_tools


def main() -> int:
    settings = get_settings()
    if not settings.foundry_project_endpoint:
        print("ERROR: FOUNDRY_PROJECT_ENDPOINT is not set.", file=sys.stderr)
        return 1

    tools = get_foundry_function_tools()
    print(f"Registering Prompt Agent '{settings.foundry_agent_name}' with {len(tools)} Graph tools...")

    with AIProjectClient(
        endpoint=settings.foundry_project_endpoint,
        credential=DefaultAzureCredential(),
    ) as project:
        agent = project.agents.create_version(
            agent_name=settings.foundry_agent_name,
            definition=PromptAgentDefinition(
                model=settings.foundry_model_deployment,
                instructions=DEFAULT_AGENT_INSTRUCTIONS,
                tools=tools,
            ),
        )
        print(f"Created agent version: id={agent.id}, name={agent.name}, version={agent.version}")
        for t in tools:
            print(f"  - {t.name}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
