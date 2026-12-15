"""FastAPI application serving the chat UI, Entra ID OAuth2 login, and Foundry Function Calling API."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException, Request, Response
from fastapi.responses import FileResponse, RedirectResponse
from pydantic import BaseModel, Field

from app.agent_runner import FoundryAgentRunner
from app.auth import AuthManager
from app.config import Settings, get_settings
from app.tools import TOOL_SCHEMAS

SESSION_COOKIE_NAME = "foundry_graph_sid"
STATIC_DIR = Path(__file__).resolve().parent / "static"


class ChatRequest(BaseModel):
    message: str = Field(..., min_length=1, max_length=8000)


class ChatResponse(BaseModel):
    reply: str
    conversation_id: str
    tool_calls: list[dict[str, Any]]


def create_app(settings: Settings | None = None) -> FastAPI:
    cfg = settings or get_settings()
    auth_manager = AuthManager(cfg)
    runner = FoundryAgentRunner(cfg)

    app = FastAPI(
        title="Foundry Graph Tool Sample",
        version="0.1.0",
    )
    app.state.settings = cfg
    app.state.auth_manager = auth_manager
    app.state.runner = runner

    def _set_session_cookie(response: Response, session_id: str, request: Request) -> None:
        is_https = request.url.scheme == "https" or request.headers.get("x-forwarded-proto") == "https"
        response.set_cookie(
            key=SESSION_COOKIE_NAME,
            value=session_id,
            httponly=True,
            samesite="lax",
            secure=is_https,
        )

    @app.get("/")
    async def index() -> FileResponse:
        return FileResponse(STATIC_DIR / "index.html")

    @app.get("/health")
    async def health() -> dict[str, Any]:
        return {
            "status": "ok",
            "mock_mode": cfg.mock_mode,
            "foundry_configured": cfg.is_foundry_configured,
            "oauth_configured": cfg.is_oauth_configured,
        }

    @app.get("/api/tools")
    async def list_tools() -> dict[str, Any]:
        return {
            "count": len(TOOL_SCHEMAS),
            "tools": [
                {"name": t["name"], "description": t["description"]}
                for t in TOOL_SCHEMAS
            ],
        }

    @app.get("/auth/status")
    async def auth_status(request: Request, response: Response) -> dict[str, Any]:
        session = auth_manager.get_or_create_session(request.cookies.get(SESSION_COOKIE_NAME))
        _set_session_cookie(response, session.session_id, request)
        return auth_manager.get_status(session)

    @app.get("/auth/login")
    async def auth_login(request: Request) -> RedirectResponse:
        session = auth_manager.get_or_create_session(request.cookies.get(SESSION_COOKIE_NAME))
        try:
            auth_uri = auth_manager.start_auth_flow(session)
        except RuntimeError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        redirect = RedirectResponse(url=auth_uri, status_code=302)
        _set_session_cookie(redirect, session.session_id, request)
        return redirect

    @app.get("/auth/callback")
    async def auth_callback(request: Request) -> RedirectResponse:
        session = auth_manager.get_or_create_session(request.cookies.get(SESSION_COOKIE_NAME))
        try:
            auth_manager.complete_auth_flow(session, dict(request.query_params))
        except RuntimeError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        redirect = RedirectResponse(url="/", status_code=302)
        _set_session_cookie(redirect, session.session_id, request)
        return redirect

    @app.post("/auth/logout")
    async def auth_logout(request: Request, response: Response) -> dict[str, str]:
        auth_manager.logout(request.cookies.get(SESSION_COOKIE_NAME))
        response.delete_cookie(SESSION_COOKIE_NAME)
        return {"status": "logged_out"}

    @app.post("/api/reset")
    async def reset_conversation(request: Request, response: Response) -> dict[str, str]:
        session = auth_manager.get_or_create_session(request.cookies.get(SESSION_COOKIE_NAME))
        session.conversation_id = None
        _set_session_cookie(response, session.session_id, request)
        return {"status": "reset"}

    @app.post("/api/chat", response_model=ChatResponse)
    async def chat(payload: ChatRequest, request: Request, response: Response) -> ChatResponse:
        session = auth_manager.get_or_create_session(request.cookies.get(SESSION_COOKIE_NAME))
        _set_session_cookie(response, session.session_id, request)
        token = auth_manager.get_access_token(session)

        try:
            result = await runner.run_turn(
                user_message=payload.message,
                graph_access_token=token,
                conversation_id=session.conversation_id,
            )
        except RuntimeError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"Agent execution failed: {exc}") from exc

        session.conversation_id = result.conversation_id
        return ChatResponse(
            reply=result.reply,
            conversation_id=result.conversation_id,
            tool_calls=[t.to_dict() for t in result.tool_calls],
        )

    return app


app = create_app()
