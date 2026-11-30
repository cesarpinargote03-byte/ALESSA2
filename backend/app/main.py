from __future__ import annotations

from typing import Any

from fastapi import FastAPI
from starlette.datastructures import MutableHeaders
from starlette.middleware.cors import CORSMiddleware
from starlette.middleware.sessions import SessionMiddleware
from starlette.types import ASGIApp, Message, Receive, Scope, Send

from app.auth.routes import router as auth_router
from app.auth.service import MicrosoftAuthService
from app.config import Settings, get_settings
from app.outlook.routes import router as outlook_router
from app.outlook.service import OutlookGraphService
from app.zimbra.routes import router as zimbra_router
from app.zimbra.service import ZimbraSMTPService


class SecurityHeadersMiddleware:
    """Pure ASGI middleware that injects defensive HTTP security headers."""

    def __init__(self, app: ASGIApp) -> None:
        self.app = app

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return

        path: str = scope.get("path", "")

        async def send_with_headers(message: Message) -> None:
            if message["type"] == "http.response.start":
                headers = MutableHeaders(scope=message)
                headers["X-Content-Type-Options"] = "nosniff"
                headers["X-Frame-Options"] = "DENY"
                headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
                if path.startswith("/api/"):
                    headers["Cache-Control"] = "no-store"
            await send(message)

        await self.app(scope, receive, send_with_headers)


def create_app(
    settings: Settings | None = None,
    auth_service: MicrosoftAuthService | None = None,
) -> FastAPI:
    configured_settings = settings or get_settings()
    app = FastAPI(title="Umbral Pro — Outlook API", version="0.2.0")
    app.state.settings = configured_settings
    app.state.auth_service = auth_service or MicrosoftAuthService(configured_settings)
    app.state.outlook_service = OutlookGraphService(
        admin_email=configured_settings.microsoft_admin_email
    )
    app.state.zimbra_service = ZimbraSMTPService(configured_settings)

    app.add_middleware(SecurityHeadersMiddleware)
    app.add_middleware(
        SessionMiddleware,
        secret_key=configured_settings.session_secret_key.get_secret_value(),
        session_cookie="outlook_zimbra_session",
        max_age=configured_settings.session_max_age_seconds,
        same_site="lax",
        https_only=configured_settings.cookie_secure,
    )
    if configured_settings.app_env == "development":
        allowed_origins = list(
            {
                configured_settings.frontend_origin,
                configured_settings.frontend_origin.replace("localhost", "127.0.0.1"),
                configured_settings.frontend_origin.replace("127.0.0.1", "localhost"),
                "http://localhost:8100",
                "http://127.0.0.1:8100",
                "http://localhost:4200",
                "http://127.0.0.1:4200",
            }
        )
    else:
        allowed_origins = [configured_settings.frontend_origin]
    app.add_middleware(
        CORSMiddleware,
        allow_origins=allowed_origins,
        allow_credentials=True,
        allow_methods=["GET", "POST", "PUT", "DELETE", "OPTIONS"],
        allow_headers=["Content-Type", "Accept", "X-Requested-With", "Authorization"],
    )
    app.include_router(auth_router)
    app.include_router(outlook_router)
    app.include_router(zimbra_router)

    @app.get("/", tags=["health"])
    def root() -> dict[str, Any]:
        return {
            "service": "Umbral Pro — Outlook API",
            "status": "ok",
            "enabled_modules": configured_settings.active_modules,
            "docs_url": "/docs",
            "health_url": "/health",
            "frontend_url": configured_settings.frontend_origin,
        }

    @app.get("/health", tags=["health"])
    def health() -> dict[str, str]:
        return {"status": "ok"}

    return app


app = create_app()
