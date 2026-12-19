"""FastAPI enterprise entrypoint for AdPulse multi-tenant platform."""

from __future__ import annotations

from fastapi import Depends, FastAPI, Header, HTTPException, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from pydantic import BaseModel, Field

from .analytics.dod_engine import compute_workspace_dod
from .analytics.insight_cards import generate_insight_cards
from .config import load_settings
from .connectors.csv_ingest import MAX_CSV_CHARS, parse_report_csv
from .connectors.delegated_viewer import provision_zero_terminal_connector
from .copilot.pulseiq import answer_copilot_question
from .security import AuthorizationError, TenantContext, verify_tenant_jwt
from .store import TenantIsolatedStore

settings = load_settings()
store = TenantIsolatedStore(db_path=":memory:" if not settings.is_production else settings.database_url)

app = FastAPI(
    title="AdPulse Enterprise API",
    version="0.1.0",
    description="Multi-tenant retail media monitoring & agentic copilot API (ap-south-1).",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=list(settings.allowed_origins),
    allow_credentials=True,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Authorization", "Content-Type"],
)


@app.middleware("http")
async def add_security_headers(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Cache-Control"] = "no-store"
    response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=()"
    return response


@app.exception_handler(Exception)
async def unhandled_exception_handler(_request: Request, _exc: Exception):
    return JSONResponse(status_code=500, content={"detail": "Internal server error."})


def get_tenant_context(authorization: str | None = Header(default=None)) -> TenantContext:
    if not authorization or not authorization.lower().startswith("bearer "):
        raise HTTPException(status_code=401, detail="Missing bearer token.")
    token = authorization.split(" ", 1)[1].strip()
    try:
        return verify_tenant_jwt(token, settings.jwt_signing_secret)
    except AuthorizationError as exc:
        raise HTTPException(status_code=401, detail=str(exc)) from exc


class WorkspaceCreateBody(BaseModel):
    brand_name: str = Field(min_length=2, max_length=120)
    slug: str = Field(min_length=2, max_length=64)


class ConnectorCreateBody(BaseModel):
    workspace_id: str
    platform: str
    channel: str = "main"
    mode: str = "CSV_AUTO_INGEST"


class CsvIngestBody(BaseModel):
    workspace_id: str
    platform: str
    channel: str = "main"
    report_kind: str = "campaign"
    csv_text: str = Field(min_length=1, max_length=MAX_CSV_CHARS)


class CopilotQueryBody(BaseModel):
    workspace_id: str
    question: str = Field(min_length=2, max_length=1000)
    start_date: str
    end_date: str


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok", "region": settings.aws_region, "env": settings.app_env}


@app.get("/api/v1/workspaces")
def list_workspaces(ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    return {"tenant_id": ctx.tenant_id, "workspaces": store.list_workspaces(ctx)}


@app.post("/api/v1/workspaces", status_code=201)
def create_workspace(body: WorkspaceCreateBody, ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        return store.create_workspace(ctx, body.brand_name, body.slug)
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc


@app.get("/api/v1/connectors")
def list_connectors(
    workspace_id: str | None = Query(default=None),
    ctx: TenantContext = Depends(get_tenant_context),
) -> dict[str, object]:
    try:
        return {"connectors": store.list_connectors(ctx, workspace_id=workspace_id)}
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc


@app.post("/api/v1/connectors", status_code=201)
def create_connector(body: ConnectorCreateBody, ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        return provision_zero_terminal_connector(
            store,
            ctx,
            workspace_id=body.workspace_id,
            platform=body.platform,
            channel=body.channel,
            mode=body.mode,
        )
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/v1/connectors/{connector_id}/revoke")
def revoke_connector(connector_id: str, ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        return store.revoke_connector(ctx, connector_id)
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.post("/api/v1/ingest/csv")
def ingest_csv(body: CsvIngestBody, ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        parsed = parse_report_csv(
            body.csv_text,
            platform=body.platform,
            channel=body.channel,
            report_kind=body.report_kind,
        )
        if parsed["report_kind"] == "campaign":
            count = store.upsert_daily_metrics(ctx, body.workspace_id, parsed["rows"])
        elif parsed["report_kind"] == "placement":
            count = store.upsert_daily_placements(ctx, body.workspace_id, parsed["rows"])
        else:
            count = store.upsert_daily_keywords(ctx, body.workspace_id, parsed["rows"])
        return {"ingested_rows": count, "errors": parsed["errors"], "report_kind": parsed["report_kind"]}
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/v1/analytics/dod")
def analytics_dod(
    workspace_id: str,
    start_date: str,
    end_date: str,
    campaign_id: str | None = None,
    ctx: TenantContext = Depends(get_tenant_context),
) -> dict[str, object]:
    try:
        return compute_workspace_dod(
            daily_metrics=store.query_daily_metrics(ctx, workspace_id, start_date, end_date, campaign_id),
            daily_placements=store.query_daily_placements(ctx, workspace_id, start_date, end_date, campaign_id),
            daily_keywords=store.query_daily_keywords(ctx, workspace_id, start_date, end_date, campaign_id),
            start_date=start_date,
            end_date=end_date,
        )
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc


@app.get("/api/v1/insights/cards")
def insight_cards(
    workspace_id: str,
    start_date: str,
    end_date: str,
    ctx: TenantContext = Depends(get_tenant_context),
) -> dict[str, object]:
    try:
        dod = compute_workspace_dod(
            daily_metrics=store.query_daily_metrics(ctx, workspace_id, start_date, end_date),
            daily_placements=store.query_daily_placements(ctx, workspace_id, start_date, end_date),
            daily_keywords=store.query_daily_keywords(ctx, workspace_id, start_date, end_date),
            start_date=start_date,
            end_date=end_date,
        )
        return {"cards": generate_insight_cards(dod)}
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc


@app.post("/api/v1/copilot/query")
def copilot_query(body: CopilotQueryBody, ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        return answer_copilot_question(
            store,
            ctx,
            workspace_id=body.workspace_id,
            question=body.question,
            start_date=body.start_date,
            end_date=body.end_date,
        )
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc


@app.get("/api/v1/audit-logs")
def audit_logs(ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        return {"logs": store.list_audit_logs(ctx)}
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc


@app.post("/api/v1/tenant/export")
def tenant_export(ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        return store.export_tenant_bundle(ctx)
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc


@app.post("/api/v1/tenant/purge")
def tenant_purge(ctx: TenantContext = Depends(get_tenant_context)) -> dict[str, object]:
    try:
        return store.purge_tenant_data(ctx)
    except AuthorizationError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
