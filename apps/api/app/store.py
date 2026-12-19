"""Tenant-isolated data store enforcing strict tenant_id scoping (mirrors Postgres RLS)."""

from __future__ import annotations

import json
import sqlite3
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .security import TenantContext


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


class TenantIsolatedStore:
    """
    SQLite-backed tenant-isolated repository for local dev & automated security testing.
    Production deployments point to PostgreSQL using infra/postgres/001_init_rls.sql
    with FORCE ROW LEVEL SECURITY and SET LOCAL app.current_tenant_id.
    """

    def __init__(self, db_path: str | Path = ":memory:") -> None:
        self._db_path = str(db_path)
        self._conn = sqlite3.connect(self._db_path, check_same_thread=False)
        self._conn.row_factory = sqlite3.Row
        self._conn.execute("PRAGMA foreign_keys = ON;")
        self._init_schema()

    def _init_schema(self) -> None:
        self._conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS tenants (
                tenant_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                data_region TEXT NOT NULL DEFAULT 'ap-south-1',
                status TEXT NOT NULL DEFAULT 'ACTIVE',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS workspaces (
                workspace_id TEXT PRIMARY KEY,
                tenant_id TEXT NOT NULL REFERENCES tenants(tenant_id) ON DELETE CASCADE,
                brand_name TEXT NOT NULL,
                slug TEXT NOT NULL,
                created_at TEXT NOT NULL,
                UNIQUE (tenant_id, slug)
            );

            CREATE TABLE IF NOT EXISTS connector_configs (
                connector_id TEXT PRIMARY KEY,
                tenant_id TEXT NOT NULL REFERENCES tenants(tenant_id) ON DELETE CASCADE,
                workspace_id TEXT NOT NULL REFERENCES workspaces(workspace_id) ON DELETE CASCADE,
                platform TEXT NOT NULL,
                channel TEXT NOT NULL,
                mode TEXT NOT NULL,
                status TEXT NOT NULL,
                service_identity_email TEXT,
                ingest_address TEXT,
                last_synced_at TEXT,
                created_at TEXT NOT NULL,
                revoked_at TEXT
            );

            CREATE TABLE IF NOT EXISTS daily_metrics (
                tenant_id TEXT NOT NULL REFERENCES tenants(tenant_id) ON DELETE CASCADE,
                workspace_id TEXT NOT NULL REFERENCES workspaces(workspace_id) ON DELETE CASCADE,
                platform TEXT NOT NULL,
                channel TEXT NOT NULL,
                metric_date TEXT NOT NULL,
                campaign_id TEXT NOT NULL,
                campaign_name TEXT NOT NULL,
                ad_type TEXT,
                status TEXT NOT NULL DEFAULT 'Unknown',
                budget REAL,
                spend REAL NOT NULL DEFAULT 0,
                impressions INTEGER NOT NULL DEFAULT 0,
                clicks INTEGER NOT NULL DEFAULT 0,
                orders INTEGER NOT NULL DEFAULT 0,
                revenue REAL NOT NULL DEFAULT 0,
                source TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (tenant_id, workspace_id, platform, metric_date, campaign_id)
            );

            CREATE TABLE IF NOT EXISTS daily_placements (
                tenant_id TEXT NOT NULL REFERENCES tenants(tenant_id) ON DELETE CASCADE,
                workspace_id TEXT NOT NULL REFERENCES workspaces(workspace_id) ON DELETE CASCADE,
                platform TEXT NOT NULL,
                metric_date TEXT NOT NULL,
                campaign_id TEXT NOT NULL,
                placement_type TEXT NOT NULL,
                views INTEGER NOT NULL DEFAULT 0,
                clicks INTEGER NOT NULL DEFAULT 0,
                spend REAL NOT NULL DEFAULT 0,
                orders INTEGER NOT NULL DEFAULT 0,
                revenue REAL NOT NULL DEFAULT 0,
                source TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (tenant_id, workspace_id, platform, metric_date, campaign_id, placement_type)
            );

            CREATE TABLE IF NOT EXISTS daily_keywords (
                tenant_id TEXT NOT NULL REFERENCES tenants(tenant_id) ON DELETE CASCADE,
                workspace_id TEXT NOT NULL REFERENCES workspaces(workspace_id) ON DELETE CASCADE,
                platform TEXT NOT NULL,
                metric_date TEXT NOT NULL,
                campaign_id TEXT NOT NULL,
                keyword TEXT NOT NULL,
                match_type TEXT NOT NULL DEFAULT 'UNKNOWN',
                views INTEGER NOT NULL DEFAULT 0,
                clicks INTEGER NOT NULL DEFAULT 0,
                spend REAL NOT NULL DEFAULT 0,
                orders INTEGER NOT NULL DEFAULT 0,
                revenue REAL NOT NULL DEFAULT 0,
                source TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (tenant_id, workspace_id, platform, metric_date, campaign_id, keyword, match_type)
            );

            CREATE TABLE IF NOT EXISTS audit_logs (
                audit_id INTEGER PRIMARY KEY AUTOINCREMENT,
                tenant_id TEXT NOT NULL,
                actor_user_id TEXT,
                actor_email TEXT,
                action TEXT NOT NULL,
                resource_type TEXT NOT NULL,
                resource_id TEXT,
                metadata_json TEXT NOT NULL DEFAULT '{}',
                created_at TEXT NOT NULL
            );
            """
        )
        self._conn.commit()

    def create_tenant(self, name: str, tenant_id: str | None = None, region: str = "ap-south-1") -> dict[str, Any]:
        tid = tenant_id or str(uuid.uuid4())
        now = _utc_now_iso()
        self._conn.execute(
            "INSERT INTO tenants (tenant_id, name, data_region, status, created_at) VALUES (?, ?, ?, 'ACTIVE', ?)",
            (tid, name, region, now),
        )
        self._conn.commit()
        return {"tenant_id": tid, "name": name, "data_region": region, "status": "ACTIVE", "created_at": now}

    def create_workspace(self, ctx: TenantContext, brand_name: str, slug: str, workspace_id: str | None = None) -> dict[str, Any]:
        ctx.require_role("ADMIN")
        wid = workspace_id or str(uuid.uuid4())
        now = _utc_now_iso()
        self._conn.execute(
            "INSERT INTO workspaces (workspace_id, tenant_id, brand_name, slug, created_at) VALUES (?, ?, ?, ?, ?)",
            (wid, ctx.tenant_id, brand_name, slug, now),
        )
        self.log_audit(ctx, "WORKSPACE_CREATED", "workspace", wid, {"brand_name": brand_name})
        self._conn.commit()
        return {"workspace_id": wid, "tenant_id": ctx.tenant_id, "brand_name": brand_name, "slug": slug, "created_at": now}

    def list_workspaces(self, ctx: TenantContext) -> list[dict[str, Any]]:
        rows = self._conn.execute(
            "SELECT * FROM workspaces WHERE tenant_id = ? ORDER BY brand_name ASC",
            (ctx.tenant_id,),
        ).fetchall()
        return [dict(r) for r in rows if ctx.can_access_workspace(r["workspace_id"])]

    def register_connector(
        self,
        ctx: TenantContext,
        *,
        workspace_id: str,
        platform: str,
        channel: str,
        mode: str,
        status: str,
        service_identity_email: str | None = None,
        ingest_address: str | None = None,
    ) -> dict[str, Any]:
        ctx.require_role("ADMIN")
        ctx.require_workspace(workspace_id)
        ws = self._conn.execute(
            "SELECT workspace_id FROM workspaces WHERE tenant_id = ? AND workspace_id = ?",
            (ctx.tenant_id, workspace_id),
        ).fetchone()
        if not ws:
            raise KeyError("Workspace not found in tenant.")
        cid = str(uuid.uuid4())
        now = _utc_now_iso()
        self._conn.execute(
            """
            INSERT INTO connector_configs (
                connector_id, tenant_id, workspace_id, platform, channel, mode, status,
                service_identity_email, ingest_address, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (cid, ctx.tenant_id, workspace_id, platform, channel, mode, status, service_identity_email, ingest_address, now),
        )
        self.log_audit(ctx, "CONNECTOR_REGISTERED", "connector", cid, {"platform": platform, "mode": mode})
        self._conn.commit()
        return self.get_connector(ctx, cid)

    def get_connector(self, ctx: TenantContext, connector_id: str) -> dict[str, Any]:
        row = self._conn.execute(
            "SELECT * FROM connector_configs WHERE tenant_id = ? AND connector_id = ?",
            (ctx.tenant_id, connector_id),
        ).fetchone()
        if not row or not ctx.can_access_workspace(row["workspace_id"]):
            raise KeyError("Connector not found.")
        return dict(row)

    def list_connectors(self, ctx: TenantContext, workspace_id: str | None = None) -> list[dict[str, Any]]:
        if workspace_id:
            ctx.require_workspace(workspace_id)
            rows = self._conn.execute(
                "SELECT * FROM connector_configs WHERE tenant_id = ? AND workspace_id = ? ORDER BY created_at DESC",
                (ctx.tenant_id, workspace_id),
            ).fetchall()
        else:
            rows = self._conn.execute(
                "SELECT * FROM connector_configs WHERE tenant_id = ? ORDER BY created_at DESC",
                (ctx.tenant_id,),
            ).fetchall()
        return [dict(r) for r in rows if ctx.can_access_workspace(r["workspace_id"])]

    def revoke_connector(self, ctx: TenantContext, connector_id: str) -> dict[str, Any]:
        ctx.require_role("ADMIN")
        existing = self.get_connector(ctx, connector_id)
        now = _utc_now_iso()
        self._conn.execute(
            "UPDATE connector_configs SET status = 'REVOKED', revoked_at = ? WHERE tenant_id = ? AND connector_id = ?",
            (now, ctx.tenant_id, existing["connector_id"]),
        )
        self.log_audit(ctx, "CONNECTOR_REVOKED", "connector", connector_id, {})
        self._conn.commit()
        return self.get_connector(ctx, connector_id)

    def upsert_daily_metrics(self, ctx: TenantContext, workspace_id: str, rows: list[dict[str, Any]]) -> int:
        ctx.require_role("ANALYST")
        ctx.require_workspace(workspace_id)
        ws = self._conn.execute(
            "SELECT workspace_id FROM workspaces WHERE tenant_id = ? AND workspace_id = ?",
            (ctx.tenant_id, workspace_id),
        ).fetchone()
        if not ws:
            raise KeyError("Workspace not found in tenant.")
        now = _utc_now_iso()
        for r in rows:
            self._conn.execute(
                """
                INSERT INTO daily_metrics (
                    tenant_id, workspace_id, platform, channel, metric_date,
                    campaign_id, campaign_name, ad_type, status, budget, spend,
                    impressions, clicks, orders, revenue, source, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(tenant_id, workspace_id, platform, metric_date, campaign_id) DO UPDATE SET
                    campaign_name = excluded.campaign_name,
                    ad_type = excluded.ad_type,
                    status = excluded.status,
                    budget = excluded.budget,
                    spend = excluded.spend,
                    impressions = excluded.impressions,
                    clicks = excluded.clicks,
                    orders = excluded.orders,
                    revenue = excluded.revenue,
                    source = excluded.source,
                    updated_at = excluded.updated_at
                """,
                (
                    ctx.tenant_id, workspace_id, r["platform"], r.get("channel", "main"), r["metric_date"],
                    r["campaign_id"], r["campaign_name"], r.get("ad_type"), r.get("status", "Unknown"),
                    r.get("budget"), float(r.get("spend") or 0.0), int(r.get("impressions") or 0),
                    int(r.get("clicks") or 0), int(r.get("orders") or 0), float(r.get("revenue") or 0.0),
                    r.get("source", "csv_ingest"), now,
                ),
            )
        self.log_audit(ctx, "METRICS_INGESTED", "daily_metrics", workspace_id, {"rows": len(rows)})
        self._conn.commit()
        return len(rows)

    def upsert_daily_keywords(self, ctx: TenantContext, workspace_id: str, rows: list[dict[str, Any]]) -> int:
        ctx.require_role("ANALYST")
        ctx.require_workspace(workspace_id)
        now = _utc_now_iso()
        for r in rows:
            self._conn.execute(
                """
                INSERT INTO daily_keywords (
                    tenant_id, workspace_id, platform, metric_date, campaign_id,
                    keyword, match_type, views, clicks, spend, orders, revenue, source, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(tenant_id, workspace_id, platform, metric_date, campaign_id, keyword, match_type) DO UPDATE SET
                    views = excluded.views,
                    clicks = excluded.clicks,
                    spend = excluded.spend,
                    orders = excluded.orders,
                    revenue = excluded.revenue,
                    source = excluded.source,
                    updated_at = excluded.updated_at
                """,
                (
                    ctx.tenant_id, workspace_id, r["platform"], r["metric_date"], r["campaign_id"],
                    r["keyword"], r.get("match_type", "UNKNOWN"), int(r.get("views") or 0),
                    int(r.get("clicks") or 0), float(r.get("spend") or 0.0),
                    int(r.get("orders") or 0), float(r.get("revenue") or 0.0),
                    r.get("source", "csv_ingest"), now,
                ),
            )
        self._conn.commit()
        return len(rows)

    def upsert_daily_placements(self, ctx: TenantContext, workspace_id: str, rows: list[dict[str, Any]]) -> int:
        ctx.require_role("ANALYST")
        ctx.require_workspace(workspace_id)
        now = _utc_now_iso()
        for r in rows:
            self._conn.execute(
                """
                INSERT INTO daily_placements (
                    tenant_id, workspace_id, platform, metric_date, campaign_id,
                    placement_type, views, clicks, spend, orders, revenue, source, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(tenant_id, workspace_id, platform, metric_date, campaign_id, placement_type) DO UPDATE SET
                    views = excluded.views,
                    clicks = excluded.clicks,
                    spend = excluded.spend,
                    orders = excluded.orders,
                    revenue = excluded.revenue,
                    source = excluded.source,
                    updated_at = excluded.updated_at
                """,
                (
                    ctx.tenant_id, workspace_id, r["platform"], r["metric_date"], r["campaign_id"],
                    r["placement_type"], int(r.get("views") or 0), int(r.get("clicks") or 0),
                    float(r.get("spend") or 0.0), int(r.get("orders") or 0),
                    float(r.get("revenue") or 0.0), r.get("source", "csv_ingest"), now,
                ),
            )
        self._conn.commit()
        return len(rows)

    def query_daily_metrics(
        self,
        ctx: TenantContext,
        workspace_id: str,
        start_date: str,
        end_date: str,
        campaign_id: str | None = None,
    ) -> list[dict[str, Any]]:
        ctx.require_workspace(workspace_id)
        if campaign_id:
            rows = self._conn.execute(
                """
                SELECT * FROM daily_metrics
                WHERE tenant_id = ? AND workspace_id = ? AND metric_date >= ? AND metric_date <= ? AND campaign_id = ?
                ORDER BY metric_date DESC, spend DESC
                """,
                (ctx.tenant_id, workspace_id, start_date, end_date, campaign_id),
            ).fetchall()
        else:
            rows = self._conn.execute(
                """
                SELECT * FROM daily_metrics
                WHERE tenant_id = ? AND workspace_id = ? AND metric_date >= ? AND metric_date <= ?
                ORDER BY metric_date DESC, spend DESC
                """,
                (ctx.tenant_id, workspace_id, start_date, end_date),
            ).fetchall()
        return [dict(r) for r in rows]

    def query_daily_keywords(
        self,
        ctx: TenantContext,
        workspace_id: str,
        start_date: str,
        end_date: str,
        campaign_id: str | None = None,
    ) -> list[dict[str, Any]]:
        ctx.require_workspace(workspace_id)
        if campaign_id:
            rows = self._conn.execute(
                """
                SELECT * FROM daily_keywords
                WHERE tenant_id = ? AND workspace_id = ? AND metric_date >= ? AND metric_date <= ? AND campaign_id = ?
                ORDER BY metric_date DESC, spend DESC
                """,
                (ctx.tenant_id, workspace_id, start_date, end_date, campaign_id),
            ).fetchall()
        else:
            rows = self._conn.execute(
                """
                SELECT * FROM daily_keywords
                WHERE tenant_id = ? AND workspace_id = ? AND metric_date >= ? AND metric_date <= ?
                ORDER BY metric_date DESC, spend DESC
                """,
                (ctx.tenant_id, workspace_id, start_date, end_date),
            ).fetchall()
        return [dict(r) for r in rows]

    def query_daily_placements(
        self,
        ctx: TenantContext,
        workspace_id: str,
        start_date: str,
        end_date: str,
        campaign_id: str | None = None,
    ) -> list[dict[str, Any]]:
        ctx.require_workspace(workspace_id)
        if campaign_id:
            rows = self._conn.execute(
                """
                SELECT * FROM daily_placements
                WHERE tenant_id = ? AND workspace_id = ? AND metric_date >= ? AND metric_date <= ? AND campaign_id = ?
                ORDER BY metric_date DESC, spend DESC
                """,
                (ctx.tenant_id, workspace_id, start_date, end_date, campaign_id),
            ).fetchall()
        else:
            rows = self._conn.execute(
                """
                SELECT * FROM daily_placements
                WHERE tenant_id = ? AND workspace_id = ? AND metric_date >= ? AND metric_date <= ?
                ORDER BY metric_date DESC, spend DESC
                """,
                (ctx.tenant_id, workspace_id, start_date, end_date),
            ).fetchall()
        return [dict(r) for r in rows]

    def log_audit(
        self,
        ctx: TenantContext,
        action: str,
        resource_type: str,
        resource_id: str | None,
        metadata: dict[str, Any],
    ) -> None:
        self._conn.execute(
            """
            INSERT INTO audit_logs (tenant_id, actor_user_id, actor_email, action, resource_type, resource_id, metadata_json, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (ctx.tenant_id, ctx.user_id, ctx.email, action, resource_type, resource_id, json.dumps(metadata), _utc_now_iso()),
        )

    def list_audit_logs(self, ctx: TenantContext, limit: int = 200) -> list[dict[str, Any]]:
        ctx.require_role("ADMIN")
        rows = self._conn.execute(
            "SELECT * FROM audit_logs WHERE tenant_id = ? ORDER BY audit_id DESC LIMIT ?",
            (ctx.tenant_id, limit),
        ).fetchall()
        return [dict(r) for r in rows]

    def export_tenant_bundle(self, ctx: TenantContext) -> dict[str, Any]:
        """DPDP Act 2023 data portability export (OWNER-only)."""
        ctx.require_role("OWNER")
        self.log_audit(ctx, "TENANT_DATA_EXPORTED", "tenant", ctx.tenant_id, {})
        self._conn.commit()
        return {
            "tenant_id": ctx.tenant_id,
            "workspaces": [dict(r) for r in self._conn.execute("SELECT * FROM workspaces WHERE tenant_id = ?", (ctx.tenant_id,)).fetchall()],
            "connectors": [dict(r) for r in self._conn.execute("SELECT * FROM connector_configs WHERE tenant_id = ?", (ctx.tenant_id,)).fetchall()],
            "daily_metrics": [dict(r) for r in self._conn.execute("SELECT * FROM daily_metrics WHERE tenant_id = ?", (ctx.tenant_id,)).fetchall()],
            "daily_placements": [dict(r) for r in self._conn.execute("SELECT * FROM daily_placements WHERE tenant_id = ?", (ctx.tenant_id,)).fetchall()],
            "daily_keywords": [dict(r) for r in self._conn.execute("SELECT * FROM daily_keywords WHERE tenant_id = ?", (ctx.tenant_id,)).fetchall()],
        }

    def purge_tenant_data(self, ctx: TenantContext) -> dict[str, Any]:
        """DPDP Act 2023 right-to-erasure purge (OWNER-only, leaves non-PII purge audit marker)."""
        ctx.require_role("OWNER")
        for tbl in ("daily_keywords", "daily_placements", "daily_metrics", "connector_configs", "workspaces"):
            self._conn.execute(f"DELETE FROM {tbl} WHERE tenant_id = ?", (ctx.tenant_id,))
        self._conn.execute("UPDATE tenants SET status = 'PURGED' WHERE tenant_id = ?", (ctx.tenant_id,))
        self.log_audit(ctx, "TENANT_DATA_PURGED", "tenant", ctx.tenant_id, {"reason": "DPDP_ERASURE"})
        self._conn.commit()
        return {"tenant_id": ctx.tenant_id, "status": "PURGED"}
