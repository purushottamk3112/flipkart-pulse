# AdPulse Enterprise — Universal Multi-Tenant Retail Media & Agentic Copilot Platform

> **Isolation Notice:** This repository is completely independent from any single-agency internal monitoring tool. It contains **zero** real client data, credentials, session profiles, or identifiers. All sample data is synthetic.

## Architecture Overview

- **Region & Residency:** Designed for `ap-south-1` (Mumbai, India) — aligned with **India DPDP Act 2023** & **SOC 2 Type II** readiness.
- **Hard Multi-Tenant Isolation:** Every database table enforces PostgreSQL **Row-Level Security (`FORCE ROW LEVEL SECURITY`)** scoped to `app.current_tenant_id`, injected strictly from verified server JWTs.
- **Zero-Terminal Client Onboarding:**
  1. **Scheduled CSV / XLSX Auto-Ingest** (Flipkart Ads, Blinkit, Zepto, Swiggy Instamart, Amazon Ads) — zero credentials, zero scripts, fastest InfoSec approval.
  2. **Delegated Read-Only Viewer Invite** — client grants a dedicated read-only service seat inside their ad account and can revoke access in one click.
  3. **Official APIs (Pluggable `PlatformConnector`)** — drop-in OAuth 2.0 connectors when partner APIs are approved.
- **PulseIQ Agentic Copilot:** Strictly read-only, parameterized semantic tools scoped to `(tenant_id, allowed_workspace_ids)`. Never writes raw SQL, never mutates ad spend, and uses Zero-Data-Retention (ZDR) LLM providers so client data is never retained or trained on.

## Repository Layout

- `infra/postgres/001_init_rls.sql` — Multi-tenant Postgres schema, `FORCE RLS`, immutable audit log trigger.
- `docker-compose.yml` — Local enterprise staging stack (Postgres 16 + Redis 7).
- `apps/api/` — FastAPI multi-tenant backend, security layer, connectors, DoD/insight engines, PulseIQ copilot, and isolation tests.
- `apps/web/` — Next.js enterprise portal (synthetic demo tenant).

## Quick Start (Local Development)

### Backend API & Isolation Tests
```bash
cd apps/api
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe -m unittest discover -s tests -v
.venv\Scripts\python.exe -m uvicorn app.main:app --reload --port 8000
```

### Staging Postgres + Redis
```bash
docker compose up -d
```

### Enterprise Web Portal
```bash
cd apps/web
npm install
npm run dev
```
