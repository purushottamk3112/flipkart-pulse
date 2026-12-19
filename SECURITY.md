# Security, Privacy & Corporate Compliance Policy

1. **Zero Shared State:** Never import cookies, credentials, `.env` values, databases, or client campaign records from external single-agency tools into this repository.
2. **Fail-Closed Authentication:** Production startup requires explicit `JWT_SIGNING_SECRET`, `CREDENTIAL_ENCRYPTION_KEY`, and `DATABASE_URL`. Weak or missing secrets refuse to boot when `APP_ENV=production`.
3. **Mandatory Tenant Isolation:** Every query runs inside a tenant-scoped context (`tenant_id` extracted strictly from the verified JWT, never trusted from request bodies or query strings). Postgres tables enforce `FORCE ROW LEVEL SECURITY`.
4. **RBAC Hierarchy:**
   - `VIEWER`: Read dashboards, DoD analytics, insight cards, and ask PulseIQ copilot.
   - `ANALYST`: `VIEWER` + upload/ingest CSV reports & export workspace reports.
   - `ADMIN`: `ANALYST` + manage workspaces, delegated viewer invites, and view immutable audit logs.
   - `OWNER`: `ADMIN` + full DPDP tenant export & cryptographic purge.
5. **Read-Only Safety:** Platform connectors and PulseIQ AI tools are strictly read-only. No autonomous writes to bids, budgets, or campaign statuses.
6. **Zero-Data-Retention AI:** Before any optional LLM call, identifiers and secrets are scrubbed by `scrub_pii_for_llm()`. Prompts only receive aggregated tenant-scoped tool outputs, and enterprise ZDR agreements prohibit model training.
7. **Immutable Audit Trail:** `audit_logs` rejects `UPDATE` and `DELETE` via Postgres trigger.
8. **DPDP Act 2023 Readiness:** Built-in `/api/v1/tenant/export` (data portability) and `/api/v1/tenant/purge` (right to erasure, `OWNER`-only).
