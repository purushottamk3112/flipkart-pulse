"""Cross-tenant isolation, RBAC, multi-channel CSV, DoD, insight cards & PulseIQ tests."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path

API_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(API_DIR))

from app.analytics.dod_engine import compute_workspace_dod
from app.analytics.insight_cards import generate_insight_cards
from app.connectors.csv_ingest import parse_report_csv
from app.connectors.delegated_viewer import provision_zero_terminal_connector
from app.copilot.pulseiq import answer_copilot_question
from app.security import (
    AuthorizationError,
    TenantContext,
    issue_tenant_jwt,
    scrub_pii_for_llm,
    safe_spreadsheet_cell,
    verify_tenant_jwt,
)
from app.store import TenantIsolatedStore


class TestEnterpriseIsolationAndCore(unittest.TestCase):
    def setUp(self) -> None:
        self.secret = "test-enterprise-secret-key-64-chars-long-minimum-for-hs256-check"
        self.store = TenantIsolatedStore(":memory:")

        self.tenant_a = self.store.create_tenant("Agency Alpha (Synthetic)", tenant_id="tenant-a")
        self.tenant_b = self.store.create_tenant("Agency Beta (Synthetic)", tenant_id="tenant-b")

        self.ctx_a_owner = TenantContext("tenant-a", "u-a1", "owner@alpha.example", "OWNER", frozenset())
        self.ctx_b_owner = TenantContext("tenant-b", "u-b1", "owner@beta.example", "OWNER", frozenset())

        self.ws_a = self.store.create_workspace(self.ctx_a_owner, "Acme Demo Brand", "acme-demo")
        self.ws_b = self.store.create_workspace(self.ctx_b_owner, "Globex Demo Brand", "globex-demo")

        # Least-privilege RBAC: ANALYST & VIEWER are scoped explicitly to assigned workspace(s).
        ws_a_scope = frozenset([self.ws_a["workspace_id"]])
        self.ctx_a_viewer = TenantContext("tenant-a", "u-a2", "viewer@alpha.example", "VIEWER", ws_a_scope)
        self.ctx_a_analyst = TenantContext("tenant-a", "u-a3", "analyst@alpha.example", "ANALYST", ws_a_scope)

    def test_jwt_issue_verify_and_tamper_rejection(self) -> None:
        token = issue_tenant_jwt(
            secret=self.secret,
            tenant_id="tenant-a",
            user_id="u-a1",
            email="owner@alpha.example",
            role="OWNER",
        )
        ctx = verify_tenant_jwt(token, self.secret)
        self.assertEqual(ctx.tenant_id, "tenant-a")
        self.assertEqual(ctx.role, "OWNER")

        tampered = token[:-3] + ("AAA" if not token.endswith("AAA") else "BBB")
        with self.assertRaises(AuthorizationError):
            verify_tenant_jwt(tampered, self.secret)
        with self.assertRaises(AuthorizationError):
            verify_tenant_jwt(token, "wrong-secret")

    def test_cross_tenant_isolation_blocks_all_leaks(self) -> None:
        # Ingest synthetic data into Tenant A
        csv_a = (
            "Date,Campaign ID,Campaign Name,Status,Spend,Impressions,Clicks,Orders,Revenue\n"
            "2026-12-17,CMP-A1,Alpha_Demo_PLA,Active,1200,5000,100,12,3600\n"
        )
        parsed = parse_report_csv(csv_a, platform="flipkart")
        self.store.upsert_daily_metrics(self.ctx_a_owner, self.ws_a["workspace_id"], parsed["rows"])

        conn_a = provision_zero_terminal_connector(
            self.store, self.ctx_a_owner, workspace_id=self.ws_a["workspace_id"],
            platform="flipkart", channel="minutes", mode="DELEGATED_VIEWER",
        )

        # Tenant B must see zero rows from Tenant A workspace & fail to revoke Tenant A connector
        self.assertEqual(self.store.query_daily_metrics(self.ctx_b_owner, self.ws_a["workspace_id"], "2026-12-01", "2026-12-31"), [])
        self.assertEqual(self.store.list_workspaces(self.ctx_b_owner)[0]["workspace_id"], self.ws_b["workspace_id"])
        self.assertEqual(len(self.store.list_connectors(self.ctx_b_owner)), 0)
        with self.assertRaises(KeyError):
            self.store.revoke_connector(self.ctx_b_owner, conn_a["connector_id"])
        with self.assertRaises(KeyError):
            self.store.upsert_daily_metrics(self.ctx_b_owner, self.ws_a["workspace_id"], parsed["rows"])

        # Copilot queried by Tenant B against Tenant A's workspace ID must return ₹0 spend (never leak!)
        res_b = answer_copilot_question(
            self.store, self.ctx_b_owner,
            workspace_id=self.ws_a["workspace_id"],
            question="Summarize spend and revenue",
            start_date="2026-12-17", end_date="2026-12-17",
        )
        self.assertEqual(res_b["summary"]["total_spend"], 0.0)

    def test_rbac_enforcement_and_dpdp_export_purge(self) -> None:
        with self.assertRaises(AuthorizationError):
            self.store.create_workspace(self.ctx_a_viewer, "Unauthorized WS", "unauth")
        with self.assertRaises(AuthorizationError):
            self.store.upsert_daily_metrics(self.ctx_a_viewer, self.ws_a["workspace_id"], [])
        with self.assertRaises(AuthorizationError):
            self.store.list_audit_logs(self.ctx_a_analyst)
        with self.assertRaises(AuthorizationError):
            self.store.purge_tenant_data(self.ctx_a_analyst)

        bundle = self.store.export_tenant_bundle(self.ctx_a_owner)
        self.assertEqual(bundle["tenant_id"], "tenant-a")
        purged = self.store.purge_tenant_data(self.ctx_a_owner)
        self.assertEqual(purged["status"], "PURGED")
        self.assertEqual(self.store.list_workspaces(self.ctx_a_owner), [])

    def test_multichannel_csv_dod_insights_and_pulseiq(self) -> None:
        # Test Blinkit/Amazon/Flipkart column aliases
        camp_csv = (
            "day,cid,campaign,state,cost,views,engagements,conversions,sales\n"
            "2026-12-15,C1,Demo_Top_Search,Active,1000,4000,100,15,3500\n"
            "2026-12-16,C1,Demo_Top_Search,Out of Budget,500,2000,50,5,1400\n"
            "2026-12-18,C2,Demo_Zero_Spend,Active,0,0,0,0,0\n"
        )
        kw_csv = (
            "date,campaign_id,search_term,match_type,cost,clicks,orders,revenue\n"
            "2026-12-16,C1,organic soap,EXACT,850,40,0,0\n"
        )
        pl_csv = (
            "date,campaign_id,placement,spend,impressions,clicks,orders,revenue\n"
            "2026-12-16,C1,Top of Search,400,1200,40,4,1100\n"
            "2026-12-16,C1,Product Page,100,800,10,1,300\n"
        )
        c_rows = parse_report_csv(camp_csv, platform="blinkit")["rows"]
        k_rows = parse_report_csv(kw_csv, platform="amazon", report_kind="keyword")["rows"]
        p_rows = parse_report_csv(pl_csv, platform="flipkart", report_kind="placement")["rows"]
        self.store.upsert_daily_metrics(self.ctx_a_analyst, self.ws_a["workspace_id"], c_rows)
        self.store.upsert_daily_keywords(self.ctx_a_analyst, self.ws_a["workspace_id"], k_rows)
        self.store.upsert_daily_placements(self.ctx_a_analyst, self.ws_a["workspace_id"], p_rows)

        dod = compute_workspace_dod(
            daily_metrics=self.store.query_daily_metrics(self.ctx_a_viewer, self.ws_a["workspace_id"], "2026-12-15", "2026-12-18"),
            daily_placements=self.store.query_daily_placements(self.ctx_a_viewer, self.ws_a["workspace_id"], "2026-12-15", "2026-12-18"),
            daily_keywords=self.store.query_daily_keywords(self.ctx_a_viewer, self.ws_a["workspace_id"], "2026-12-15", "2026-12-18"),
            start_date="2026-12-15", end_date="2026-12-18",
        )
        cats = {mp["category"] for mp in dod["missing_points"]}
        self.assertIn("MISSING_REPORT_DAY", cats)  # 2026-12-17 missing
        self.assertIn("DOD_SPEND_DROP", cats)      # 1000 -> 500 (-50%)
        self.assertIn("ZERO_SPEND_ACTIVE", cats)   # C2 Active with ₹0 spend
        self.assertAlmostEqual(dod["placements"][0]["spend_share_pct"], 80.0)
        self.assertEqual(dod["wasted_keywords"][0]["keyword"], "organic soap")

        cards = generate_insight_cards(dod)
        self.assertGreaterEqual(len(cards), 3)
        self.assertEqual(cards[0]["priority"], "CRITICAL")

        # PulseIQ PII scrubbing + citations
        ans = answer_copilot_question(
            self.store, self.ctx_a_viewer,
            workspace_id=self.ws_a["workspace_id"],
            question="Which keywords wasted money and which campaigns exhausted? Contact ops@agency.com 9876543210",
            start_date="2026-12-15", end_date="2026-12-18",
        )
        self.assertNotIn("ops@agency.com", ans["question_sanitized"])
        self.assertNotIn("9876543210", ans["question_sanitized"])
        self.assertIn("organic soap", ans["answer"])
        self.assertIn("Demo_Top_Search", ans["answer"])
        self.assertTrue(ans["citations"]["zdr_compliant"])

        self.assertNotIn("sb_secret_", scrub_pii_for_llm("leak sb_secret_ABCDEF123456"))

    def test_security_alg_none_same_tenant_workspace_and_csv_guards(self) -> None:
        import base64
        import json as _json

        # 1. alg:none downgrade attack rejected
        hdr = base64.urlsafe_b64encode(b'{"alg":"none","typ":"JWT"}').rstrip(b"=").decode()
        pld = base64.urlsafe_b64encode(
            _json.dumps({"sub": "u-a1", "tid": "tenant-a", "role": "OWNER", "exp": 9999999999}).encode()
        ).rstrip(b"=").decode()
        with self.assertRaises(AuthorizationError):
            verify_tenant_jwt(f"{hdr}.{pld}.", self.secret)
        with self.assertRaises(AuthorizationError):
            verify_tenant_jwt("a.b.c", "short-secret")

        # 2. Same-tenant cross-workspace isolation (Chinese wall within agency)
        ws_a2 = self.store.create_workspace(self.ctx_a_owner, "Second Brand Demo", "second-demo")
        with self.assertRaises(AuthorizationError):
            self.store.query_daily_metrics(self.ctx_a_analyst, ws_a2["workspace_id"], "2026-12-01", "2026-12-31")
        with self.assertRaises(AuthorizationError):
            self.store.upsert_daily_metrics(self.ctx_a_analyst, ws_a2["workspace_id"], [])

        # 3. CSV negative metrics blocked & formula-injection guard
        neg_csv = "date,campaign_id,spend\n2026-12-17,C1,-500\n"
        parsed_neg = parse_report_csv(neg_csv, platform="flipkart")
        self.assertEqual(parsed_neg["rows"], [])
        self.assertEqual(len(parsed_neg["errors"]), 1)

        with self.assertRaises(ValueError):
            parse_report_csv("x" * 5_000_005, platform="flipkart")

        self.assertEqual(safe_spreadsheet_cell("=CMD|calc"), "'=CMD|calc")
        self.assertEqual(safe_spreadsheet_cell("Clean Name"), "Clean Name")


if __name__ == "__main__":
    unittest.main(verbosity=2)
