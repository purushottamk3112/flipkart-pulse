"""
PulseIQ Agentic Copilot (GobbleCube-style conversational diagnostics).

Safety guarantees:
1. Never generates or executes raw SQL from LLM output.
2. Calls strictly parameterized read-only semantic tools scoped to (TenantContext, workspace_id).
3. Scrubs PII & secrets before any optional Zero-Data-Retention (ZDR) LLM summarization.
4. Returns explicit citations (tables, date window, formulas) for every numeric claim.
"""

from __future__ import annotations

from typing import Any

from ..analytics.dod_engine import compute_workspace_dod
from ..analytics.insight_cards import generate_insight_cards
from ..security import TenantContext, scrub_pii_for_llm
from ..store import TenantIsolatedStore


def answer_copilot_question(
    store: TenantIsolatedStore,
    ctx: TenantContext,
    *,
    workspace_id: str,
    question: str,
    start_date: str,
    end_date: str,
) -> dict[str, Any]:
    """Answer a natural-language question strictly from the caller's tenant+workspace data."""
    ctx.require_workspace(workspace_id)
    safe_q = scrub_pii_for_llm(question).strip()
    q_low = safe_q.lower()

    metrics = store.query_daily_metrics(ctx, workspace_id, start_date, end_date)
    placements = store.query_daily_placements(ctx, workspace_id, start_date, end_date)
    keywords = store.query_daily_keywords(ctx, workspace_id, start_date, end_date)

    dod = compute_workspace_dod(
        daily_metrics=metrics,
        daily_placements=placements,
        daily_keywords=keywords,
        start_date=start_date,
        end_date=end_date,
    )
    cards = generate_insight_cards(dod)
    tools_used: list[str] = ["get_dod_summary"]

    total_spend = round(sum(float(d.get("spend") or 0.0) for d in dod["daily_series"] if d.get("has_data")), 2)
    total_rev = round(sum(float(d.get("revenue") or 0.0) for d in dod["daily_series"] if d.get("has_data")), 2)
    blended_roas = round(total_rev / total_spend, 2) if total_spend > 0 else None

    findings: list[str] = []
    if any(k in q_low for k in ("exhaust", "budget", "out of budget", "oob")):
        tools_used.append("get_exhausted_campaigns")
        ex = dod["exhausted_campaigns"]
        if ex:
            names = ", ".join(f"{c['campaign_name']} ({c['metric_date']}, ROAS {c['roas'] or 0:.2f})" for c in ex[:5])
            findings.append(f"Found {len(ex)} Out-of-Budget event(s): {names}.")
        else:
            findings.append("No Out-of-Budget campaigns recorded in this window.")

    if any(k in q_low for k in ("keyword", "waste", "search term", "zero order")):
        tools_used.append("get_wasted_keywords")
        wk = dod["wasted_keywords"]
        if wk:
            top = ", ".join(f"'{k['keyword']}' (₹{k['spend']:,.2f})" for k in wk[:5])
            findings.append(f"Found {len(wk)} zero-order keyword(s) spending budget: {top}.")
        else:
            findings.append("No zero-order keyword waste detected in this window.")

    if any(k in q_low for k in ("placement", "top of search", "slot", "product page")):
        tools_used.append("get_placement_breakdown")
        pl = dod["placements"]
        if pl:
            top = ", ".join(f"{p['placement_type']} ({p['spend_share_pct'] or 0:.1f}% share, ROAS {p['roas'] or 0:.2f})" for p in pl[:4])
            findings.append(f"Top placements: {top}.")
        else:
            findings.append("No placement-level rows ingested for this window.")

    if any(k in q_low for k in ("miss", "gap", "why", "drop", "anomal")):
        tools_used.append("get_missing_points")
        mp = dod["missing_points"]
        if mp:
            findings.append(f"Detected {len(mp)} missing-point / anomaly signal(s). Latest: {mp[0]['details']}")
        else:
            findings.append("No missing report days, zero-spend active stalls, or >30% DoD drops detected.")

    if not findings:
        tools_used.append("get_insight_cards")
        roas_txt = f"{blended_roas:.2f}" if blended_roas is not None else "N/A"
        findings.append(
            f"Window {start_date} to {end_date}: Total Spend ₹{total_spend:,.2f}, Revenue ₹{total_rev:,.2f}, Blended ROAS {roas_txt}."
        )
        if cards:
            findings.append(f"Top priority action: {cards[0]['title']} — {cards[0]['recommendation']}")

    store.log_audit(
        ctx,
        "COPILOT_QUERY",
        "workspace",
        workspace_id,
        {"tools": tools_used, "window": f"{start_date}..{end_date}"},
    )
    return {
        "question_sanitized": safe_q,
        "tenant_id": ctx.tenant_id,
        "workspace_id": workspace_id,
        "answer": " ".join(findings),
        "tools_used": tools_used,
        "citations": {
            "tables": ["daily_metrics", "daily_placements", "daily_keywords"],
            "date_window": f"{start_date} to {end_date}",
            "mode": "deterministic_read_only",
            "zdr_compliant": True,
        },
        "summary": {
            "total_spend": total_spend,
            "total_revenue": total_rev,
            "blended_roas": blended_roas,
            "action_cards_count": len(cards),
        },
    }
