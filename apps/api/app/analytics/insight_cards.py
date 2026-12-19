"""GobbleCube Flow-style ranked actionable insight cards (read-only recommendations)."""

from __future__ import annotations

from typing import Any


def generate_insight_cards(dod_summary: dict[str, Any]) -> list[dict[str, Any]]:
    """Convert raw DoD/anomaly diagnostics into prioritized action cards for agency teams."""
    cards: list[dict[str, Any]] = []

    for c in dod_summary.get("exhausted_campaigns", []):
        roas = c.get("roas") or 0.0
        if roas >= 2.0 or c.get("spend", 0) >= 500:
            est_upside = round(float(c.get("spend") or 0.0) * 0.35 * max(roas, 1.0), 2)
            cards.append(
                {
                    "priority": "CRITICAL" if roas >= 2.5 else "WARNING",
                    "module": "Budget Sufficiency",
                    "title": f"High-Value Campaign Exhausted: {c['campaign_name']}",
                    "recommendation": (
                        f"Went Out of Budget on {c['metric_date']} (ROAS {roas:.2f}). "
                        f"Review daily cap to avoid losing ~₹{est_upside:,.0f} est. revenue (manual approval required)."
                    ),
                    "platform": c["platform"],
                    "metric_date": c["metric_date"],
                    "estimated_impact_inr": est_upside,
                }
            )

    wasted = dod_summary.get("wasted_keywords", [])
    if wasted:
        top_w = wasted[0]
        total_waste = round(sum(float(k["spend"]) for k in wasted), 2)
        cards.append(
            {
                "priority": "WARNING",
                "module": "Keyword Efficiency",
                "title": f"₹{total_waste:,.0f} Spent on Zero-Order Keywords",
                "recommendation": (
                    f"Top zero-order term '{top_w['keyword']}' ({top_w['match_type']}) spent ₹{top_w['spend']:,.2f}. "
                    "Review negative-keyword / bid adjustments with brand owner."
                ),
                "platform": "multi",
                "metric_date": dod_summary.get("end_date"),
                "estimated_impact_inr": total_waste,
            }
        )

    for mp in dod_summary.get("missing_points", []):
        if mp["category"] in ("MISSING_REPORT_DAY", "DOD_ROAS_DROP", "ZERO_SPEND_ACTIVE"):
            cards.append(
                {
                    "priority": "WARNING",
                    "module": "Data & Delivery Diagnostics",
                    "title": mp["category"].replace("_", " ").title(),
                    "recommendation": mp["details"],
                    "platform": "multi",
                    "metric_date": mp["metric_date"],
                    "estimated_impact_inr": 0.0,
                }
            )

    order = {"CRITICAL": 0, "WARNING": 1, "OPPORTUNITY": 2}
    cards.sort(key=lambda x: (order.get(x["priority"], 9), -float(x.get("estimated_impact_inr") or 0.0)))
    return cards
