"""Pure multi-channel Day-on-Day (DoD) and Missing-Point Diagnostic Engine."""

from __future__ import annotations

from datetime import datetime, timedelta
from typing import Any


def _date_list(start_date: str, end_date: str) -> list[str]:
    s = datetime.strptime(start_date[:10], "%Y-%m-%d").date()
    e = datetime.strptime(end_date[:10], "%Y-%m-%d").date()
    if e < s:
        s, e = e, s
    out: list[str] = []
    cur = s
    while cur <= e:
        out.append(cur.strftime("%Y-%m-%d"))
        cur += timedelta(days=1)
    return out


def _pct(curr: float | None, prev: float | None) -> float | None:
    if curr is None or prev is None or prev <= 0:
        return None
    return round(((curr - prev) / prev) * 100.0, 2)


def _roas(rev: float, spend: float) -> float | None:
    return round(rev / spend, 2) if spend > 0 else None


def compute_workspace_dod(
    *,
    daily_metrics: list[dict[str, Any]],
    daily_placements: list[dict[str, Any]],
    daily_keywords: list[dict[str, Any]],
    start_date: str,
    end_date: str,
) -> dict[str, Any]:
    """Aggregate DoD performance, missing points, exhausted campaigns & wasted keywords."""
    all_dates = _date_list(start_date, end_date)
    by_date: dict[str, dict[str, float | int]] = {}
    exhausted: list[dict[str, Any]] = []
    zero_spend_active: list[dict[str, Any]] = []

    for r in daily_metrics:
        md = str(r["metric_date"])[:10]
        agg = by_date.setdefault(md, {"spend": 0.0, "revenue": 0.0, "orders": 0, "clicks": 0, "impressions": 0, "campaigns": 0})
        sp = float(r.get("spend") or 0.0)
        rv = float(r.get("revenue") or 0.0)
        agg["spend"] = round(float(agg["spend"]) + sp, 2)
        agg["revenue"] = round(float(agg["revenue"]) + rv, 2)
        agg["orders"] = int(agg["orders"]) + int(r.get("orders") or 0)
        agg["clicks"] = int(agg["clicks"]) + int(r.get("clicks") or 0)
        agg["impressions"] = int(agg["impressions"]) + int(r.get("impressions") or 0)
        agg["campaigns"] = int(agg["campaigns"]) + 1

        st = str(r.get("status") or "").lower()
        if "out of budget" in st or "budget_met" in st or "exhausted" in st:
            exhausted.append(
                {
                    "metric_date": md,
                    "campaign_id": r["campaign_id"],
                    "campaign_name": r["campaign_name"],
                    "platform": r["platform"],
                    "spend": sp,
                    "revenue": rv,
                    "roas": _roas(rv, sp),
                }
            )
        if st == "active" and sp == 0:
            zero_spend_active.append(
                {
                    "metric_date": md,
                    "campaign_id": r["campaign_id"],
                    "campaign_name": r["campaign_name"],
                    "platform": r["platform"],
                }
            )

    daily_series: list[dict[str, Any]] = []
    missing_points: list[dict[str, Any]] = []
    prev: dict[str, Any] | None = None
    for d in all_dates:
        agg = by_date.get(d)
        if agg is None:
            daily_series.append({"metric_date": d, "has_data": False, "spend": None, "revenue": None, "roas": None, "spend_pct": None, "roas_pct": None})
            missing_points.append({"severity": "WARNING", "category": "MISSING_REPORT_DAY", "metric_date": d, "details": f"No report data ingested for {d}."})
            prev = None
            continue
        sp = float(agg["spend"])
        rv = float(agg["revenue"])
        roas = _roas(rv, sp)
        entry = {
            "metric_date": d,
            "has_data": True,
            "spend": sp,
            "revenue": rv,
            "orders": int(agg["orders"]),
            "clicks": int(agg["clicks"]),
            "impressions": int(agg["impressions"]),
            "roas": roas,
            "spend_pct": _pct(sp, prev["spend"]) if prev else None,
            "roas_pct": _pct(roas, prev["roas"]) if prev else None,
        }
        if prev and prev["spend"] >= 100 and entry["spend_pct"] is not None and entry["spend_pct"] <= -30:
            missing_points.append({"severity": "WARNING", "category": "DOD_SPEND_DROP", "metric_date": d, "details": f"Spend dropped {entry['spend_pct']:+.1f}% DoD."})
        if prev and prev["spend"] >= 100 and entry["roas_pct"] is not None and entry["roas_pct"] <= -30:
            missing_points.append({"severity": "WARNING", "category": "DOD_ROAS_DROP", "metric_date": d, "details": f"ROAS dropped {entry['roas_pct']:+.1f}% DoD."})
        daily_series.append(entry)
        prev = entry

    for za in zero_spend_active:
        missing_points.append({"severity": "WARNING", "category": "ZERO_SPEND_ACTIVE", "metric_date": za["metric_date"], "details": f"{za['campaign_name']} Active with ₹0 spend."})

    # Placements rollup
    pl_total = sum(float(r.get("spend") or 0.0) for r in daily_placements)
    pl_agg: dict[str, dict[str, Any]] = {}
    for r in daily_placements:
        pt = str(r["placement_type"])
        cur = pl_agg.setdefault(pt, {"placement_type": pt, "spend": 0.0, "revenue": 0.0, "clicks": 0, "orders": 0, "views": 0})
        cur["spend"] += float(r.get("spend") or 0.0)
        cur["revenue"] += float(r.get("revenue") or 0.0)
        cur["clicks"] += int(r.get("clicks") or 0)
        cur["orders"] += int(r.get("orders") or 0)
        cur["views"] += int(r.get("views") or 0)
    placements = [
        {
            **v,
            "spend": round(v["spend"], 2),
            "revenue": round(v["revenue"], 2),
            "spend_share_pct": round((v["spend"] / pl_total) * 100.0, 2) if pl_total > 0 else None,
            "roas": _roas(v["revenue"], v["spend"]),
        }
        for v in pl_agg.values()
    ]
    placements.sort(key=lambda x: -x["spend"])

    # Wasted keywords (spend > 0 and 0 orders)
    kw_agg: dict[tuple[str, str], dict[str, Any]] = {}
    for r in daily_keywords:
        key = (str(r["keyword"]), str(r.get("match_type") or "UNKNOWN"))
        cur = kw_agg.setdefault(key, {"keyword": key[0], "match_type": key[1], "spend": 0.0, "revenue": 0.0, "clicks": 0, "orders": 0})
        cur["spend"] += float(r.get("spend") or 0.0)
        cur["revenue"] += float(r.get("revenue") or 0.0)
        cur["clicks"] += int(r.get("clicks") or 0)
        cur["orders"] += int(r.get("orders") or 0)
    wasted_keywords = [
        {**v, "spend": round(v["spend"], 2)}
        for v in kw_agg.values()
        if v["spend"] > 0 and v["orders"] == 0
    ]
    wasted_keywords.sort(key=lambda x: -x["spend"])

    return {
        "start_date": start_date,
        "end_date": end_date,
        "daily_series": list(reversed(daily_series)),
        "exhausted_campaigns": exhausted,
        "zero_spend_active": zero_spend_active,
        "missing_points": sorted(missing_points, key=lambda x: x["metric_date"], reverse=True),
        "placements": placements,
        "wasted_keywords": wasted_keywords,
    }
