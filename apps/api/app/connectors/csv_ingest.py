"""Zero-terminal multi-channel CSV ingestion parser (Flipkart, Blinkit, Zepto, Instamart, Amazon)."""

from __future__ import annotations

import csv
import io
import re
from typing import Any

SUPPORTED_PLATFORMS = ("flipkart", "blinkit", "zepto", "instamart", "amazon")
MAX_CSV_CHARS = 5_000_000
MAX_CSV_ROWS = 50_000

# Canonical field -> accepted lowercase normalized header aliases across platforms
_COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "metric_date": ("date", "metric_date", "day", "report_date", "date_ist"),
    "campaign_id": ("campaign_id", "campaign id", "cid", "id"),
    "campaign_name": ("campaign_name", "campaign name", "campaign", "name"),
    "ad_type": ("ad_type", "ad type", "campaign_type", "campaign type", "format"),
    "status": ("status", "campaign_status", "campaign status", "state"),
    "budget": ("budget", "daily_budget", "daily budget", "total_budget", "allocated_budget"),
    "spend": ("spend", "ad_spend", "cost", "total_spend", "amount_spent", "spent"),
    "impressions": ("impressions", "views", "impr"),
    "clicks": ("clicks", "engagements", "content_engagements"),
    "orders": ("orders", "units", "total_orders", "conversions", "direct_units", "direct_converted_units"),
    "revenue": ("revenue", "sales", "ad_revenue", "direct_revenue", "gmv", "attributed_sales"),
    "placement_type": ("placement", "placement_type", "supply_placement", "slot"),
    "keyword": ("keyword", "attributed_keyword", "search_term", "query"),
    "match_type": ("match_type", "keyword_match_type", "match"),
}


def _norm_header(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", (name or "").strip().lower()).strip("_")


def _clean_num(val: Any, as_int: bool = False) -> float | int:
    text = str(val or "").strip().replace(",", "").replace("₹", "").replace("$", "")
    if not text or text.lower() in ("na", "n/a", "-", "null", "none"):
        return 0 if as_int else 0.0
    num = float(text)
    return int(round(num)) if as_int else round(num, 4)


def _normalize_date(raw: str) -> str:
    s = (raw or "").strip()[:10]
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s
    m = re.match(r"^(\d{2})[-/](\d{2})[-/](\d{4})$", s)
    if m:
        return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
    raise ValueError(f"Unsupported date format: {raw!r} (expected YYYY-MM-DD or DD-MM-YYYY).")


def _build_header_map(fieldnames: list[str]) -> dict[str, str]:
    normalized_input = {_norm_header(h): h for h in fieldnames}
    mapping: dict[str, str] = {}
    for canonical, aliases in _COLUMN_ALIASES.items():
        for alias in aliases:
            na = _norm_header(alias)
            if na in normalized_input:
                mapping[canonical] = normalized_input[na]
                break
    return mapping


def parse_report_csv(
    csv_text: str,
    *,
    platform: str,
    channel: str = "main",
    report_kind: str = "campaign",
) -> dict[str, Any]:
    """
    Parse a client-uploaded or auto-emailed CSV report into canonical multi-tenant rows.
    Detects missing required columns strictly instead of fabricating values.
    """
    plat = (platform or "").strip().lower()
    if plat not in SUPPORTED_PLATFORMS:
        raise ValueError(f"Unsupported platform '{platform}'. Supported: {SUPPORTED_PLATFORMS}")
    kind = (report_kind or "campaign").strip().lower()
    if kind not in ("campaign", "placement", "keyword"):
        raise ValueError("report_kind must be 'campaign', 'placement', or 'keyword'.")
    if not csv_text or len(csv_text) > MAX_CSV_CHARS:
        raise ValueError(f"CSV payload must be between 1 and {MAX_CSV_CHARS} characters.")

    reader = csv.DictReader(io.StringIO(csv_text.lstrip("\ufeff")))
    if not reader.fieldnames:
        raise ValueError("CSV file has no header row.")
    hmap = _build_header_map(list(reader.fieldnames))

    required = ["metric_date", "campaign_id", "spend"]
    if kind == "placement":
        required.append("placement_type")
    elif kind == "keyword":
        required.append("keyword")
    missing = [col for col in required if col not in hmap]
    if missing:
        raise ValueError(f"CSV is missing required column(s): {missing}. Found headers: {reader.fieldnames}")

    rows: list[dict[str, Any]] = []
    errors: list[str] = []
    for line_no, raw in enumerate(reader, start=2):
        if len(rows) + len(errors) >= MAX_CSV_ROWS:
            raise ValueError(f"CSV exceeds maximum supported limit of {MAX_CSV_ROWS} rows.")
        try:
            mdate = _normalize_date(raw.get(hmap["metric_date"], ""))
            cid = str(raw.get(hmap["campaign_id"], "")).strip()
            if not cid:
                continue
            spend = float(_clean_num(raw.get(hmap["spend"])))
            clicks = int(_clean_num(raw.get(hmap["clicks"]), as_int=True)) if "clicks" in hmap else 0
            orders = int(_clean_num(raw.get(hmap["orders"]), as_int=True)) if "orders" in hmap else 0
            revenue = float(_clean_num(raw.get(hmap["revenue"]))) if "revenue" in hmap else 0.0
            if spend < 0 or clicks < 0 or orders < 0 or revenue < 0:
                raise ValueError("Negative spend/clicks/orders/revenue values are not allowed.")
            base = {
                "platform": plat,
                "channel": channel,
                "metric_date": mdate,
                "campaign_id": cid,
                "spend": spend,
                "clicks": clicks,
                "orders": orders,
                "revenue": revenue,
                "source": f"csv_ingest:{plat}",
            }
            if kind == "campaign":
                base.update(
                    {
                        "campaign_name": str(raw.get(hmap["campaign_name"], cid)).strip() if "campaign_name" in hmap else cid,
                        "ad_type": str(raw.get(hmap["ad_type"], "")).strip() if "ad_type" in hmap else None,
                        "status": str(raw.get(hmap["status"], "Unknown")).strip() if "status" in hmap else "Unknown",
                        "budget": float(_clean_num(raw.get(hmap["budget"]))) if "budget" in hmap and str(raw.get(hmap["budget"], "")).strip() else None,
                        "impressions": int(_clean_num(raw.get(hmap["impressions"]), as_int=True)) if "impressions" in hmap else 0,
                    }
                )
            elif kind == "placement":
                base.update(
                    {
                        "placement_type": str(raw.get(hmap["placement_type"], "")).strip(),
                        "views": int(_clean_num(raw.get(hmap["impressions"]), as_int=True)) if "impressions" in hmap else 0,
                    }
                )
            else:
                kw = str(raw.get(hmap["keyword"], "")).strip() or "(Unattributed / Auto)"
                mt = str(raw.get(hmap["match_type"], "UNKNOWN")).strip().upper() if "match_type" in hmap else "UNKNOWN"
                base.update(
                    {
                        "keyword": kw,
                        "match_type": mt or "UNKNOWN",
                        "views": int(_clean_num(raw.get(hmap["impressions"]), as_int=True)) if "impressions" in hmap else 0,
                    }
                )
            rows.append(base)
        except Exception as exc:
            errors.append(f"Row {line_no}: {exc}")

    return {"platform": plat, "report_kind": kind, "rows": rows, "errors": errors}
