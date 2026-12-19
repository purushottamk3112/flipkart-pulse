

from __future__ import annotations

import io
import json
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable

import pandas as pd
from playwright.sync_api import sync_playwright

from config import (
    BROWSER_PROFILE_DIR,
    IRIS_BRAND_CONFIG,
    IRIS_DIR,
    IRIS_MARKETPLACE_MAP,
    RAW_DOWNLOADS_DIR,
    AccountConfig,
    ensure_directories,
    get_account,
)
from mappings import normalize_pla_keyword_df, read_flipkart_report_csv
from reports_downloader import (
    AuthenticationRequiredError,
    _is_login_url,
    _wait_for_no_overlay,
    sync_chromium_profile_from_monitor,
)

_URF_TABULAR_QUERY = """query getURFTabularData($dateRange: URFDateRange, $timeGranularity: String, $requestId: String, $pageLevelFilter: [URFFilter], $queries: [URFQuerySet]) {
  getURFTabularData(dateRange: $dateRange, timeGranularity: $timeGranularity, requestId: $requestId, pageLevelFilter: $pageLevelFilter, queries: $queries) {
    queryId
    data {
      code
      columns { entityType name type __typename }
      rows { values __typename }
      __typename
    }
    __typename
  }
}"""

_URF_TS_QUERY = """query getURFTimeSeriesData($dateRange: URFDateRange, $timeGranularity: String, $requestId: String, $pageLevelFilter: [URFFilter], $queries: [URFQuerySet]) {
  getURFTimeSeriesData(dateRange: $dateRange, timeGranularity: $timeGranularity, requestId: $requestId, pageLevelFilter: $pageLevelFilter, queries: $queries) {
    queryId
    data {
      code
      columns { entityType name type __typename }
      metrics { entityType name type __typename }
      rows {
        values
        time_series { x y __typename }
        __typename
      }
      __typename
    }
    __typename
  }
}"""

_KW_METRICS = [
    {"function": "VALUE", "name": "query_volume"},
    {"function": "VALUE", "name": "organic_sov"},
    {"function": "VALUE", "name": "ads_sov"},
    {"function": "VALUE", "name": "ctr"},
    {"function": "VALUE", "name": "cpc"},
    {"function": "VALUE", "name": "top_slot_organic_fsn"},
    {"function": "VALUE", "name": "top_slot_ads_fsn"},
    {"function": "VALUE", "name": "top_click_organic_fsn"},
    {"function": "VALUE", "name": "top_click_ads_fsn"},
]


@dataclass
class IrisSnapshot:
    brand: str
    channel_scope: str  # "Both", "National", "Minutes"
    marketplace: str    # "all", "flipkart", "hyperlocal"
    category: str
    start_date: str
    end_date: str
    granularity: str    # "DAY", "WEEK", "MONTH"
    fetched_at: str
    date_bounds: dict[str, tuple[str, str]]
    keywords: list[dict[str, Any]]
    discovery_series: list[dict[str, Any]]
    ads_organic_series: list[dict[str, Any]]
    fsn_funnel: list[dict[str, Any]]
    source_path: Path | None = None


def collect_brand_seed_keywords(
    brand: str,
    channel_scope: str = "Both",
    max_keywords: int = 240,
) -> list[str]:
    """Gather seeded keywords + top active PLA keywords (Spend DESC) from cached Flipkart Ads CSVs."""
    cfg = IRIS_BRAND_CONFIG.get(brand, {})
    ordered: list[str] = []
    seen: set[str] = set()

    def _add(kw: str) -> None:
        clean = str(kw or "").strip().lower()
        if clean and clean not in seen:
            seen.add(clean)
            ordered.append(clean)

    for kw in cfg.get("seed_keywords", []):
        _add(str(kw))

    ch_filter = None
    if channel_scope.lower().startswith("national") or channel_scope.upper() == "FKN":
        ch_filter = "fkn"
    elif channel_scope.lower().startswith("minute") or channel_scope.upper() == "FKQ":
        ch_filter = "fkq"

    kw_frames: list[pd.DataFrame] = []
    if RAW_DOWNLOADS_DIR.exists():
        for p in sorted(RAW_DOWNLOADS_DIR.glob(f"{brand.lower()}_*/pla_keyword.csv")):
            parts = p.parent.name.split("_")
            ch = parts[1].lower() if len(parts) >= 2 else ""
            if ch_filter and ch != ch_filter:
                continue
            _, raw = read_flipkart_report_csv(p)
            if not raw.empty:
                kw_frames.append(normalize_pla_keyword_df(raw, brand, ch.upper()))

    if kw_frames:
        merged = pd.concat(kw_frames, ignore_index=True)
        merged["KW_norm"] = merged["KW"].astype(str).str.strip().str.lower()
        top_kws = (
            merged.groupby("KW_norm", as_index=False)["Spends"]
            .sum()
            .sort_values("Spends", ascending=False)["KW_norm"]
            .tolist()
        )
        for kw in top_kws:
            _add(kw)
            if len(ordered) >= max_keywords:
                break

    return ordered[:max_keywords]


def _dismiss_iris_popups(page) -> None:
    for txt in ("Skip for now", "Got it!", "Got it", "Skip"):
        try:
            btn = page.locator(f"button:has-text('{txt}'), :text-is('{txt}')").first
            if btn.count() > 0 and btn.is_visible():
                btn.click(timeout=1200, force=True)
                page.wait_for_timeout(300)
        except Exception:
            pass


def _post_graphql(page, headers: dict[str, str], operation: str, variables: dict[str, Any], query: str) -> dict[str, Any]:
    return page.evaluate(
        """async ([op, varsObj, qStr, hdrs]) => {
            const res = await fetch('/api', {
                method: 'POST',
                headers: hdrs,
                body: JSON.stringify({operationName: op, variables: varsObj, query: qStr})
            });
            return await res.json();
        }""",
        [operation, variables, query, headers],
    )


def _extract_tabular_rows(resp: dict[str, Any], expected_qid: str | None = None) -> tuple[list[str], list[list[Any]]]:
    items = (resp.get("data") or {}).get("getURFTabularData") or []
    for item in items:
        if expected_qid and item.get("queryId") != expected_qid:
            continue
        data = item.get("data") or {}
        cols = [str(c.get("name") or "") for c in (data.get("columns") or [])]
        rows = [r.get("values") or [] for r in (data.get("rows") or [])]
        return cols, rows
    return [], []


def _parse_kw_row(vals: list[Any], keyword_bucket: str) -> dict[str, Any]:
    def _flt(idx: int) -> float:
        try:
            return float(vals[idx]) if idx < len(vals) and vals[idx] not in (None, "", "null") else 0.0
        except (TypeError, ValueError):
            return 0.0

    def _str(idx: int) -> str:
        return str(vals[idx]).strip() if idx < len(vals) and vals[idx] not in (None, "null") else ""

    return {
        "keyword": _str(0),
        "volume": int(round(_flt(1))),
        "organic_sov": round(_flt(2), 6),
        "ads_sov": round(_flt(3), 6),
        "ads_ctr": round(_flt(4), 6),
        "ads_cpc": round(_flt(5), 2),
        "top_organic_product": _str(6),
        "top_ads_product": _str(7),
        "top_click_organic_product": _str(8),
        "top_click_ads_product": _str(9),
        "iris_bucket": keyword_bucket,
    }


def _pick_account_for_scope(brand: str, channel_scope: str) -> AccountConfig:
    if channel_scope.lower().startswith("minute") or channel_scope.upper() == "FKQ":
        return get_account(brand, "Minutes")
    return get_account(brand, "National")


def _snapshot_filename(
    brand: str,
    channel_scope: str,
    category: str,
    start_date: date,
    end_date: date,
    granularity: str,
) -> Path:
    ensure_directories()
    safe_brand = re.sub(r"[^a-z0-9]+", "_", brand.lower()).strip("_")
    safe_ch = re.sub(r"[^a-z0-9]+", "_", channel_scope.lower()).strip("_")
    safe_cat = re.sub(r"[^a-z0-9]+", "_", category.lower()).strip("_")
    return IRIS_DIR / f"iris_{safe_brand}_{safe_ch}_{safe_cat}_{start_date.isoformat()}_{end_date.isoformat()}_{granularity.lower()}.json"


def _save_snapshot(snap: IrisSnapshot) -> Path:
    path = _snapshot_filename(
        snap.brand,
        snap.channel_scope,
        snap.category,
        date.fromisoformat(snap.start_date),
        date.fromisoformat(snap.end_date),
        snap.granularity,
    )
    payload = {
        "brand": snap.brand,
        "channel_scope": snap.channel_scope,
        "marketplace": snap.marketplace,
        "category": snap.category,
        "start_date": snap.start_date,
        "end_date": snap.end_date,
        "granularity": snap.granularity,
        "fetched_at": snap.fetched_at,
        "date_bounds": snap.date_bounds,
        "keywords": snap.keywords,
        "discovery_series": snap.discovery_series,
        "ads_organic_series": snap.ads_organic_series,
        "fsn_funnel": snap.fsn_funnel,
    }
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    snap.source_path = path
    return path


def load_iris_snapshot(path: Path) -> IrisSnapshot:
    raw = json.loads(path.read_text(encoding="utf-8"))
    return IrisSnapshot(
        brand=raw["brand"],
        channel_scope=raw["channel_scope"],
        marketplace=raw["marketplace"],
        category=raw["category"],
        start_date=raw["start_date"],
        end_date=raw["end_date"],
        granularity=raw["granularity"],
        fetched_at=raw["fetched_at"],
        date_bounds={k: tuple(v) for k, v in (raw.get("date_bounds") or {}).items()},
        keywords=raw.get("keywords") or [],
        discovery_series=raw.get("discovery_series") or [],
        ads_organic_series=raw.get("ads_organic_series") or [],
        fsn_funnel=raw.get("fsn_funnel") or [],
        source_path=path,
    )


def find_cached_iris_snapshots(brand: str, channel_scope: str | None = None) -> list[Path]:
    ensure_directories()
    safe_brand = re.sub(r"[^a-z0-9]+", "_", brand.lower()).strip("_")
    pattern = f"iris_{safe_brand}_*.json"
    matches = sorted(IRIS_DIR.glob(pattern), key=lambda p: p.stat().st_mtime, reverse=True)
    if channel_scope:
        safe_ch = re.sub(r"[^a-z0-9]+", "_", channel_scope.lower()).strip("_")
        filtered = [p for p in matches if f"iris_{safe_brand}_{safe_ch}_" in p.name]
        if filtered:
            return filtered
    return matches


def fetch_iris_brand_data(
    brand: str,
    channel_scope: str,
    start_date: date,
    end_date: date,
    *,
    category: str | None = None,
    granularity: str = "WEEK",
    headless: bool = True,
    progress_cb: Callable[[str], None] | None = None,
) -> IrisSnapshot:
    """Fetch live Ad SOV, Organic SOV, Competitor product winners, SOV trends & FSN funnel from Flipkart IRIS."""
    ensure_directories()
    cfg = IRIS_BRAND_CONFIG.get(brand, {})
    brand_ids = [str(b).lower() for b in cfg.get("brand_ids", [brand.lower()])]
    sel_category = str(category or cfg.get("default_category") or "")
    mkt = IRIS_MARKETPLACE_MAP.get(channel_scope, "all")
    acc = _pick_account_for_scope(brand, channel_scope)
    seed_kws = collect_brand_seed_keywords(brand, channel_scope=channel_scope, max_keywords=240)

    def _log(msg: str) -> None:
        if progress_cb:
            progress_cb(msg)

    result_holder: dict[str, IrisSnapshot] = {}

    def _run_once() -> None:
        with sync_playwright() as p:
            ctx = p.chromium.launch_persistent_context(
                user_data_dir=str(BROWSER_PROFILE_DIR),
                headless=headless,
                viewport={"width": 1440, "height": 900},
                args=["--disable-blink-features=AutomationControlled"],
            )
            try:
                page = ctx.pages[0] if ctx.pages else ctx.new_page()
                captured_hdrs: dict[str, str] = {}
                date_bounds: dict[str, tuple[str, str]] = {}

                def _on_req(req) -> None:
                    if req.url.endswith("/api") and req.method == "POST":
                        for k, v in req.headers.items():
                            kl = k.lower()
                            if kl.startswith("x-") or kl == "content-type":
                                captured_hdrs[k] = v

                def _on_resp(resp) -> None:
                    if resp.url.endswith("/api") and resp.request.method == "POST":
                        try:
                            rs = resp.json()
                            for item in (rs.get("data") or {}).get("getURFTabularData") or []:
                                if item.get("queryId") == "date-min-max":
                                    for r in (item.get("data") or {}).get("rows") or []:
                                        vals = r.get("values") or []
                                        if len(vals) >= 3:
                                            date_bounds[str(vals[0])] = (str(vals[1]), str(vals[2]))
                        except Exception:
                            pass

                page.on("request", _on_req)
                page.on("response", _on_resp)

                iris_url = f"https://advertising.flipkart.com/flipkart-iris/awareness?baccount={acc.business_id}&aaccount={acc.account_id}"
                _log(f"Connecting to Flipkart IRIS ({brand} · {channel_scope} [{mkt}])...")
                page.goto(iris_url, wait_until="domcontentloaded", timeout=45000)
                page.wait_for_timeout(4500)
                _wait_for_no_overlay(page)
                _dismiss_iris_popups(page)

                if _is_login_url(page.url) or "/error" in page.url:
                    raise AuthenticationRequiredError(
                        f"Flipkart IRIS session requires login (landed on {page.url}). Click 'Sync Login' or 'Open Browser'."
                    )

                if not captured_hdrs.get("x-csrf-token"):
                    page.goto(
                        f"https://advertising.flipkart.com/flipkart-iris/consideration?baccount={acc.business_id}&aaccount={acc.account_id}",
                        wait_until="domcontentloaded",
                        timeout=45000,
                    )
                    page.wait_for_timeout(4000)
                    _dismiss_iris_popups(page)

                hdrs = {k: v for k, v in captured_hdrs.items()}
                hdrs["content-type"] = "application/json"
                hdrs["x-aaccount"] = acc.account_id
                hdrs["x-baccount"] = acc.business_id

                # 1. Keyword Report Table V2 (targeted PLA/seed keywords + Top My/Generic/Competitor keywords)
                kw_map: dict[str, dict[str, Any]] = {}

                def _query_kw_table(filters: list[dict[str, Any]], bucket: str, page_size: int = 50) -> None:
                    base_filters = [
                        {
                            "comparator": ["PLA", "PCA"],
                            "operator": "IN",
                            "view_id": "1692",
                            "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "campaign_type"},
                        },
                        {
                            "comparator": [sel_category],
                            "operator": "IN",
                            "view_id": "1692",
                            "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "query_category"},
                        },
                    ] + filters
                    vars_obj = {
                        "requestId": f"iris-kw-{bucket}",
                        "dateRange": {"startDate": start_date.isoformat(), "endDate": end_date.isoformat()},
                        "timeGranularity": granularity,
                        "pageLevelFilter": [
                            {"comparator": [sel_category], "operator": "IN", "view_id": "1692", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "category"}},
                            {"comparator": [mkt], "operator": "IN", "view_id": "1692", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "marketplace"}},
                            {"comparator": brand_ids, "operator": "IN", "view_id": "1692", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "brand"}},
                        ],
                        "queries": [{
                            "queryId": "keyword-report-table-v2",
                            "query": {
                                "type": "TABULAR",
                                "view_id": "1692",
                                "page_size": page_size,
                                "filters": base_filters,
                                "group_by": [{"function": "VALUE", "name": "aug_query"}],
                                "metrics": _KW_METRICS,
                                "order_by": {"fields": [{"entity_type": "METRIC", "function": "SUM", "name": "volume"}], "type": "DESC"},
                                "page_number": 1,
                            },
                        }],
                    }
                    rsp = _post_graphql(page, hdrs, "getURFTabularData", vars_obj, _URF_TABULAR_QUERY)
                    _, rows = _extract_tabular_rows(rsp, "keyword-report-table-v2")
                    for vals in rows:
                        parsed = _parse_kw_row(vals, bucket)
                        k_low = parsed["keyword"].lower()
                        if not k_low:
                            continue
                        if k_low not in kw_map:
                            kw_map[k_low] = parsed
                        else:
                            # Prefer explicit bucket label from My/Generic/Competitor if already tracked
                            if kw_map[k_low]["iris_bucket"] == "Tracked PLA" and bucket != "Tracked PLA":
                                kw_map[k_low]["iris_bucket"] = bucket

                _log(f"[{brand}] Querying IRIS SOV for {len(seed_kws)} brand & PLA keywords...")
                for i in range(0, len(seed_kws), 40):
                    batch = seed_kws[i : i + 40]
                    _query_kw_table(
                        [{
                            "comparator": batch,
                            "operator": "IN",
                            "view_id": "1692",
                            "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "aug_query"},
                        }],
                        bucket="Tracked PLA",
                        page_size=len(batch) + 10,
                    )

                # Also fetch Own Brand, Generic (if single-brand category like Fragrance/Household), & Competitor buckets
                _log(f"[{brand}] Discovering top Own, Competitor & Generic IRIS search terms...")
                _query_kw_table(
                    [{
                        "comparator": brand_ids,
                        "operator": "IN",
                        "view_id": "1692",
                        "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "query_brand"},
                    }],
                    bucket="My Keyword",
                    page_size=40,
                )
                _query_kw_table(
                    [{
                        "comparator": ["null"] + brand_ids,
                        "operator": "NOT_IN",
                        "view_id": "1692",
                        "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "query_brand"},
                    }],
                    bucket="Competitor Keyword",
                    page_size=40,
                )
                _query_kw_table(
                    [{
                        "comparator": ["null"],
                        "operator": "IN",
                        "view_id": "1692",
                        "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "query_brand"},
                    }],
                    bucket="Generic Keyword",
                    page_size=40,
                )

                # 2. Awareness Discovery SOV Time Series (Your Brand vs Competitor Avg vs Leader Avg & Ads vs Organic)
                _log(f"[{brand}] Fetching category Discovery SOV trends (Ads vs Organic & Competitors)...")
                ts_gran = granularity.upper()
                ts_start, ts_end = start_date, end_date
                if ts_gran == "WEEK" and "WEEKLY" in date_bounds:
                    w_min, w_max = date.fromisoformat(date_bounds["WEEKLY"][0]), date.fromisoformat(date_bounds["WEEKLY"][1])
                    if ts_end > w_max:
                        ts_gran = "DAY"
                    elif ts_start < w_min:
                        ts_start = w_min
                if ts_gran == "DAY" and "DAILY" in date_bounds:
                    d_min, d_max = date.fromisoformat(date_bounds["DAILY"][0]), date.fromisoformat(date_bounds["DAILY"][1])
                    ts_start = max(ts_start, d_min)
                    ts_end = min(ts_end, d_max)
                gran_word = {"DAY": "daily", "WEEK": "weekly", "MONTH": "monthly"}.get(ts_gran, "weekly")
                ts_date_range = {"startDate": ts_start.isoformat(), "endDate": ts_end.isoformat()}

                ts_common_filters = [
                    {"comparator": [sel_category], "operator": "IN", "view_id": "661", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "category"}},
                    {"comparator": [mkt], "operator": "IN", "view_id": "661", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "marketplace"}},
                    {"comparator": brand_ids, "operator": "IN", "view_id": "661", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "brand"}},
                    {"comparator": [gran_word], "operator": "IN", "view_id": "661", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "granularity"}},
                ]

                ads_org_series: list[dict[str, Any]] = []
                ao_vars = {
                    "requestId": "iris-ads-org-ts",
                    "dateRange": ts_date_range,
                    "timeGranularity": ts_gran,
                    "pageLevelFilter": ts_common_filters,
                    "queries": [{
                        "queryId": "awareness-discovery-ads-organic-chart",
                        "query": {
                            "type": "TIME_SERIES",
                            "view_id": "661",
                            "page_size": 10,
                            "filters": [],
                            "group_by": [{"function": "VALUE", "name": "count_type"}],
                            "metrics": [{"function": "VALUE", "name": "ads_org_sov"}],
                            "order_by": {"fields": [{"entity_type": "DIMENSION", "function": "VALUE", "name": "segment_id"}], "type": "ASC"},
                            "page_number": 1,
                        },
                    }],
                }
                ao_rsp = _post_graphql(page, hdrs, "getURFTimeSeriesData", ao_vars, _URF_TS_QUERY)
                for item in (ao_rsp.get("data") or {}).get("getURFTimeSeriesData") or []:
                    for idx_r, r in enumerate((item.get("data") or {}).get("rows") or []):
                        lbl_vals = r.get("values") or []
                        series_lbl = str(lbl_vals[0]).strip().title() if lbl_vals else ("Ads" if idx_r == 0 else "Organic")
                        pts = [
                            {"ts_ms": pt.get("x"), "sov": float((pt.get("y") or [0])[0] or 0)}
                            for pt in (r.get("time_series") or [])
                        ]
                        ads_org_series.append({"label": series_lbl, "points": pts})

                discovery_series: list[dict[str, Any]] = []
                disc_queries = [
                    ("Your Brand", [], [{"function": "VALUE", "name": "brand_id"}]),
                    ("Competitor Avg", [{"comparator": ["competitors"], "operator": "IN", "view_id": "661", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "brand_type"}}], []),
                    ("Leader Avg", [{"comparator": ["leaders"], "operator": "IN", "view_id": "661", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "brand_type"}}], []),
                ]
                for series_name, extra_filters, grp in disc_queries:
                    disc_vars = {
                        "requestId": f"iris-disc-{series_name.lower().replace(' ', '-')}",
                        "dateRange": ts_date_range,
                        "timeGranularity": ts_gran,
                        "pageLevelFilter": ts_common_filters,
                        "queries": [{
                            "queryId": "awareness-discovery-chart",
                            "query": {
                                "type": "TIME_SERIES",
                                "view_id": "661",
                                "page_size": 10,
                                "filters": [
                                    {"comparator": ["all"], "operator": "IN", "view_id": "661", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "user_segment_group"}},
                                ] + extra_filters,
                                "group_by": grp,
                                "metrics": [{"function": "VALUE", "name": "category_sov"}],
                                "order_by": {},
                                "page_number": 1,
                            },
                        }],
                    }
                    try:
                        disc_rsp = _post_graphql(page, hdrs, "getURFTimeSeriesData", disc_vars, _URF_TS_QUERY)
                        for item in (disc_rsp.get("data") or {}).get("getURFTimeSeriesData") or []:
                            for r in (item.get("data") or {}).get("rows") or []:
                                pts = [
                                    {"ts_ms": pt.get("x"), "sov": float((pt.get("y") or [0])[0] or 0)}
                                    for pt in (r.get("time_series") or [])
                                ]
                                discovery_series.append({"label": series_name, "points": pts})
                    except Exception:
                        pass

                # 3. FSN Funnel Overall (Ads + Organic, view_id=999)
                _log(f"[{brand}] Fetching IRIS FSN Funnel (PPV, ATC, CVR, Sales)...")
                fsn_funnel: list[dict[str, Any]] = []
                fsn_vars = {
                    "requestId": "iris-fsn-funnel",
                    "dateRange": ts_date_range,
                    "timeGranularity": ts_gran,
                    "pageLevelFilter": [
                        {"comparator": [sel_category], "operator": "IN", "view_id": "999", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "category"}},
                        {"comparator": [mkt], "operator": "IN", "view_id": "999", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "marketplace"}},
                        {"comparator": brand_ids, "operator": "IN", "view_id": "999", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "brand"}},
                        {"comparator": [gran_word], "operator": "IN", "view_id": "999", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "granularity"}},
                    ],
                    "queries": [{
                        "queryId": "fsn-level-metrics-overall",
                        "query": {
                            "type": "TABULAR",
                            "view_id": "999",
                            "page_size": 40,
                            "page_number": 1,
                            "filters": [
                                {"comparator": ["Other"], "operator": "NOT_IN", "view_id": "999", "field": {"entity_type": "DIMENSION", "function": "VALUE", "name": "product_id"}},
                            ],
                            "group_by": [
                                {"function": "VALUE", "name": "product_id"},
                                {"function": "VALUE", "name": "product_name"},
                            ],
                            "metrics": [
                                {"function": "SUM", "name": "ppv"},
                                {"function": "SUM", "name": "atc"},
                                {"function": "VALUE", "name": "atc_rate"},
                                {"function": "VALUE", "name": "cvr"},
                                {"function": "SUM", "name": "sales"},
                                {"function": "SUM", "name": "revenue"},
                            ],
                            "order_by": {"fields": [{"entity_type": "METRIC", "function": "SUM", "name": "revenue"}], "type": "DESC"},
                        },
                    }],
                }
                fsn_rsp = _post_graphql(page, hdrs, "getURFTabularData", fsn_vars, _URF_TABULAR_QUERY)
                fsn_cols, fsn_rows = _extract_tabular_rows(fsn_rsp, "fsn-level-metrics-overall")
                for vals in fsn_rows:
                    rmap = {col: (vals[i] if i < len(vals) else None) for i, col in enumerate(fsn_cols)}
                    fsn_funnel.append({
                        "fsn_id": str(rmap.get("product_id") or "").strip().upper(),
                        "product_name": str(rmap.get("product_name") or "").strip(),
                        "ppv": int(round(float(rmap.get("SUM(ppv)") or 0))),
                        "atc": int(round(float(rmap.get("SUM(atc)") or 0))),
                        "atc_rate": float(rmap.get("atc_rate") or 0),
                        "cvr": float(rmap.get("cvr") or 0),
                        "units": int(round(float(rmap.get("SUM(sales)") or 0))),
                        "revenue": round(float(rmap.get("SUM(revenue)") or 0), 2),
                    })

                snap = IrisSnapshot(
                    brand=brand,
                    channel_scope=channel_scope,
                    marketplace=mkt,
                    category=sel_category,
                    start_date=start_date.isoformat(),
                    end_date=end_date.isoformat(),
                    granularity=granularity,
                    fetched_at=datetime.now().isoformat(timespec="seconds"),
                    date_bounds=date_bounds,
                    keywords=list(kw_map.values()),
                    discovery_series=discovery_series,
                    ads_organic_series=ads_org_series,
                    fsn_funnel=fsn_funnel,
                )
                _save_snapshot(snap)
                result_holder["snap"] = snap
            finally:
                ctx.close()

    try:
        _run_once()
    except AuthenticationRequiredError:
        _log("Refreshing session from Monitor profile and retrying IRIS...")
        if sync_chromium_profile_from_monitor(force=True):
            _run_once()
        else:
            raise

    return result_holder["snap"]


def parse_uploaded_iris_keywords(filename: str, raw_bytes: bytes) -> list[dict[str, Any]]:
    """Parse an offline CSV/Excel Search Term / Keyword SOV export into standard IrisSnapshot keyword rows."""
    if len(raw_bytes) > 10 * 1024 * 1024:
        raise ValueError("Uploaded file exceeds 10 MB limit.")
    low = filename.lower()
    if low.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(raw_bytes))
    elif low.endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(raw_bytes))
    else:
        raise ValueError("Unsupported format. Upload .csv or .xlsx")

    df.columns = [str(c).strip() for c in df.columns]
    col_low = {c.lower(): c for c in df.columns}
    kw_col = col_low.get("keyword") or col_low.get("search term") or col_low.get("aug_query") or df.columns[0]
    vol_col = col_low.get("volume") or col_low.get("query_volume") or col_low.get("search volume")
    org_col = col_low.get("organic sov") or col_low.get("organic_sov") or col_low.get("organic sov %")
    ads_col = col_low.get("ads sov") or col_low.get("ads_sov") or col_low.get("ad sov") or col_low.get("ads sov %")
    ctr_col = col_low.get("ads ctr") or col_low.get("ctr")
    cpc_col = col_low.get("ads cpc") or col_low.get("cpc")
    top_org = col_low.get("top ranked organic product") or col_low.get("top_slot_organic_fsn")
    top_ads = col_low.get("top ranked pla product") or col_low.get("top_slot_ads_fsn")
    clk_org = col_low.get("top clicked organic product") or col_low.get("top_click_organic_fsn")
    clk_ads = col_low.get("top clicked pla product") or col_low.get("top_click_ads_fsn")

    def _pct(val: Any) -> float:
        if pd.isna(val):
            return 0.0
        s = str(val).strip().replace("%", "").replace(",", "")
        try:
            f = float(s)
            return f / 100.0 if "%" in str(val) or f > 1.0 else f
        except ValueError:
            return 0.0

    rows: list[dict[str, Any]] = []
    for _, r in df.iterrows():
        kw = str(r.get(kw_col) or "").strip()
        if not kw or kw.lower() == "nan":
            continue
        rows.append({
            "keyword": kw,
            "volume": int(pd.to_numeric(r.get(vol_col), errors="coerce") or 0) if vol_col else 0,
            "organic_sov": round(_pct(r.get(org_col)), 6) if org_col else 0.0,
            "ads_sov": round(_pct(r.get(ads_col)), 6) if ads_col else 0.0,
            "ads_ctr": round(_pct(r.get(ctr_col)), 6) if ctr_col else 0.0,
            "ads_cpc": round(float(pd.to_numeric(r.get(cpc_col), errors="coerce") or 0.0), 2) if cpc_col else 0.0,
            "top_organic_product": str(r.get(top_org) or "").strip() if top_org else "",
            "top_ads_product": str(r.get(top_ads) or "").strip() if top_ads else "",
            "top_click_organic_product": str(r.get(clk_org) or "").strip() if clk_org else "",
            "top_click_ads_product": str(r.get(clk_ads) or "").strip() if clk_ads else "",
            "iris_bucket": "Uploaded CSV",
        })
    return rows
