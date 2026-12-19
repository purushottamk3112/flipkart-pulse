

from __future__ import annotations

import re
from typing import Any

import pandas as pd

from config import IRIS_BRAND_CONFIG, RAW_DOWNLOADS_DIR
from iris_downloader import IrisSnapshot
from mappings import map_intent, map_portfolio_from_campaign, normalize_pla_keyword_df, read_flipkart_report_csv

_RELEVANT_CATEGORY_TOKENS: dict[str, tuple[str, ...]] = {
    "Nimyle": (
        "nimyle", "floor", "phenyl", "phenyle", "final", "neem", "pine", "lemongrass",
        "lizol", "domex", "beco", "gonyle", "gainda", "cleanmate", "nirmoya", "ihp",
        "disinfect", "sanitiz", "mop", "tile cleaner", "marble cleaner", "surface cleaner",
        "herbal cleaner", "nimil", "nimyl",
    ),
    "Fiama": (
        "fiama", "flama", "body wash", "bodywash", "body was", "shower gel", "soap", "soaps",
        "gel bar", "bath", "dove", "pears", "lux", "santoor", "cinthol", "nivea",
        "chemist", "mcaffeine", "palmolive", "dettol", "lifebuoy", "vivel",
    ),
    "Savlon": (
        "savlon", "handwash", "hand wash", "soap", "soaps", "wipe", "wipes", "antiseptic",
        "dettol", "lifebuoy", "betadine", "protekt", "body wash", "shower gel", "spray",
        "disinfect", "sanitizer", "germ", "nivea",
    ),
    "Vivel": (
        "vivel", "vevel", "body wash", "bodywash", "body was", "shower gel", "soap", "soaps",
        "kojic", "dove", "lux", "santoor", "pears", "chemist", "ghar", "nivea", "cinthol",
        "medimix", "bath", "refill",
    ),
    "Engage": (
        "engage", "perfume", "perfumes", "deo", "deodorant", "deodorants", "body spray",
        "mist", "edp", "edt", "roll on", "fragrance", "scent", "cologne", "bellavita",
        "bella vita", "fogg", "wild stone", "denver", "beardo", "plum", "park avenue",
        "axe", "secret", "man company", "riya", "vokka", "naseem", "lamante", "vibes",
    ),
}


def extract_brand_from_product(
    product_title: str | None,
    own_brand: str,
    competitors: list[str] | None = None,
) -> str:
    """Identify the brand name from a Flipkart IRIS product title string."""
    title = str(product_title or "").strip()
    if not title or title.lower() in ("none", "nan", "other"):
        return "-"
    t_low = title.lower()
    if own_brand.lower() in t_low:
        return own_brand

    comp_list = competitors or list(IRIS_BRAND_CONFIG.get(own_brand, {}).get("competitors", []))
    # Match longer names first (e.g. "Flipkart Supermart" before "Flipkart")
    for comp in sorted(comp_list, key=len, reverse=True):
        c_str = str(comp).strip()
        if c_str and c_str.lower() in t_low:
            return c_str

    first_tok = re.split(r"[\s\-|,(]+", title)[0].strip()
    return first_tok.title() if first_tok else "-"


def load_brand_pla_keywords_df(brand: str, channel_scope: str = "Both") -> pd.DataFrame:
    """Aggregate all local PLA keyword CSVs for a brand filtered by National (FKN), Minutes (FKQ), or Both."""
    ch_filter = None
    if channel_scope.lower().startswith("national") or channel_scope.upper() == "FKN":
        ch_filter = "fkn"
    elif channel_scope.lower().startswith("minute") or channel_scope.upper() == "FKQ":
        ch_filter = "fkq"

    frames: list[pd.DataFrame] = []
    if RAW_DOWNLOADS_DIR.exists():
        for p in sorted(RAW_DOWNLOADS_DIR.glob(f"{brand.lower()}_*/pla_keyword.csv")):
            parts = p.parent.name.split("_")
            ch = parts[1].lower() if len(parts) >= 2 else ""
            if ch_filter and ch != ch_filter:
                continue
            _, raw = read_flipkart_report_csv(p)
            if raw.empty:
                continue
            ndf = normalize_pla_keyword_df(raw, brand, ch.upper())
            ndf["Channel"] = ch.upper()
            frames.append(ndf)

    if not frames:
        return pd.DataFrame(
            columns=[
                "KW_norm", "KW", "Portfolio", "Intent",
                "Spends", "Impressions", "Clicks", "Orders", "Revenue",
            ]
        )

    combined = pd.concat(frames, ignore_index=True)
    combined["KW_norm"] = combined["KW"].astype(str).str.strip().str.lower()
    combined = combined[combined["KW_norm"] != ""]

    agg = (
        combined.groupby("KW_norm", as_index=False)
        .agg({
            "KW": "first",
            "Portfolio": "first",
            "Intent": "first",
            "Spends": "sum",
            "Impressions": "sum",
            "Clicks": "sum",
            "Orders": "sum",
            "Revenue": "sum",
        })
    )
    return agg


_CROSS_CATEGORY_NOISE: dict[str, tuple[str, ...]] = {
    "Nimyle": (
        "detergent", "dishwash", "dish wash", "washing machine", "fabric", "softener",
        "room freshener", "air freshener", "kitchen cleaner", "glass cleaner", "oven",
    ),
    "Engage": ("book", "books", "novel", "ncert"),
}


def is_keyword_relevant_to_brand(
    keyword: str,
    brand: str,
    tracked_kws: set[str],
    iris_bucket: str = "",
) -> bool:
    """Keep all tracked PLA/Own keywords plus category-relevant terms while filtering out cross-category noise."""
    kw_low = str(keyword or "").strip().lower()
    if not kw_low:
        return False
    if kw_low in tracked_kws or iris_bucket == "My Keyword":
        return True
    noise = _CROSS_CATEGORY_NOISE.get(brand, ())
    if any(n in kw_low for n in noise) and brand.lower() not in kw_low:
        return False
    tokens = _RELEVANT_CATEGORY_TOKENS.get(brand, ())
    if not tokens:
        return True
    return any(tok in kw_low for tok in tokens)


def _classify_keyword_action(
    *,
    intent: str,
    iris_bucket: str,
    volume: int,
    organic_sov: float,
    ads_sov: float,
    my_spends: float,
    my_orders: int,
    my_cvr: float,
    brand_avg_cvr: float,
    top_ad_winner: str,
    own_brand: str,
) -> str:
    is_own_kw = intent == "Brand" or iris_bucket == "My Keyword" or own_brand.lower() in str(iris_bucket).lower()
    if is_own_kw and (ads_sov < 0.50 or (top_ad_winner not in ("-", own_brand))):
        return "Defend Brand Term (Comp Stealing Ad Slot)"
    if my_spends > 0 and (my_orders == 0 or (brand_avg_cvr > 0 and my_cvr < brand_avg_cvr * 0.45)):
        return "CVR / Negative Audit (Low Efficiency)"
    if my_spends == 0 and ads_sov < 0.01 and volume >= 1000:
        return "Untapped High-Vol Search Term (Launch PLA)"
    if intent == "Comp" and my_cvr >= max(brand_avg_cvr * 0.8, 0.15) and ads_sov < 0.25:
        return "Scale Comp Conquest (Strong CVR)"
    if my_cvr >= max(brand_avg_cvr, 0.10) and ads_sov < 0.20:
        return "Scale Ad Bids (High CVR & SOV Headroom)"
    if volume >= 2000 and organic_sov < 0.05 and ads_sov >= organic_sov * 1.5:
        return "Fix Organic SEO / Listing Rank (Paid-Dependent)"
    return "Maintain & Monitor"


def build_iris_keyword_analysis(
    snap: IrisSnapshot,
    *,
    relevant_only: bool = True,
) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
    """
    Fuse Flipkart IRIS Search Term SOV data with local PLA Keyword CVR/Spend data.
    Returns (keyword_matrix_df, competitor_dominance_df, kpis_dict).
    """
    brand = snap.brand
    cfg = IRIS_BRAND_CONFIG.get(brand, {})
    competitors = [str(c) for c in cfg.get("competitors", [])]

    pla_df = load_brand_pla_keywords_df(brand, snap.channel_scope)
    tracked_kws = set(pla_df["KW_norm"].tolist()) if not pla_df.empty else set()
    pla_map: dict[str, dict[str, Any]] = (
        {r["KW_norm"]: r for r in pla_df.to_dict("records")} if not pla_df.empty else {}
    )

    brand_total_clicks = float(pla_df["Clicks"].sum()) if not pla_df.empty else 0.0
    brand_total_orders = float(pla_df["Orders"].sum()) if not pla_df.empty else 0.0
    brand_avg_cvr = (brand_total_orders / brand_total_clicks) if brand_total_clicks > 0 else 0.15

    iris_by_kw: dict[str, dict[str, Any]] = {}
    for item in snap.keywords:
        k_low = str(item.get("keyword") or "").strip().lower()
        if not k_low:
            continue
        iris_by_kw[k_low] = item

    all_kw_keys = sorted(set(iris_by_kw.keys()) | set(pla_map.keys()))
    rows: list[dict[str, Any]] = []

    for k_low in all_kw_keys:
        ir = iris_by_kw.get(k_low, {})
        pl = pla_map.get(k_low, {})
        iris_bucket = str(ir.get("iris_bucket") or ("PLA Only" if pl else ""))

        if relevant_only and not is_keyword_relevant_to_brand(k_low, brand, tracked_kws, iris_bucket):
            continue

        display_kw = str(ir.get("keyword") or pl.get("KW") or k_low).strip()
        vol = int(ir.get("volume") or 0)
        org_sov = float(ir.get("organic_sov") or 0.0)
        ads_sov = float(ir.get("ads_sov") or 0.0)
        comp_org_share = max(0.0, 1.0 - org_sov)
        comp_ads_share = max(0.0, 1.0 - ads_sov)

        my_spends = float(pl.get("Spends") or 0.0)
        my_imps = int(pl.get("Impressions") or 0)
        my_clicks = int(pl.get("Clicks") or 0)
        my_orders = int(pl.get("Orders") or 0)
        my_rev = float(pl.get("Revenue") or 0.0)
        my_cvr = (my_orders / my_clicks) if my_clicks > 0 else 0.0
        my_roas = (my_rev / my_spends) if my_spends > 0 else 0.0
        my_cpc = (my_spends / my_clicks) if my_clicks > 0 else float(ir.get("ads_cpc") or 0.0)

        intent = str(pl.get("Intent") or "").strip()
        if not intent:
            if iris_bucket == "My Keyword" or brand.lower() in k_low:
                intent = "Brand"
            elif iris_bucket == "Competitor Keyword" or any(c.lower() in k_low for c in competitors):
                intent = "Comp"
            else:
                intent = map_intent(display_kw)
                if intent == "Other":
                    intent = "Generic"

        portfolio = str(pl.get("Portfolio") or "").strip() or map_portfolio_from_campaign(brand, display_kw)

        top_org_prod = str(ir.get("top_organic_product") or "")
        top_ads_prod = str(ir.get("top_ads_product") or "")
        clk_org_prod = str(ir.get("top_click_organic_product") or "")
        clk_ads_prod = str(ir.get("top_click_ads_product") or "")

        top_org_brand = extract_brand_from_product(top_org_prod, brand, competitors)
        top_ads_brand = extract_brand_from_product(top_ads_prod, brand, competitors)
        clk_org_brand = extract_brand_from_product(clk_org_prod, brand, competitors)
        clk_ads_brand = extract_brand_from_product(clk_ads_prod, brand, competitors)

        action = _classify_keyword_action(
            intent=intent,
            iris_bucket=iris_bucket,
            volume=vol,
            organic_sov=org_sov,
            ads_sov=ads_sov,
            my_spends=my_spends,
            my_orders=my_orders,
            my_cvr=my_cvr,
            brand_avg_cvr=brand_avg_cvr,
            top_ad_winner=top_ads_brand,
            own_brand=brand,
        )

        rows.append({
            "Keyword": display_kw,
            "KW_norm": k_low,
            "Intent": intent,
            "Portfolio": portfolio,
            "Source": iris_bucket or "Tracked PLA",
            "Volume": vol,
            "Organic SOV %": round(org_sov * 100, 2),
            "Ads SOV %": round(ads_sov * 100, 2),
            "Comp Organic SOV %": round(comp_org_share * 100, 2) if ir else 0.0,
            "Comp Ads SOV %": round(comp_ads_share * 100, 2) if ir else 0.0,
            "Combined SOV Score %": round(((org_sov + ads_sov) / 2.0) * 100, 2),
            "IRIS Ads CTR %": round(float(ir.get("ads_ctr") or 0.0) * 100, 2),
            "IRIS Ads CPC": round(float(ir.get("ads_cpc") or 0.0), 2),
            "My PLA Spend": round(my_spends, 2),
            "My Impressions": my_imps,
            "My Clicks": my_clicks,
            "My Orders": my_orders,
            "My Revenue": round(my_rev, 2),
            "My CVR %": round(my_cvr * 100, 2),
            "My CPC": round(my_cpc, 2),
            "My ROAS": round(my_roas, 2),
            "Top Organic Brand": top_org_brand,
            "Top Ad Brand": top_ads_brand,
            "Top Clicked Organic Brand": clk_org_brand,
            "Top Clicked Ad Brand": clk_ads_brand,
            "Top Ranked Organic Product": top_org_prod,
            "Top Ranked PLA Product": top_ads_prod,
            "Top Clicked Organic Product": clk_org_prod,
            "Top Clicked PLA Product": clk_ads_prod,
            "Action Recommendation": action,
            "Has IRIS Data": bool(ir),
        })

    kw_df = pd.DataFrame(rows)
    if not kw_df.empty:
        kw_df = kw_df.sort_values(["Volume", "My PLA Spend"], ascending=[False, False]).reset_index(drop=True)

    # Competitor Brand Dominance Summary across keywords with IRIS data
    comp_records: dict[str, dict[str, Any]] = {}
    if not kw_df.empty:
        iris_rows = kw_df[kw_df["Has IRIS Data"] & (kw_df["Volume"] > 0)]
        for _, r in iris_rows.iterrows():
            vol = int(r["Volume"])
            for col_name, metric_key in (
                ("Top Organic Brand", "org_slot_wins"),
                ("Top Ad Brand", "ad_slot_wins"),
                ("Top Clicked Ad Brand", "ad_click_wins"),
            ):
                b_win = str(r[col_name] or "-")
                if b_win in ("-", ""):
                    continue
                rec = comp_records.setdefault(
                    b_win,
                    {
                        "Brand": b_win,
                        "Is Own Brand": b_win.lower() == brand.lower(),
                        "Top Organic Wins": 0,
                        "Top Ad Wins": 0,
                        "Top Clicked Ad Wins": 0,
                        "Total Winning Slots": 0,
                        "Volume Exposed": 0,
                        "Sample Keywords": [],
                    },
                )
                if metric_key == "org_slot_wins":
                    rec["Top Organic Wins"] += 1
                elif metric_key == "ad_slot_wins":
                    rec["Top Ad Wins"] += 1
                else:
                    rec["Top Clicked Ad Wins"] += 1
                rec["Total Winning Slots"] += 1
                rec["Volume Exposed"] += vol
                if len(rec["Sample Keywords"]) < 5 and r["Keyword"] not in rec["Sample Keywords"]:
                    rec["Sample Keywords"].append(r["Keyword"])

    comp_df = pd.DataFrame(
        [
            {
                **v,
                "Sample Keywords": ", ".join(v["Sample Keywords"]),
            }
            for v in comp_records.values()
        ]
    )
    if not comp_df.empty:
        comp_df = comp_df.sort_values(
            ["Total Winning Slots", "Volume Exposed"], ascending=[False, False]
        ).reset_index(drop=True)

    # KPI summary
    if not kw_df.empty:
        iris_sub = kw_df[kw_df["Has IRIS Data"] & (kw_df["Volume"] > 0)]
        tot_vol = float(iris_sub["Volume"].sum())
        w_org_sov = (
            float((iris_sub["Organic SOV %"] * iris_sub["Volume"]).sum() / tot_vol)
            if tot_vol > 0
            else 0.0
        )
        w_ads_sov = (
            float((iris_sub["Ads SOV %"] * iris_sub["Volume"]).sum() / tot_vol)
            if tot_vol > 0
            else 0.0
        )
        top_threat = "-"
        if not comp_df.empty:
            non_own = comp_df[~comp_df["Is Own Brand"]]
            if not non_own.empty:
                top_threat = str(non_own.iloc[0]["Brand"])
        kpis = {
            "keywords_analyzed": len(kw_df),
            "iris_matched_keywords": int(kw_df["Has IRIS Data"].sum()),
            "total_search_volume": int(tot_vol),
            "weighted_organic_sov_pct": round(w_org_sov, 2),
            "weighted_ads_sov_pct": round(w_ads_sov, 2),
            "blended_my_cvr_pct": round(brand_avg_cvr * 100, 2),
            "top_threat_competitor": top_threat,
            "scale_opportunities": int(kw_df["Action Recommendation"].str.startswith("Scale").sum()),
            "defend_brand_alerts": int(kw_df["Action Recommendation"].str.startswith("Defend").sum()),
            "audit_low_cvr": int(kw_df["Action Recommendation"].str.startswith("CVR / Negative").sum()),
        }
    else:
        kpis = {
            "keywords_analyzed": 0,
            "iris_matched_keywords": 0,
            "total_search_volume": 0,
            "weighted_organic_sov_pct": 0.0,
            "weighted_ads_sov_pct": 0.0,
            "blended_my_cvr_pct": round(brand_avg_cvr * 100, 2),
            "top_threat_competitor": "-",
            "scale_opportunities": 0,
            "defend_brand_alerts": 0,
            "audit_low_cvr": 0,
        }

    return kw_df, comp_df, kpis
