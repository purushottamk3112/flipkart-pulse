

from __future__ import annotations

import html
from datetime import date, datetime
from pathlib import Path
from typing import Any

import altair as alt
import pandas as pd
import streamlit as st

from config import (
    BRAND_PORTFOLIOS,
    EXPORTS_DIR,
    IRIS_BRAND_CONFIG,
    IRIS_MARKETPLACE_MAP,
    IST,
    AccountConfig,
)
from iris_analyzer import build_iris_keyword_analysis
from iris_downloader import (
    IrisSnapshot,
    fetch_iris_brand_data,
    find_cached_iris_snapshots,
    load_iris_snapshot,
    parse_uploaded_iris_keywords,
)
from iris_excel import build_iris_workbook


def _channel_scope_from_accounts(target_accounts: list[AccountConfig]) -> str:
    codes = {a.channel_code.upper() for a in target_accounts}
    if "FKN" in codes and "FKQ" in codes:
        return "Both"
    if "FKQ" in codes:
        return "Minutes"
    return "National"


def _brand_accent(brand: str) -> tuple[str, str]:
    """Return primary and secondary hex colors (Engage purple vs ITC blue)."""
    if brand.strip().lower() == "engage":
        return "#A02B93", "#782170"
    return "#1D4ED8", "#0F172A"


def render_iris_workspace(
    selected_brand: str,
    target_accounts: list[AccountConfig],
    start_date: date,
    end_date: date,
    iris_granularity: str,
    headless_mode: bool,
) -> None:
    """Render the full Flipkart IRIS SOV, Competitor Share & Keyword CVR dashboard."""
    channel_scope = _channel_scope_from_accounts(target_accounts)
    mkt_code = IRIS_MARKETPLACE_MAP.get(channel_scope, "all")
    cfg = IRIS_BRAND_CONFIG.get(selected_brand, {})
    categories = [str(c) for c in cfg.get("categories", [])] or ["householdsuppliesandconsummables"]
    own_hex, dark_hex = _brand_accent(selected_brand)

    # Top controls row
    c_cat, c_btn1, c_btn2 = st.columns([1.4, 1.4, 1.2])
    with c_cat:
        selected_cat = st.selectbox(
            "IRIS Category",
            categories,
            index=0,
            key=f"iris_cat_{selected_brand}",
            help="Whitelisted Flipkart IRIS category for this brand.",
        )

    snap_key = f"iris_snap_{selected_brand}_{channel_scope}_{selected_cat}"

    with c_btn1:
        st.write("")
        fetch_clicked = st.button(
            f"Fetch Live IRIS ({selected_brand} · {channel_scope})",
            type="primary",
            use_container_width=True,
            key=f"iris_fetch_{selected_brand}_{channel_scope}",
        )

    # Load from session or latest matching cache automatically so brand clicks are instant
    snap: IrisSnapshot | None = st.session_state.get(snap_key)
    if snap is None:
        cached = find_cached_iris_snapshots(selected_brand, channel_scope)
        for cand in cached:
            loaded = load_iris_snapshot(cand)
            if loaded.category == selected_cat or len(categories) == 1:
                snap = loaded
                st.session_state[snap_key] = snap
                break
        if snap is None and cached:
            snap = load_iris_snapshot(cached[0])
            st.session_state[snap_key] = snap

    if fetch_clicked:
        with st.status(f"Fetching Flipkart IRIS SOV ({selected_brand} · {channel_scope} [{mkt_code}])...", expanded=True) as status:
            log_box = st.empty()
            logs: list[str] = []

            def _log(msg: str) -> None:
                logs.append(msg)
                log_box.code("\n".join(logs[-10:]))

            try:
                snap = fetch_iris_brand_data(
                    selected_brand,
                    channel_scope,
                    start_date,
                    end_date,
                    category=selected_cat,
                    granularity=iris_granularity,
                    headless=headless_mode,
                    progress_cb=_log,
                )
                st.session_state[snap_key] = snap
                status.update(
                    label=f"Loaded {len(snap.keywords)} IRIS keywords ({snap.start_date} -> {snap.end_date})",
                    state="complete",
                    expanded=False,
                )
                st.rerun()
            except Exception as exc:
                status.update(label="IRIS fetch failed", state="error", expanded=True)
                st.error(f"Could not fetch live IRIS data: {exc}")

    # Offline CSV / Excel Upload Fallback + Cache Switcher
    with st.expander("IRIS Snapshot Source / Offline CSV Upload", expanded=(snap is None)):
        u_c1, u_c2 = st.columns([1.3, 1.7])
        with u_c1:
            all_cached = find_cached_iris_snapshots(selected_brand)
            if all_cached:
                chosen_cache = st.selectbox(
                    "Saved Local IRIS Snapshots",
                    all_cached,
                    format_func=lambda p: p.name,
                    key=f"iris_cache_sel_{selected_brand}",
                )
                if st.button("Load Selected Snapshot", key=f"iris_load_c_{selected_brand}"):
                    snap = load_iris_snapshot(chosen_cache)
                    st.session_state[snap_key] = snap
                    st.rerun()
            else:
                st.info("No cached IRIS snapshot yet for this brand. Click **Fetch Live IRIS** above or upload a Search Term CSV/Excel.")
        with u_c2:
            up_file = st.file_uploader(
                "Upload Exported IRIS Search Term Report (.csv / .xlsx)",
                type=["csv", "xlsx", "xls"],
                key=f"iris_up_{selected_brand}_{channel_scope}",
            )
            if up_file is not None and st.button("Load Uploaded IRIS File", key=f"iris_apply_up_{selected_brand}"):
                try:
                    parsed_kws = parse_uploaded_iris_keywords(up_file.name, up_file.getvalue())
                    snap = IrisSnapshot(
                        brand=selected_brand,
                        channel_scope=channel_scope,
                        marketplace=mkt_code,
                        category=selected_cat,
                        start_date=start_date.isoformat(),
                        end_date=end_date.isoformat(),
                        granularity=iris_granularity,
                        fetched_at=datetime.now().isoformat(timespec="seconds"),
                        date_bounds={},
                        keywords=parsed_kws,
                        discovery_series=[],
                        ads_organic_series=[],
                        fsn_funnel=[],
                    )
                    st.session_state[snap_key] = snap
                    st.success(f"Loaded {len(parsed_kws)} keywords from `{up_file.name}`.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Upload failed: {exc}")

    if snap is None:
        return

    # Relevant keyword filter toggle
    f_c1, f_c2, f_c3, f_c4 = st.columns([1.4, 1.0, 1.4, 1.2])
    with f_c1:
        relevant_only = st.toggle(
            "Relevant Brand & Competitor KWs Only",
            value=True,
            key=f"iris_rel_{selected_brand}",
            help="Filters out unrelated neighboring category terms (e.g. detergent/dishwash) so you see pure brand & competitor SOV.",
        )

    kw_df, comp_df, kpis = build_iris_keyword_analysis(snap, relevant_only=relevant_only)

    with c_btn2:
        st.write("")
        if not kw_df.empty:
            excel_path = build_iris_workbook(snap, kw_df, comp_df, kpis)
            st.download_button(
                label=f"Export Iris Excel (.xlsx)",
                data=excel_path.read_bytes(),
                file_name=excel_path.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"iris_dl_xl_{selected_brand}_{channel_scope}",
            )

    bounds_hint = ""
    if snap.date_bounds:
        d_b = snap.date_bounds.get("DAILY")
        w_b = snap.date_bounds.get("WEEKLY")
        parts_b = []
        if d_b:
            parts_b.append(f"Daily: {d_b[0]}..{d_b[1]}")
        if w_b:
            parts_b.append(f"Weekly: {w_b[0]}..{w_b[1]}")
        bounds_hint = " · ".join(parts_b)

    st.caption(
        f"Snapshot: **{snap.brand}** · Channel: **{snap.channel_scope}** (`{snap.marketplace}`) · "
        f"IRIS Window: **{snap.start_date} → {snap.end_date}** (`{snap.granularity}`) · "
        f"Fetched: `{snap.fetched_at}`" + (f" · Available: `{bounds_hint}`" if bounds_hint else "")
    )

    # KPI Cards
    st.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-box">
                <div class="kpi-lbl">Weighted Organic SOV</div>
                <div class="kpi-val">{kpis['weighted_organic_sov_pct']:.2f}%</div>
                <div class="kpi-sub">Vol-weighted across {kpis['iris_matched_keywords']} IRIS KWs</div>
            </div>
            <div class="kpi-box">
                <div class="kpi-lbl">Weighted Ads (PLA) SOV</div>
                <div class="kpi-val">{kpis['weighted_ads_sov_pct']:.2f}%</div>
                <div class="kpi-sub">Total Search Vol: <span class="kpi-accent">{kpis['total_search_volume']:,}</span></div>
            </div>
            <div class="kpi-box">
                <div class="kpi-lbl">My Blended Keyword CVR</div>
                <div class="kpi-val">{kpis['blended_my_cvr_pct']:.2f}%</div>
                <div class="kpi-sub">Scale High-CVR Ops: <span class="kpi-accent">{kpis['scale_opportunities']}</span> KWs</div>
            </div>
            <div class="kpi-box">
                <div class="kpi-lbl">#1 Competitor Threat</div>
                <div class="kpi-val" style="font-size:1.35rem;">{html.escape(str(kpis['top_threat_competitor']))}</div>
                <div class="kpi-sub">Brand Defense Alerts: <span class="kpi-accent">{kpis['defend_brand_alerts']}</span> · Audit: {kpis['audit_low_cvr']}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if kw_df.empty:
        st.warning("No matching keywords found for current filters.")
        return

    with f_c2:
        intent_sel = st.selectbox("Intent Filter", ["All", "Generic", "Comp", "Brand"], key=f"iris_int_{selected_brand}")
    with f_c3:
        actions = ["All"] + sorted(kw_df["Action Recommendation"].unique().tolist())
        action_sel = st.selectbox("Action Bucket", actions, key=f"iris_act_{selected_brand}")
    with f_c4:
        search_q = st.text_input("Search Keyword / Competitor", "", key=f"iris_search_{selected_brand}").strip().lower()

    view_df = kw_df.copy()
    if intent_sel != "All":
        view_df = view_df[view_df["Intent"] == intent_sel]
    if action_sel != "All":
        view_df = view_df[view_df["Action Recommendation"] == action_sel]
    if search_q:
        mask = (
            view_df["Keyword"].str.lower().str.contains(search_q, na=False)
            | view_df["Top Organic Brand"].str.lower().str.contains(search_q, na=False)
            | view_df["Top Ad Brand"].str.lower().str.contains(search_q, na=False)
            | view_df["Top Clicked Ad Brand"].str.lower().str.contains(search_q, na=False)
        )
        view_df = view_df[mask]

    if view_df.empty:
        st.info("No keywords match the selected filters.")
        return

    t_sov, t_quad, t_comp, t_act, t_fsn = st.tabs([
        "Competitor Market Share SOV (Graphs)",
        "Ads vs Organic & CVR Quadrant",
        "Competitor Dominance & Slot Winners",
        "Keyword Playbook & Matrix",
        "FSN Funnel (IRIS)",
    ])

    # ------------------------------------------------------------------
    # TAB 1: Competitor Market Share SOV Graph per Keyword
    # ------------------------------------------------------------------
    with t_sov:
        iris_only = view_df[view_df["Has IRIS Data"]].copy()
        if iris_only.empty:
            st.info("No IRIS search-term rows match the current filter.")
        else:
            sc1, sc2 = st.columns([1.6, 1.0])
            with sc1:
                sov_mode = st.radio(
                    "SOV Share View",
                    ["Ads Market Share (Your Brand vs Competitors)", "Organic Market Share (Your Brand vs Competitors)", "Side-by-Side Organic vs Ads SOV"],
                    horizontal=True,
                    key=f"iris_sov_mode_{selected_brand}",
                )
            with sc2:
                top_n = st.slider("Top Keywords by Volume", min_value=5, max_value=35, value=15, key=f"iris_topn_{selected_brand}")

            top_df = iris_only.sort_values("Volume", ascending=False).head(top_n).copy()

            if sov_mode == "Side-by-Side Organic vs Ads SOV":
                melt_df = top_df.melt(
                    id_vars=["Keyword", "Volume", "My CVR %", "Top Organic Brand", "Top Ad Brand", "Action Recommendation"],
                    value_vars=["Organic SOV %", "Ads SOV %"],
                    var_name="SOV Channel",
                    value_name="SOV %",
                )
                chart = (
                    alt.Chart(melt_df)
                    .mark_bar(cornerRadiusEnd=3)
                    .encode(
                        x=alt.X("SOV %:Q", title="Share of Voice (%)"),
                        y=alt.Y("Keyword:N", sort=top_df["Keyword"].tolist(), title=None),
                        yOffset="SOV Channel:N",
                        color=alt.Color(
                            "SOV Channel:N",
                            scale=alt.Scale(domain=["Organic SOV %", "Ads SOV %"], range=["#0D9488", own_hex]),
                        ),
                        tooltip=[
                            "Keyword:N", "SOV Channel:N", alt.Tooltip("SOV %:Q", format=".2f"),
                            alt.Tooltip("Volume:Q", format=","), alt.Tooltip("My CVR %:Q", format=".2f"),
                            "Top Organic Brand:N", "Top Ad Brand:N", "Action Recommendation:N",
                        ],
                    )
                    .properties(height=max(380, len(top_df) * 28))
                )
                st.altair_chart(chart, use_container_width=True)
            else:
                is_ads = sov_mode.startswith("Ads")
                own_col = "Ads SOV %" if is_ads else "Organic SOV %"
                comp_col = "Comp Ads SOV %" if is_ads else "Comp Organic SOV %"
                winner_col = "Top Ad Brand" if is_ads else "Top Organic Brand"
                own_lbl = f"{selected_brand} {'Ads' if is_ads else 'Organic'} SOV"
                comp_lbl = f"Competitors {'Ads' if is_ads else 'Organic'} Share"

                stacked_rows = []
                for _, r in top_df.iterrows():
                    stacked_rows.append({
                        "Keyword": r["Keyword"],
                        "Segment": own_lbl,
                        "Share %": float(r[own_col]),
                        "Volume": int(r["Volume"]),
                        "Winner": str(r[winner_col]),
                        "My CVR %": float(r["My CVR %"]),
                        "Action": str(r["Action Recommendation"]),
                        "OrderIdx": 0,
                    })
                    stacked_rows.append({
                        "Keyword": r["Keyword"],
                        "Segment": comp_lbl,
                        "Share %": float(r[comp_col]),
                        "Volume": int(r["Volume"]),
                        "Winner": str(r[winner_col]),
                        "My CVR %": float(r["My CVR %"]),
                        "Action": str(r["Action Recommendation"]),
                        "OrderIdx": 1,
                    })
                sdf = pd.DataFrame(stacked_rows)

                bars = (
                    alt.Chart(sdf)
                    .mark_bar()
                    .encode(
                        x=alt.X("Share %:Q", stack="zero", scale=alt.Scale(domain=[0, 100]), title="Market Share SOV (%)"),
                        y=alt.Y("Keyword:N", sort=top_df["Keyword"].tolist(), title=None),
                        order=alt.Order("OrderIdx:Q", sort="ascending"),
                        color=alt.Color(
                            "Segment:N",
                            scale=alt.Scale(domain=[own_lbl, comp_lbl], range=[own_hex, "#CBD5E1"]),
                            legend=alt.Legend(orient="top"),
                        ),
                        tooltip=[
                            "Keyword:N", "Segment:N", alt.Tooltip("Share %:Q", format=".2f"),
                            alt.Tooltip("Volume:Q", format=","), alt.Tooltip("Winner:N", title="Top Slot Brand"),
                            alt.Tooltip("My CVR %:Q", format=".2f"), "Action:N",
                        ],
                    )
                )
                labels = (
                    alt.Chart(top_df)
                    .mark_text(align="left", dx=5, fontSize=11, color="#0F172A")
                    .encode(
                        x=alt.value(0),
                        y=alt.Y("Keyword:N", sort=top_df["Keyword"].tolist()),
                        text=alt.Text("Label:N"),
                    )
                    .transform_calculate(
                        Label=f"format(datum['{own_col}'], '.1f') + '% {selected_brand} | #1: ' + datum['{winner_col}']"
                    )
                )
                st.altair_chart((bars + labels).properties(height=max(400, len(top_df) * 28)), use_container_width=True)

            # Discovery SOV trend if present
            if snap.discovery_series:
                st.markdown("#### Category Discovery SOV Trend")
                ts_rows = []
                for ser in snap.discovery_series:
                    lbl = ser.get("label", "Series")
                    for pt in ser.get("points", []):
                        ts_ms = pt.get("ts_ms")
                        if ts_ms:
                            dt = datetime.fromtimestamp(ts_ms / 1000.0).strftime("%d %b")
                            ts_rows.append({"Period": dt, "ts": ts_ms, "Series": lbl, "Discovery SOV %": round(float(pt.get("sov", 0)) * 100, 2)})
                if ts_rows:
                    ts_df = pd.DataFrame(ts_rows).sort_values("ts")
                    line = (
                        alt.Chart(ts_df)
                        .mark_line(point=True, strokeWidth=2.5)
                        .encode(
                            x=alt.X("Period:N", sort=ts_df["Period"].tolist()),
                            y=alt.Y("Discovery SOV %:Q"),
                            color="Series:N",
                            tooltip=["Period:N", "Series:N", alt.Tooltip("Discovery SOV %:Q", format=".2f")],
                        )
                        .properties(height=260)
                    )
                    st.altair_chart(line, use_container_width=True)

    # ------------------------------------------------------------------
    # TAB 2: Ads vs Organic & CVR Opportunity Quadrant
    # ------------------------------------------------------------------
    with t_quad:
        q_df = view_df[view_df["Has IRIS Data"] & (view_df["Volume"] > 0)].head(60).copy()
        if q_df.empty:
            st.info("No IRIS keywords available for quadrant plot.")
        else:
            st.markdown(
                "**How to read this:** Bottom-right = **Paid-Dependent** (fix Organic SEO/images/ratings). "
                "Bottom-left + Large Bubble + High CVR = **Scale Ads Immediately**! "
                "Top-right = **Category Stronghold** (defend / cap CPC)."
            )
            scatter = (
                alt.Chart(q_df)
                .mark_circle(opacity=0.82, stroke="#0F172A", strokeWidth=0.6)
                .encode(
                    x=alt.X("Ads SOV %:Q", title="Your Ads (PLA) SOV %"),
                    y=alt.Y("Organic SOV %:Q", title="Your Organic SOV %"),
                    size=alt.Size("Volume:Q", scale=alt.Scale(range=[80, 1400]), title="Search Volume"),
                    color=alt.Color("Action Recommendation:N", legend=alt.Legend(orient="bottom")),
                    tooltip=[
                        "Keyword:N", "Intent:N", alt.Tooltip("Volume:Q", format=","),
                        alt.Tooltip("Organic SOV %:Q", format=".2f"), alt.Tooltip("Ads SOV %:Q", format=".2f"),
                        alt.Tooltip("My PLA Spend:Q", format=",.0f"), alt.Tooltip("My Orders:Q", format=","),
                        alt.Tooltip("My CVR %:Q", format=".2f"), "Top Organic Brand:N", "Top Ad Brand:N", "Action Recommendation:N",
                    ],
                )
                .properties(height=450)
                .interactive()
            )
            st.altair_chart(scatter, use_container_width=True)

            # High CVR vs SOV Gap chart
            cvr_df = view_df[view_df["My Clicks"] >= 10].sort_values("My CVR %", ascending=False).head(20)
            if not cvr_df.empty:
                st.markdown("#### Highest-Converting Keywords (Beat Competitor CVR Targets)")
                cvr_chart = (
                    alt.Chart(cvr_df)
                    .mark_bar(cornerRadiusEnd=3, color="#0D9488")
                    .encode(
                        x=alt.X("My CVR %:Q", title="Your Paid Keyword CVR %"),
                        y=alt.Y("Keyword:N", sort=cvr_df["Keyword"].tolist(), title=None),
                        tooltip=[
                            "Keyword:N", "Intent:N", alt.Tooltip("My CVR %:Q", format=".2f"),
                            alt.Tooltip("Ads SOV %:Q", format=".2f"), alt.Tooltip("Organic SOV %:Q", format=".2f"),
                            alt.Tooltip("My Orders:Q", format=","), alt.Tooltip("My PLA Spend:Q", format=",.0f"),
                            "Top Ad Brand:N",
                        ],
                    )
                    .properties(height=max(300, len(cvr_df) * 22))
                )
                st.altair_chart(cvr_chart, use_container_width=True)

    # ------------------------------------------------------------------
    # TAB 3: Competitor Dominance & Keyword Deep Dive
    # ------------------------------------------------------------------
    with t_comp:
        if comp_df.empty:
            st.info("No competitor brand slot data available.")
        else:
            top_comp = comp_df.head(12)
            melt_comp = top_comp.melt(
                id_vars=["Brand", "Total Winning Slots", "Volume Exposed"],
                value_vars=["Top Organic Wins", "Top Ad Wins", "Top Clicked Ad Wins"],
                var_name="Slot Type",
                value_name="Keyword Wins",
            )
            c_chart = (
                alt.Chart(melt_comp)
                .mark_bar()
                .encode(
                    x=alt.X("Brand:N", sort=top_comp["Brand"].tolist(), title=None),
                    y=alt.Y("Keyword Wins:Q", title="#1 Slot Wins Across Search Terms"),
                    xOffset="Slot Type:N",
                    color=alt.Color(
                        "Slot Type:N",
                        scale=alt.Scale(
                            domain=["Top Organic Wins", "Top Ad Wins", "Top Clicked Ad Wins"],
                            range=["#0D9488", own_hex, "#F59E0B"],
                        ),
                    ),
                    tooltip=["Brand:N", "Slot Type:N", "Keyword Wins:Q", alt.Tooltip("Volume Exposed:Q", format=",")],
                )
                .properties(height=340)
            )
            st.altair_chart(c_chart, use_container_width=True)
            st.dataframe(comp_df, use_container_width=True, hide_index=True)

        st.markdown("#### Single-Keyword Competitor & Product Winner Inspector")
        kw_choices = view_df["Keyword"].tolist()
        picked_kw = st.selectbox("Select Keyword to Inspect", kw_choices, key=f"iris_pick_kw_{selected_brand}")
        r_pick = view_df[view_df["Keyword"] == picked_kw].iloc[0]
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Search Volume", f"{int(r_pick['Volume']):,}")
        p2.metric("My Organic SOV", f"{r_pick['Organic SOV %']:.2f}%")
        p3.metric("My Ads (PLA) SOV", f"{r_pick['Ads SOV %']:.2f}%")
        p4.metric("My Paid CVR", f"{r_pick['My CVR %']:.2f}% ({int(r_pick['My Orders']):,} orders)")
        st.info(
            f"**Top Ranked Organic:** `{r_pick['Top Ranked Organic Product'] or '-'}` ({r_pick['Top Organic Brand']})  \n"
            f"**Top Ranked Ad (PLA):** `{r_pick['Top Ranked PLA Product'] or '-'}` ({r_pick['Top Ad Brand']})  \n"
            f"**Top Clicked Organic:** `{r_pick['Top Clicked Organic Product'] or '-'}` ({r_pick['Top Clicked Organic Brand']})  \n"
            f"**Top Clicked Ad (PLA):** `{r_pick['Top Clicked PLA Product'] or '-'}` ({r_pick['Top Clicked Ad Brand']})  \n"
            f"**Recommended Move:** **{r_pick['Action Recommendation']}**"
        )

    # ------------------------------------------------------------------
    # TAB 4: Keyword Playbook & Full Matrix
    # ------------------------------------------------------------------
    with t_act:
        act_summary = (
            view_df.groupby("Action Recommendation", as_index=False)
            .agg(
                Keywords=("Keyword", "count"),
                Total_Volume=("Volume", "sum"),
                My_Spend=("My PLA Spend", "sum"),
                My_Orders=("My Orders", "sum"),
                Avg_Organic_SOV=("Organic SOV %", "mean"),
                Avg_Ads_SOV=("Ads SOV %", "mean"),
            )
            .sort_values("Total_Volume", ascending=False)
        )
        st.markdown("#### Action Playbook Summary")
        st.dataframe(act_summary, use_container_width=True, hide_index=True)

        st.markdown("#### Full Fused Keyword SOV & CVR Matrix")
        disp_cols = [
            "Keyword", "Intent", "Portfolio", "Volume",
            "Organic SOV %", "Ads SOV %", "Comp Organic SOV %", "Comp Ads SOV %",
            "IRIS Ads CTR %", "IRIS Ads CPC",
            "My PLA Spend", "My Clicks", "My Orders", "My CVR %", "My ROAS",
            "Top Organic Brand", "Top Ad Brand", "Top Clicked Ad Brand", "Action Recommendation",
        ]
        st.dataframe(view_df[disp_cols], use_container_width=True, hide_index=True)

    # ------------------------------------------------------------------
    # TAB 5: IRIS FSN Funnel (Ads + Organic)
    # ------------------------------------------------------------------
    with t_fsn:
        if not snap.fsn_funnel:
            st.info("No FSN-level IRIS funnel rows available for this date/granularity window.")
        else:
            fsn_iris_df = pd.DataFrame(snap.fsn_funnel)
            st.dataframe(fsn_iris_df, use_container_width=True, hide_index=True)
