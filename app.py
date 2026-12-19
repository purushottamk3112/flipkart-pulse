

from __future__ import annotations

import calendar
import html
import importlib
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st

import config as _cfg_mod

importlib.reload(_cfg_mod)

import mappings as _map_mod

importlib.reload(_map_mod)

import reports_downloader as _rd_mod

importlib.reload(_rd_mod)

import excel_builder as _eb_mod
import iris_downloader as _id_mod

importlib.reload(_eb_mod)
importlib.reload(_id_mod)

import iris_analyzer as _ia_mod
import iris_excel as _ie_mod

importlib.reload(_ia_mod)
importlib.reload(_ie_mod)

import iris_ui as _iu_mod

importlib.reload(_iu_mod)

from config import (
    BRAND_PORTFOLIOS,
    BROWSER_PROFILE_DIR,
    EXPORTS_DIR,
    IST,
    RAW_DOWNLOADS_DIR,
    AccountConfig,
    ensure_directories,
    get_account,
    get_accounts_for_brand,
    get_brands,
    get_portfolios_for_channel,
)
from excel_builder import ChannelDataset, build_report_workbook
from mappings import (
    build_fsn_template_excel,
    load_fsn_mapping,
    load_plan_targets,
    normalize_pca_daily_df,
    normalize_pla_daily_df,
    normalize_pla_fsn_df,
    normalize_pla_keyword_df,
    normalize_pla_placement_df,
    parse_uploaded_fsn_mapping,
    read_flipkart_report_csv,
    resolve_fsn_df_for_channel,
    save_fsn_mapping,
    save_plan_targets,
)
from iris_ui import render_iris_workspace
from reports_downloader import (
    download_account_reports,
    open_browser_for_login,
    sync_chromium_profile_from_monitor,
)

ensure_directories()

st.set_page_config(
    page_title="FlipPulse Studio · Flipkart Ads Reporting",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)


def _inject_studio_css() -> None:
    st.markdown(
        """
        <style>
        /* Layout & Typography */
        html, body, [class*="css"] {
            font-family: 'Inter', 'Segoe UI', -apple-system, BlinkMacSystemFont, sans-serif;
            font-variant-numeric: tabular-nums;
        }
        .stApp,
        [data-testid="stAppViewContainer"],
        [data-testid="stMain"] {
            background:
                radial-gradient(960px 460px at 90% -6%, rgba(37, 99, 235, 0.14) 0%, transparent 62%),
                radial-gradient(760px 420px at 6% 10%, rgba(99, 102, 241, 0.09) 0%, transparent 58%),
                linear-gradient(165deg, #E8EFF9 0%, #EEF3FB 50%, #E3ECF8 100%) !important;
            background-attachment: fixed !important;
        }
        [data-testid="stHeader"] {
            background: transparent !important;
        }
        .block-container {
            padding-top: 1.25rem !important;
            padding-bottom: 2.5rem !important;
            max-width: 1440px;
        }
        /* Hide default Streamlit hamburger & footer clutter while keeping sidebar toggle */
        #MainMenu { visibility: hidden; }
        footer { visibility: hidden; }

        /* Sidebar */
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #FFFFFF 0%, #F4F7FD 100%) !important;
            border-right: 1px solid #CBD5E1;
            box-shadow: 4px 0 24px rgba(15, 23, 42, 0.04);
        }
        .session-box {
            background: #F8FAFF;
            border: 1px solid #DCE5F4;
            border-radius: 10px;
            padding: 9px 12px;
            margin-bottom: 10px;
            font-size: 12px;
            font-weight: 600;
            color: #1E293B;
        }
        .session-hint {
            font-size: 11px;
            color: #64748B;
            font-weight: 400;
            margin-top: 2px;
        }
        section[data-testid="stSidebar"] .block-container {
            padding-top: 1.25rem !important;
        }
        .sidebar-brand {
            display: flex;
            align-items: center;
            gap: 10px;
            padding: 6px 2px 14px 2px;
            border-bottom: 1px solid #E2E8F0;
            margin-bottom: 14px;
        }
        .sidebar-logo {
            width: 36px;
            height: 36px;
            border-radius: 10px;
            background: linear-gradient(135deg, #0B1F44 0%, #1D4ED8 100%);
            color: #FFFFFF;
            display: flex;
            align-items: center;
            justify-content: center;
            font-weight: 800;
            font-size: 14px;
            letter-spacing: -0.02em;
            box-shadow: 0 4px 10px rgba(29, 78, 216, 0.22);
        }
        .sidebar-title {
            font-size: 16px;
            font-weight: 700;
            color: #0F172A;
            line-height: 1.15;
        }
        .sidebar-sub {
            font-size: 11px;
            color: #64748B;
            font-weight: 500;
        }
        .sec-label {
            font-size: 11px;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.06em;
            color: #64748B;
            margin: 12px 0 6px 0;
        }

        /* Hero Banner */
        .hero-card {
            background: linear-gradient(135deg, #0B1F44 0%, #15346B 55%, #1D4ED8 100%);
            border-radius: 16px;
            padding: 20px 26px;
            color: #FFFFFF;
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            margin-bottom: 18px;
            box-shadow: 0 10px 28px rgba(11, 31, 68, 0.14);
        }
        .hero-kicker {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            background: rgba(255, 255, 255, 0.13);
            border: 1px solid rgba(255, 255, 255, 0.18);
            padding: 3px 10px;
            border-radius: 999px;
            font-size: 11px;
            font-weight: 600;
            letter-spacing: 0.03em;
            color: #DBEAFE;
            margin-bottom: 8px;
        }
        .hero-heading {
            font-size: 24px;
            font-weight: 800;
            letter-spacing: -0.02em;
            margin: 0;
            line-height: 1.2;
            color: #FFFFFF;
        }
        .hero-meta {
            font-size: 13px;
            color: #CBD5E1;
            margin-top: 4px;
        }
        .hero-pills {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            align-items: center;
        }
        .h-pill {
            background: rgba(255, 255, 255, 0.12);
            border: 1px solid rgba(255, 255, 255, 0.22);
            border-radius: 10px;
            padding: 8px 14px;
            font-size: 12px;
            font-weight: 600;
            color: #FFFFFF;
            backdrop-filter: blur(6px);
        }
        .h-pill-ok {
            background: rgba(16, 185, 129, 0.18);
            border-color: rgba(52, 211, 153, 0.45);
            color: #ECFDF5;
        }
        .h-pill-warn {
            background: rgba(245, 158, 11, 0.20);
            border-color: rgba(251, 191, 36, 0.45);
            color: #FFFBEB;
        }

        /* Account Target Cards */
        .acc-card {
            background: rgba(255, 255, 255, 0.94);
            backdrop-filter: blur(8px);
            border: 1px solid rgba(203, 213, 225, 0.85);
            border-radius: 14px;
            padding: 15px 18px;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.05);
            transition: transform 0.16s ease, box-shadow 0.16s ease, border-color 0.16s ease;
        }
        .acc-card:hover {
            transform: translateY(-2px);
            border-color: #93C5FD;
            box-shadow: 0 10px 24px rgba(29, 78, 216, 0.09);
        }
        .acc-top {
            display: flex;
            align-items: center;
            justify-content: space-between;
            margin-bottom: 6px;
        }
        .acc-name {
            font-size: 14px;
            font-weight: 700;
            color: #0F172A;
        }
        .acc-badge {
            font-size: 11px;
            font-weight: 700;
            padding: 2px 9px;
            border-radius: 999px;
            background: #EFF6FF;
            color: #1D4ED8;
            border: 1px solid #BFDBFE;
        }
        .acc-badge-fkq {
            background: #F5F3FF;
            color: #6D28D9;
            border-color: #DDD6FE;
        }
        .acc-detail {
            font-size: 12px;
            color: #475569;
            line-height: 1.5;
        }
        .acc-code {
            font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
            font-size: 11px;
            background: #F1F5F9;
            padding: 1px 6px;
            border-radius: 4px;
            color: #334155;
        }

        /* KPI Metric Cards */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(4, minmax(0, 1fr));
            gap: 12px;
            margin: 10px 0 14px 0;
        }
        .kpi-box {
            background: rgba(255, 255, 255, 0.95);
            backdrop-filter: blur(8px);
            border: 1px solid rgba(203, 213, 225, 0.85);
            border-radius: 14px;
            padding: 15px 18px;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.05);
            transition: transform 0.15s ease, box-shadow 0.15s ease;
        }
        .kpi-box:hover {
            transform: translateY(-1px);
            box-shadow: 0 8px 20px rgba(15, 23, 42, 0.07);
        }
        .kpi-lbl {
            font-size: 11px;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: #64748B;
        }
        .kpi-val {
            font-size: 21px;
            font-weight: 800;
            color: #0F172A;
            margin-top: 4px;
            letter-spacing: -0.02em;
        }
        .kpi-sub {
            font-size: 12px;
            color: #475569;
            margin-top: 3px;
        }
        .kpi-accent {
            color: #1D4ED8;
            font-weight: 700;
        }

        /* Tabs & Buttons */
        .stTabs [data-baseweb="tab-list"] {
            gap: 6px;
            background: rgba(255, 255, 255, 0.92);
            backdrop-filter: blur(8px);
            padding: 6px;
            border-radius: 12px;
            border: 1px solid rgba(203, 213, 225, 0.85);
            box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
        }
        .stTabs [data-baseweb="tab"] {
            border-radius: 8px;
            padding: 8px 16px;
            font-weight: 600;
            font-size: 13px;
            color: #475569;
            transition: background 0.15s ease, color 0.15s ease;
        }
        .stTabs [aria-selected="true"] {
            background: linear-gradient(135deg, #0B1F44 0%, #163A7A 100%) !important;
            color: #FFFFFF !important;
            box-shadow: 0 3px 8px rgba(11, 31, 68, 0.22);
        }
        div[data-testid="stButton"] > button[kind="primary"],
        div[data-testid="stDownloadButton"] > button[kind="primary"] {
            border-radius: 10px;
            font-weight: 700;
            padding: 0.6rem 1.25rem;
            box-shadow: 0 4px 12px rgba(29, 78, 216, 0.22);
            transition: all 0.15s ease;
        }
        div[data-testid="stButton"] > button,
        div[data-testid="stDownloadButton"] > button {
            border-radius: 10px;
            font-weight: 600;
        }
        div[data-testid="stExpander"],
        div[data-testid="stDataFrame"] {
            background: rgba(255, 255, 255, 0.96);
            border-radius: 14px;
            border: 1px solid rgba(203, 213, 225, 0.85);
            box-shadow: 0 3px 12px rgba(15, 23, 42, 0.04);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _session_health() -> tuple[bool, str]:
    """Check whether local Chromium profile has an existing Flipkart cookie file."""
    for rel in ("Default/Network/Cookies", "Default/Cookies"):
        p = BROWSER_PROFILE_DIR / rel
        if p.exists():
            ts = datetime.fromtimestamp(p.stat().st_mtime, tz=IST).strftime("%d %b, %I:%M %p")
            return True, f"Session Active · {ts}"
    return False, "Sign-In Needed"


def _process_raw_dir(
    account: AccountConfig,
    start_date: date,
    end_date: date,
    raw_dir: Path,
    fsn_lookup: dict[str, str],
    plan_targets: dict,
    include_keywords: bool = False,
) -> ChannelDataset:
    def _load(name: str) -> pd.DataFrame:
        p = raw_dir / f"{name}.csv"
        if not p.exists():
            return pd.DataFrame()
        _, df = read_flipkart_report_csv(p)
        return df

    pla_fsn_raw = _load("pla_fsn")
    pla_daily_raw = _load("pla_daily")
    pla_place_raw = _load("pla_placement")
    pca_daily_raw = _load("pca_daily")
    pla_kw_raw = _load("pla_keyword") if include_keywords else pd.DataFrame()

    ch = account.channel_code
    pla_fsn_df, unmapped_fsns = normalize_pla_fsn_df(pla_fsn_raw, account.brand, fsn_lookup, channel_code=ch)
    pla_daily_df = normalize_pla_daily_df(pla_daily_raw, account.brand, channel_code=ch)
    pla_place_df = normalize_pla_placement_df(pla_place_raw, account.brand, channel_code=ch)
    pca_daily_df = normalize_pca_daily_df(pca_daily_raw, account.brand, channel_code=ch)
    pla_kw_df = normalize_pla_keyword_df(pla_kw_raw, account.brand, channel_code=ch) if include_keywords else None

    return ChannelDataset(
        account=account,
        start_date=start_date,
        end_date=end_date,
        pla_fsn_df=pla_fsn_df,
        pla_daily_df=pla_daily_df,
        pla_place_df=pla_place_df,
        pca_daily_df=pca_daily_df,
        plan_targets=plan_targets,
        unmapped_fsns=unmapped_fsns,
        pla_kw_df=pla_kw_df,
    )


def _quick_dates(preset: str, ref_today: date) -> tuple[date, date]:
    days_m = calendar.monthrange(ref_today.year, ref_today.month)[1]
    if preset == "Week 1 (1st - 7th)":
        return date(ref_today.year, ref_today.month, 1), date(ref_today.year, ref_today.month, 7)
    if preset == "Week 2 (8th - 14th)":
        return date(ref_today.year, ref_today.month, 8), date(ref_today.year, ref_today.month, 14)
    if preset == "Week 3 (15th - 21st)":
        return date(ref_today.year, ref_today.month, 15), min(date(ref_today.year, ref_today.month, 21), ref_today)
    if preset == "Week 4 (22nd - End)":
        return date(ref_today.year, ref_today.month, 22), min(date(ref_today.year, ref_today.month, days_m), ref_today)
    if preset == "Last 7 Days":
        return ref_today - timedelta(days=7), ref_today - timedelta(days=1)
    if preset == "MTD (1st - Yesterday)":
        end = max(date(ref_today.year, ref_today.month, 1), ref_today - timedelta(days=1))
        return date(ref_today.year, ref_today.month, 1), end
    if preset == "Full Current Month":
        return date(ref_today.year, ref_today.month, 1), min(date(ref_today.year, ref_today.month, days_m), ref_today)
    if preset == "Last Month (Full)":
        first_this = date(ref_today.year, ref_today.month, 1)
        last_prev = first_this - timedelta(days=1)
        return date(last_prev.year, last_prev.month, 1), last_prev
    return date(ref_today.year, ref_today.month, 1), date(ref_today.year, ref_today.month, 7)


def _iris_quick_dates(preset: str, ref_today: date) -> tuple[date, date]:
    # Flipkart IRIS data typically lags ~6 days (latest completed week/day)
    latest_safe = ref_today - timedelta(days=6)
    if preset == "Last 4 Weeks":
        return latest_safe - timedelta(days=27), latest_safe
    if preset == "Last 8 Weeks":
        return latest_safe - timedelta(days=55), latest_safe
    if preset == "Last 12 Weeks":
        return latest_safe - timedelta(days=83), latest_safe
    if preset == "Last 24 Weeks":
        return latest_safe - timedelta(days=167), latest_safe
    if preset == "Last 7 Days":
        return latest_safe - timedelta(days=6), latest_safe
    if preset == "Last 30 Days":
        return latest_safe - timedelta(days=29), latest_safe
    if preset == "MTD (1st - Latest)":
        return date(latest_safe.year, latest_safe.month, 1), latest_safe
    return latest_safe - timedelta(days=27), latest_safe


def _rebuild_from_dirs(
    brand: str,
    accounts: list[AccountConfig],
    start_date: date,
    end_date: date,
    raw_dirs: dict[str, Path],
    report_mode: str = "Weekly",
) -> tuple[list[ChannelDataset], Path]:
    cur_fsn_df = load_fsn_mapping(brand)
    is_monthly = report_mode.lower() == "monthly"
    month_tag = end_date.strftime("%Y-%m")
    datasets: list[ChannelDataset] = []
    for acc in accounts:
        r_dir = raw_dirs[acc.channel_code]
        ch_fsn_df = resolve_fsn_df_for_channel(cur_fsn_df, acc.brand, acc.channel_code)
        cur_lookup = {
            str(r["FSN ID"]).strip().upper(): str(r["Portfolio"]).strip()
            for _, r in ch_fsn_df.iterrows()
            if str(r["FSN ID"]).strip() and str(r["Portfolio"]).strip()
        }
        plan_data = load_plan_targets(acc.brand, acc.channel_code, month_tag)
        ds = _process_raw_dir(
            acc, start_date, end_date, r_dir, cur_lookup, plan_data, include_keywords=is_monthly
        )
        datasets.append(ds)
    out_path = build_report_workbook(brand, datasets, cur_fsn_df, report_type_label=report_mode)
    st.session_state["last_datasets"] = datasets
    st.session_state["last_export_path"] = str(out_path)
    st.session_state["last_report_mode"] = report_mode
    return datasets, out_path


def _apply_fsn_update_and_rebuild(
    brand: str,
    existing_df: pd.DataFrame,
    incoming_df: pd.DataFrame,
    accounts: list[AccountConfig],
    start_date: date,
    end_date: date,
    report_mode: str = "Weekly",
) -> Path:
    merged = (
        pd.concat([existing_df, incoming_df], ignore_index=True)
        .drop_duplicates(subset=["FSN ID"], keep="last")
    )
    saved_path = save_fsn_mapping(brand, merged)
    if st.session_state.get("last_raw_dirs"):
        active_mode = st.session_state.get("last_report_mode", report_mode)
        _rebuild_from_dirs(
            brand,
            accounts,
            start_date,
            end_date,
            {k: Path(v) for k, v in st.session_state["last_raw_dirs"].items()},
            report_mode=active_mode,
        )
    return saved_path


def _enrich_preview_df(df: pd.DataFrame, group_cols: list[str]) -> pd.DataFrame:
    if df.empty:
        return df
    agg = df.groupby(group_cols, as_index=False)[["Spends", "Impressions", "Clicks", "Orders", "Revenue"]].sum()
    tot_sp = float(agg["Spends"].sum())
    agg["CTR %"] = agg.apply(lambda r: (r["Clicks"] / r["Impressions"] * 100) if r["Impressions"] else 0.0, axis=1)
    agg["CVR %"] = agg.apply(lambda r: (r["Orders"] / r["Clicks"] * 100) if r["Clicks"] else 0.0, axis=1)
    agg["ROAS"] = agg.apply(lambda r: (r["Revenue"] / r["Spends"]) if r["Spends"] else 0.0, axis=1)
    agg["Spend Share %"] = agg.apply(lambda r: (r["Spends"] / tot_sp * 100) if tot_sp else 0.0, axis=1)
    return agg.sort_values("Spends", ascending=False).reset_index(drop=True)


_METRIC_COL_CONFIG = {
    "Spends": st.column_config.NumberColumn("Spends (₹)", format="₹%,.0f"),
    "Impressions": st.column_config.NumberColumn("Impressions", format="%,d"),
    "Clicks": st.column_config.NumberColumn("Clicks", format="%,d"),
    "Orders": st.column_config.NumberColumn("Orders", format="%,d"),
    "Revenue": st.column_config.NumberColumn("Revenue (₹)", format="₹%,.0f"),
    "CTR %": st.column_config.NumberColumn("CTR", format="%.2f%%"),
    "CVR %": st.column_config.NumberColumn("CVR", format="%.1f%%"),
    "ROAS": st.column_config.NumberColumn("ROAS", format="%.2fx"),
    "Spend Share %": st.column_config.ProgressColumn("Spend %", format="%.1f%%", min_value=0, max_value=100),
}


def _render_channel_preview(
    ds: ChannelDataset,
    brand: str,
    fsn_df: pd.DataFrame,
    target_accounts: list[AccountConfig],
    start_date: date,
    end_date: date,
    report_mode: str,
) -> None:
    pla_sp = float(ds.pla_fsn_df["Spends"].sum()) if not ds.pla_fsn_df.empty else 0.0
    pca_sp = float(ds.pca_daily_df["Spends"].sum()) if not ds.pca_daily_df.empty else 0.0
    pla_rev = float(ds.pla_fsn_df["Revenue"].sum()) if not ds.pla_fsn_df.empty else 0.0
    pca_rev = float(ds.pca_daily_df["Revenue"].sum()) if not ds.pca_daily_df.empty else 0.0
    pla_ord = int(ds.pla_fsn_df["Orders"].sum()) if not ds.pla_fsn_df.empty else 0
    pca_ord = int(ds.pca_daily_df["Orders"].sum()) if not ds.pca_daily_df.empty else 0
    tot_sp = pla_sp + pca_sp
    tot_rev = pla_rev + pca_rev
    tot_roas = (tot_rev / tot_sp) if tot_sp > 0 else 0.0
    pla_roas = (pla_rev / pla_sp) if pla_sp > 0 else 0.0
    pca_roas = (pca_rev / pca_sp) if pca_sp > 0 else 0.0
    kw_cnt = len(ds.pla_kw_df) if ds.pla_kw_df is not None else 0

    st.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-box">
                <div class="kpi-lbl">{html.escape(ds.account.channel_code)} · Total Ad Spend (PLA + PCA)</div>
                <div class="kpi-val">₹{tot_sp:,.0f}</div>
                <div class="kpi-sub">Blended ROAS: <span class="kpi-accent">{tot_roas:.2f}x</span> · {pla_ord + pca_ord:,} Orders</div>
            </div>
            <div class="kpi-box">
                <div class="kpi-lbl">PLA Spend & Revenue</div>
                <div class="kpi-val">₹{pla_sp:,.0f}</div>
                <div class="kpi-sub">Rev: ₹{pla_rev:,.0f} · ROAS: <span class="kpi-accent">{pla_roas:.2f}x</span></div>
            </div>
            <div class="kpi-box">
                <div class="kpi-lbl">PCA Spend & Revenue (Isolated)</div>
                <div class="kpi-val">₹{pca_sp:,.0f}</div>
                <div class="kpi-sub">Rev: ₹{pca_rev:,.0f} · ROAS: <span class="kpi-accent">{pca_roas:.2f}x</span></div>
            </div>
            <div class="kpi-box">
                <div class="kpi-lbl">Records Processed</div>
                <div class="kpi-val">{len(ds.pla_fsn_df):,} FSN · {len(ds.pla_place_df):,} Pl</div>
                <div class="kpi-sub">Keywords: <span class="kpi-accent">{kw_cnt:,}</span> · Unmapped FSNs: {len(ds.unmapped_fsns)}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if ds.unmapped_fsns:
        st.warning(
            f"{len(ds.unmapped_fsns)} new FSN(s) were not in `{brand}` FSN Master (used Campaign Name fallback). "
            "Edit Portfolio below and save:"
        )
        unm_df = pd.DataFrame(ds.unmapped_fsns)[["FSN ID", "Product Name", "Portfolio"]]
        edited_unm = st.data_editor(
            unm_df,
            column_config={
                "Portfolio": st.column_config.SelectboxColumn(
                    "Portfolio",
                    options=get_portfolios_for_channel(brand, ds.account.channel_code) or ["Other"],
                    required=True,
                )
            },
            use_container_width=True,
            key=f"unm_edit_{ds.account.channel_code}",
        )
        if st.button(
            f"Save {ds.account.channel_code} New FSNs & Recalculate Excel",
            key=f"save_unm_{ds.account.channel_code}",
        ):
            _apply_fsn_update_and_rebuild(
                brand,
                fsn_df,
                edited_unm,
                target_accounts,
                start_date,
                end_date,
                report_mode=st.session_state.get("last_report_mode", report_mode),
            )
            st.rerun()

    sub_labels = ["Portfolio (PLA)", "Intent (`_b_`/`_c_`/`_g_`)", "Placement (PLA)"]
    has_gender = brand.strip().lower() == "engage" and "Gender" in ds.pla_fsn_df.columns
    if has_gender:
        sub_labels.append("Gender (PLA)")
    has_kw = ds.pla_kw_df is not None and not ds.pla_kw_df.empty
    if has_kw:
        sub_labels.append("Top 5 Keywords (PLA)")
    sub_labels.append("PCA Only")

    sub_tabs = st.tabs(sub_labels)
    with sub_tabs[0]:
        st.dataframe(
            _enrich_preview_df(ds.pla_fsn_df, ["Portfolio"]),
            column_config=_METRIC_COL_CONFIG,
            use_container_width=True,
            hide_index=True,
        )
    with sub_tabs[1]:
        st.dataframe(
            _enrich_preview_df(ds.pla_fsn_df, ["Intent"]),
            column_config=_METRIC_COL_CONFIG,
            use_container_width=True,
            hide_index=True,
        )
    with sub_tabs[2]:
        st.dataframe(
            _enrich_preview_df(ds.pla_place_df, ["Placement"]),
            column_config=_METRIC_COL_CONFIG,
            use_container_width=True,
            hide_index=True,
        )
    next_idx = 3
    if has_gender:
        with sub_tabs[next_idx]:
            st.dataframe(
                _enrich_preview_df(ds.pla_fsn_df, ["Portfolio", "Gender"]),
                column_config=_METRIC_COL_CONFIG,
                use_container_width=True,
                hide_index=True,
            )
        next_idx += 1
    if has_kw:
        with sub_tabs[next_idx]:
            kw_top5 = (
                ds.pla_kw_df[ds.pla_kw_df["Intent"].isin(["Brand", "Comp", "Generic"])]
                .groupby(["Portfolio", "Intent", "KW"], as_index=False)[
                    ["Spends", "Impressions", "Clicks", "Orders", "Revenue"]
                ]
                .sum()
                .sort_values(["Portfolio", "Intent", "Spends"], ascending=[True, True, False])
                .groupby(["Portfolio", "Intent"], as_index=False)
                .head(5)
                .reset_index(drop=True)
            )
            st.dataframe(
                kw_top5,
                column_config=_METRIC_COL_CONFIG,
                use_container_width=True,
                hide_index=True,
            )
        next_idx += 1
    with sub_tabs[next_idx]:
        if ds.pca_daily_df.empty:
            st.info("No PCA spend recorded for this channel in the selected window.")
        else:
            st.dataframe(
                _enrich_preview_df(ds.pca_daily_df, ["Portfolio"]),
                column_config=_METRIC_COL_CONFIG,
                use_container_width=True,
                hide_index=True,
            )


# ==============================================================================
# Initialize CSS & Sidebar Controls
# ==============================================================================
_inject_studio_css()
sess_ok, sess_label = _session_health()

with st.sidebar:
    st.markdown(
        """
        <div class="sidebar-brand">
            <div class="sidebar-logo">FP</div>
            <div>
                <div class="sidebar-title">FlipPulse Studio</div>
                <div class="sidebar-sub">ITC · Flipkart Ads Desk</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="sec-label">1. Brand & Channel</div>', unsafe_allow_html=True)
    brands = get_brands()
    selected_brand = st.pills("Brand", brands, default=brands[0], label_visibility="collapsed")
    if not selected_brand:
        selected_brand = brands[0]

    brand_accounts = get_accounts_for_brand(selected_brand)
    avail_channels = [a.channel_label for a in brand_accounts]
    channel_options = []
    if "National" in avail_channels and "Minutes" in avail_channels:
        channel_options.append("Both (FKN + FKQ)")
    for ch in avail_channels:
        code = next(a.channel_code for a in brand_accounts if a.channel_label == ch)
        channel_options.append(f"{ch} ({code})")

    selected_channel_opt = st.selectbox("Channel / Report For", channel_options, index=0)
    if selected_channel_opt.startswith("Both"):
        target_accounts = [
            get_account(selected_brand, "National"),
            get_account(selected_brand, "Minutes"),
        ]
    else:
        ch_label = selected_channel_opt.split(" (")[0]
        target_accounts = [get_account(selected_brand, ch_label)]

    st.markdown('<div class="sec-label">2. Mode / Report Format</div>', unsafe_allow_html=True)
    report_kind = st.segmented_control(
        "Report Format",
        ["Weekly", "Monthly", "Iris"],
        default="Weekly",
        label_visibility="collapsed",
    )
    if not report_kind:
        report_kind = "Weekly"
    is_iris = report_kind == "Iris"
    is_weekly = report_kind == "Weekly"
    report_mode = report_kind

    st.markdown('<div class="sec-label">3. Date Window</div>', unsafe_allow_html=True)
    today = date.today()
    iris_granularity = "WEEK"
    if is_iris:
        preset = st.selectbox(
            "IRIS Date Option",
            [
                "Last 4 Weeks",
                "Last 8 Weeks",
                "Last 12 Weeks",
                "Last 24 Weeks",
                "Last 7 Days",
                "Last 30 Days",
                "MTD (1st - Latest)",
                "Custom Range",
            ],
            index=0,
        )
        gran_lbl = st.segmented_control(
            "IRIS Granularity",
            ["Weekly", "Daily", "Monthly"],
            default="Daily" if preset in ("Last 7 Days", "Last 30 Days", "MTD (1st - Latest)") else "Weekly",
        )
        iris_granularity = {"Daily": "DAY", "Weekly": "WEEK", "Monthly": "MONTH"}.get(gran_lbl or "Weekly", "WEEK")
        def_start, def_end = _iris_quick_dates(preset, today)
    else:
        preset = st.selectbox(
            "Quick Range",
            [
                "Week 1 (1st - 7th)",
                "Week 2 (8th - 14th)",
                "Week 3 (15th - 21st)",
                "Week 4 (22nd - End)",
                "MTD (1st - Yesterday)",
                "Last 7 Days",
                "Full Current Month",
                "Last Month (Full)",
                "Custom",
            ],
            index=0,
        )
        def_start, def_end = _quick_dates(preset, today)
    col_d1, col_d2 = st.columns(2)
    with col_d1:
        start_date = st.date_input("Start Date", value=def_start)
    with col_d2:
        end_date = st.date_input("End Date", value=def_end if def_end >= def_start else def_start)

    st.divider()
    st.markdown('<div class="sec-label">4. Flipkart Login Session</div>', unsafe_allow_html=True)
    st.markdown(
        f"""
        <div class="session-box">
            {'🟢' if sess_ok else '🟡'} {html.escape(sess_label)}
            <div class="session-hint">Keeps your Flipkart Ads cookie saved locally so reports download automatically.</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    headless_mode = st.toggle(
        "Background Mode (Headless)",
        value=False,
        help="ON runs Chrome silently in the background. OFF opens a visible window so you can watch the download steps.",
    )
    c_b1, c_b2 = st.columns(2)
    with c_b1:
        if st.button(
            "Sync Login",
            use_container_width=True,
            help="Copy the active Flipkart Ads session from Campaign Monitor so you don't need to sign in again.",
        ):
            ok = sync_chromium_profile_from_monitor(force=True)
            st.success("Synced." if ok else "Profile missing.")
    with c_b2:
        if st.button(
            "Open Browser",
            use_container_width=True,
            help="Launch Chrome so you can sign into Flipkart Ads manually if your session expires.",
        ):
            open_browser_for_login()
            st.info("Session saved.")

if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    st.stop()

month_tag = end_date.strftime("%Y-%m")
fsn_df = load_fsn_mapping(selected_brand)
fsn_lookup = {
    str(r["FSN ID"]).strip().upper(): str(r["Portfolio"]).strip()
    for _, r in fsn_df.iterrows()
    if str(r["FSN ID"]).strip() and str(r["Portfolio"]).strip()
}

# ==============================================================================
# Hero Header
# ==============================================================================
ch_summary = " + ".join(f"{a.channel_label} ({a.channel_code})" for a in target_accounts)
sess_pill_cls = "h-pill-ok" if sess_ok else "h-pill-warn"
kicker_txt = (
    "FLIPPULSE STUDIO · FLIPKART IRIS SOV & COMPETITOR INTELLIGENCE"
    if is_iris
    else "FLIPPULSE STUDIO · FLIPKART ADS OTHER REPORTS"
)
heading_txt = (
    f"{selected_brand} — Iris Keyword SOV & Competitor Desk"
    if is_iris
    else f"{selected_brand} — {report_mode} Performance Desk"
)
st.markdown(
    f"""
    <div class="hero-card">
        <div>
            <div class="hero-kicker">{kicker_txt}</div>
            <h1 class="hero-heading">{html.escape(heading_txt)}</h1>
            <div class="hero-meta">{html.escape(ch_summary)} · {start_date.strftime('%d %b %Y')} → {end_date.strftime('%d %b %Y')}</div>
        </div>
        <div class="hero-pills">
            <div class="h-pill">{html.escape(report_mode)} Mode</div>
            <div class="h-pill">{len(fsn_df)} FSNs Mapped</div>
            <div class="h-pill {sess_pill_cls}">{html.escape(sess_label)}</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

if is_iris:
    render_iris_workspace(
        selected_brand=selected_brand,
        target_accounts=target_accounts,
        start_date=start_date,
        end_date=end_date,
        iris_granularity=iris_granularity,
        headless_mode=headless_mode,
    )
    st.stop()

tab_run, tab_fsn, tab_plan, tab_cache = st.tabs(
    ["Run & Export", "FSN Master", "Plan Targets", "Cached Rebuilds & Library"]
)

# ==============================================================================
# Tab 1: Run Agent & Export
# ==============================================================================
with tab_run:
    acc_cols = st.columns(len(target_accounts))
    for col, acc in zip(acc_cols, target_accounts):
        badge_cls = "acc-badge-fkq" if acc.channel_code == "FKQ" else "acc-badge"
        scope_txt = "PLA (FSN + Daily + Placement + Top 5 KW) · PCA (Daily Total)" if not is_weekly else "PLA (FSN + Daily + Placement) · PCA (Daily Total)"
        with col:
            st.markdown(
                f"""
                <div class="acc-card">
                    <div class="acc-top">
                        <span class="acc-name">{html.escape(acc.channel_label)} — {html.escape(acc.account_name)}</span>
                        <span class="{badge_cls}">{html.escape(acc.channel_code)}</span>
                    </div>
                    <div class="acc-detail">
                        Account ID: <span class="acc-code">{html.escape(acc.account_id)}</span> ·
                        Report For: <span class="acc-code">{html.escape(acc.report_for)}</span><br/>
                        Scope: {html.escape(scope_txt)}
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.write("")
    if (end_date - start_date).days > 30:
        st.warning("Flipkart Ads Other Reports supports up to 31 days per download.")

    act_c1, act_c2 = st.columns([2, 1])
    with act_c1:
        run_clicked = st.button(
            f"Run {selected_brand} {report_mode} Agent & Build Excel",
            type="primary",
            use_container_width=True,
        )
    with act_c2:
        last_path_str = st.session_state.get("last_export_path")
        if last_path_str and Path(last_path_str).exists():
            p_out = Path(last_path_str)
            st.download_button(
                label=f"Download {p_out.name}",
                data=p_out.read_bytes(),
                file_name=p_out.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        else:
            st.download_button(
                label=f"Download {selected_brand} FSN Template (.xlsx)",
                data=build_fsn_template_excel(selected_brand),
                file_name=f"ITC_{selected_brand}_FSN_Master_Template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"dl_tpl_top_{selected_brand}",
            )

    if run_clicked:
        with st.status(f"Running FlipPulse Studio ({selected_brand} · {report_mode})...", expanded=True) as status:
            log_box = st.empty()
            logs: list[str] = []

            def _log(msg: str) -> None:
                logs.append(msg)
                log_box.code("\n".join(logs[-12:]))

            try:
                eff_today = date.today()
                if start_date > eff_today:
                    raise ValueError(f"Start Date ({start_date.isoformat()}) cannot be in the future.")
                eff_end = min(end_date, eff_today)
                if eff_end < end_date:
                    _log(f"Flipkart Ads disables future dates — downloading through {eff_end.isoformat()} instead of {end_date.isoformat()}.")
                raw_dirs: dict[str, str] = {}
                for acc in target_accounts:
                    dl_res = download_account_reports(
                        acc,
                        start_date,
                        eff_end,
                        include_keywords=not is_weekly,
                        headless=headless_mode,
                        progress_cb=_log,
                    )
                    raw_dirs[acc.channel_code] = str(dl_res.output_dir)

                _log(f"Building formulated {report_mode} workbook...")
                st.session_state["last_raw_dirs"] = raw_dirs
                _, out_path = _rebuild_from_dirs(
                    selected_brand,
                    target_accounts,
                    start_date,
                    eff_end,
                    {k: Path(v) for k, v in raw_dirs.items()},
                    report_mode=report_mode,
                )
                _log(f"Ready: {out_path.name}")
                status.update(label=f"Completed: {out_path.name}", state="complete", expanded=False)
                st.rerun()
            except Exception as exc:
                status.update(label="Run failed", state="error", expanded=True)
                st.error(f"Agent run failed: {exc}")

    with st.expander(f"Quick FSN Master Update · {selected_brand} ({len(fsn_df)} FSNs saved locally)", expanded=False):
        st.download_button(
            label=f"Download Ready-Made {selected_brand} FSN Template (.xlsx)",
            data=build_fsn_template_excel(selected_brand),
            file_name=f"ITC_{selected_brand}_FSN_Master_Template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_tpl_inline_{selected_brand}",
        )
        c_up1, c_up2 = st.columns([2, 1])
        with c_up1:
            inline_fsn_file = st.file_uploader(
                "Upload Updated FSN Excel / CSV (saves locally & recalculates)",
                type=["csv", "xlsx", "xls"],
                key=f"inline_fsn_up_{selected_brand}",
            )
            if inline_fsn_file is not None and st.button("Save Uploaded FSNs & Update Report", key=f"apply_inline_{selected_brand}"):
                try:
                    imp_df = parse_uploaded_fsn_mapping(inline_fsn_file.name, inline_fsn_file.getvalue())
                    saved_p = _apply_fsn_update_and_rebuild(
                        selected_brand, fsn_df, imp_df, target_accounts, start_date, end_date, report_mode=report_mode
                    )
                    st.success(f"Merged {len(imp_df)} FSN rows into `{saved_p.name}`.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"FSN import failed: {exc}")
        with c_up2:
            new_fsn_id = st.text_input("Quick Add FSN ID", key=f"q_fsn_{selected_brand}").strip().upper()
            new_prod = st.text_input("Product Name (optional)", key=f"q_prod_{selected_brand}").strip()
            port_choices = BRAND_PORTFOLIOS.get(selected_brand, []) or ["Other"]
            new_port = st.selectbox("Portfolio", port_choices, key=f"q_port_{selected_brand}")
            if st.button("Add Single FSN", key=f"add_one_{selected_brand}") and new_fsn_id:
                row_df = pd.DataFrame([{"FSN ID": new_fsn_id, "Product Name": new_prod, "Portfolio": new_port}])
                _apply_fsn_update_and_rebuild(
                    selected_brand, fsn_df, row_df, target_accounts, start_date, end_date, report_mode=report_mode
                )
                st.success(f"Saved {new_fsn_id} → {new_port} locally.")
                st.rerun()

    last_datasets: list[ChannelDataset] = st.session_state.get("last_datasets", [])
    if last_datasets:
        ch_preview_tabs = st.tabs([f"{ds.account.channel_label} ({ds.account.channel_code})" for ds in last_datasets])
        for ptab, ds in zip(ch_preview_tabs, last_datasets):
            with ptab:
                _render_channel_preview(
                    ds, selected_brand, fsn_df, target_accounts, start_date, end_date, report_mode
                )

# ==============================================================================
# Tab 2: FSN Master
# ==============================================================================
with tab_fsn:
    st.subheader(f"{selected_brand} — FSN → Portfolio Master")
    st.caption(
        "Download the ready-made Excel template (with Portfolio dropdown validation), add new FSNs, "
        "and upload it back to save locally and recalculate."
    )
    c_f1, c_f2 = st.columns([1, 2])
    with c_f1:
        st.download_button(
            label=f"Download {selected_brand} FSN Template (.xlsx)",
            data=build_fsn_template_excel(selected_brand),
            file_name=f"ITC_{selected_brand}_FSN_Master_Template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_tpl_tab_{selected_brand}",
            use_container_width=True,
        )
    with c_f2:
        uploaded_fsn = st.file_uploader(
            "Upload Updated FSN Excel or CSV",
            type=["csv", "xlsx", "xls"],
            key=f"fsn_upload_{selected_brand}",
            label_visibility="collapsed",
        )
    if uploaded_fsn is not None and st.button("Apply Uploaded FSN File", type="primary", key=f"apply_tab_fsn_{selected_brand}"):
        try:
            imp_df = parse_uploaded_fsn_mapping(uploaded_fsn.name, uploaded_fsn.getvalue())
            saved_p = _apply_fsn_update_and_rebuild(
                selected_brand, fsn_df, imp_df, target_accounts, start_date, end_date, report_mode=report_mode
            )
            st.success(f"Imported {len(imp_df)} FSN mappings into `{saved_p.name}`.")
            st.rerun()
        except Exception as exc:
            st.error(f"Import failed: {exc}")

    edited_fsn = st.data_editor(
        fsn_df,
        num_rows="dynamic",
        use_container_width=True,
        key=f"fsn_editor_{selected_brand}",
        column_config={
            "Portfolio": st.column_config.SelectboxColumn(
                "Portfolio",
                options=BRAND_PORTFOLIOS.get(selected_brand, []) or ["Other"],
                required=True,
            )
        },
    )
    if st.button("Save FSN Master Changes", key=f"save_fsn_{selected_brand}"):
        save_fsn_mapping(selected_brand, edited_fsn)
        st.success(f"Saved {len(edited_fsn)} rows to `{selected_brand}` FSN Master.")
        st.rerun()

# ==============================================================================
# Tab 3: Monthly Plan Targets
# ==============================================================================
with tab_plan:
    st.subheader(f"{selected_brand} — Monthly Plan Targets ({month_tag})")
    plan_acc = st.selectbox(
        "Channel Plan to Edit",
        target_accounts,
        format_func=lambda a: f"{a.channel_label} ({a.channel_code})",
    )
    cur_plan = load_plan_targets(plan_acc.brand, plan_acc.channel_code, month_tag)
    c_p1, c_p2 = st.columns(2)
    with c_p1:
        tot_spend_t = st.number_input(
            "Monthly Overall Spend Target (INR)",
            min_value=0.0,
            value=float(cur_plan.get("monthly_spend_target") or 0.0),
            step=10000.0,
        )
    with c_p2:
        tot_rev_t = st.number_input(
            "Monthly Overall Revenue Target (INR)",
            min_value=0.0,
            value=float(cur_plan.get("monthly_revenue_target") or 0.0),
            step=10000.0,
        )

    port_list = get_portfolios_for_channel(plan_acc.brand, plan_acc.channel_code) or ["Other"]
    port_rows = []
    for p in port_list:
        vals = (cur_plan.get("portfolios") or {}).get(p, {})
        port_rows.append({
            "Portfolio": p,
            "Spends": float(vals.get("Spends") or 0.0),
            "Impressions": float(vals.get("Impressions") or 0.0),
            "Clicks": float(vals.get("Clicks") or 0.0),
            "Orders": float(vals.get("Orders") or 0.0),
            "Revenue": float(vals.get("Revenue") or 0.0),
        })
    edited_plan_df = st.data_editor(
        pd.DataFrame(port_rows),
        use_container_width=True,
        hide_index=True,
        key=f"plan_ed_{plan_acc.account_id}_{month_tag}",
    )
    if st.button("Save Monthly Plan Targets", type="primary", key=f"save_plan_{plan_acc.account_id}"):
        new_plan = {
            "monthly_spend_target": tot_spend_t,
            "monthly_revenue_target": tot_rev_t,
            "portfolios": {
                str(r["Portfolio"]): {
                    "Spends": float(r["Spends"] or 0.0),
                    "Impressions": float(r["Impressions"] or 0.0),
                    "Clicks": float(r["Clicks"] or 0.0),
                    "Orders": float(r["Orders"] or 0.0),
                    "Revenue": float(r["Revenue"] or 0.0),
                }
                for _, r in edited_plan_df.iterrows()
            },
            "daily_planned_spend": cur_plan.get("daily_planned_spend", {}),
        }
        save_plan_targets(plan_acc.brand, plan_acc.channel_code, month_tag, new_plan)
        st.success(f"Saved Plan Targets for {plan_acc.brand} {plan_acc.channel_code} ({month_tag}).")

# ==============================================================================
# Tab 4: Cached CSV Rebuilds & Recent Exports Library
# ==============================================================================
with tab_cache:
    col_rc1, col_rc2 = st.columns([1.15, 1])
    with col_rc1:
        st.subheader("Rebuild from Cached Raw CSVs")
        cached_dirs = (
            sorted([d for d in RAW_DOWNLOADS_DIR.iterdir() if d.is_dir()], reverse=True)
            if RAW_DOWNLOADS_DIR.exists()
            else []
        )
        if not cached_dirs:
            st.info("No cached raw downloads yet. Run the agent first to cache Flipkart CSVs.")
        else:
            chosen = st.selectbox("Select Cached Raw Folder", cached_dirs, format_func=lambda p: p.name)
            has_kw_csv = (chosen / "pla_keyword.csv").exists()
            cache_mode = st.segmented_control(
                "Rebuild Format",
                ["Weekly", "Monthly"],
                default="Monthly" if has_kw_csv else "Weekly",
                key="cache_mode_radio",
            )
            if not cache_mode:
                cache_mode = "Monthly" if has_kw_csv else "Weekly"
            if st.button("Rebuild Excel from Cache", type="primary", use_container_width=True):
                parts = chosen.name.split("_")
                if len(parts) >= 4:
                    b_name = parts[0].capitalize()
                    ch_code = parts[1].upper()
                    sd = date.fromisoformat(parts[2])
                    ed = date.fromisoformat(parts[3])
                    acc = next(a for a in get_accounts_for_brand(b_name) if a.channel_code == ch_code)
                    b_fsn_df = load_fsn_mapping(b_name)
                    ch_fsn_df = resolve_fsn_df_for_channel(b_fsn_df, b_name, ch_code)
                    b_lookup = {
                        str(r["FSN ID"]).strip().upper(): str(r["Portfolio"]).strip()
                        for _, r in ch_fsn_df.iterrows()
                        if str(r["FSN ID"]).strip()
                    }
                    ds = _process_raw_dir(
                        acc,
                        sd,
                        ed,
                        chosen,
                        b_lookup,
                        load_plan_targets(b_name, ch_code, ed.strftime("%Y-%m")),
                        include_keywords=(cache_mode == "Monthly"),
                    )
                    out_p = build_report_workbook(b_name, [ds], b_fsn_df, report_type_label=cache_mode)
                    st.session_state["last_datasets"] = [ds]
                    st.session_state["last_export_path"] = str(out_p)
                    st.success(f"Rebuilt `{out_p.name}`!")
                    st.download_button(
                        label=f"Download {out_p.name}",
                        data=out_p.read_bytes(),
                        file_name=out_p.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

    with col_rc2:
        st.subheader("Recent Exported Workbooks")
        exports = (
            sorted(EXPORTS_DIR.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)[:12]
            if EXPORTS_DIR.exists()
            else []
        )
        if not exports:
            st.info("Generated workbooks will appear here.")
        else:
            for idx_e, xp in enumerate(exports):
                ts = datetime.fromtimestamp(xp.stat().st_mtime, tz=IST).strftime("%d %b, %I:%M %p")
                kb = xp.stat().st_size / 1024
                ec1, ec2 = st.columns([2.2, 1])
                with ec1:
                    st.markdown(f"**{xp.name}**  \n`{ts}` · `{kb:,.0f} KB`")
                with ec2:
                    st.download_button(
                        "Download",
                        data=xp.read_bytes(),
                        file_name=xp.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"lib_dl_{idx_e}",
                        use_container_width=True,
                    )
