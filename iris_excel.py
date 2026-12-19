

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import EXPORTS_DIR, ensure_directories
from iris_downloader import IrisSnapshot

_THIN = Side(border_style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _palette(brand: str) -> tuple[PatternFill, PatternFill, PatternFill, Font, Font]:
    if str(brand).strip().lower() == "engage":
        hdr = PatternFill(start_color="782170", end_color="782170", fill_type="solid")
        banner = PatternFill(start_color="A02B93", end_color="A02B93", fill_type="solid")
        sub = PatternFill(start_color="F9EEF8", end_color="F9EEF8", fill_type="solid")
        hdr_font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
        title_font = Font(name="Aptos Narrow", size=12, bold=True, color="FFFFFF")
    else:
        hdr = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
        banner = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
        sub = PatternFill(start_color="EDF2F8", end_color="EDF2F8", fill_type="solid")
        hdr_font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
        title_font = Font(name="Aptos Narrow", size=12, bold=True, color="002060")
    return hdr, banner, sub, hdr_font, title_font


def _write_styled_table(
    ws,
    start_row: int,
    start_col: int,
    headers: list[str],
    rows: list[list[Any]],
    hdr_fill: PatternFill,
    alt_fill: PatternFill,
    hdr_font: Font,
    pct_cols: set[int] = (),
    int_cols: set[int] = (),
    dec_cols: set[int] = (),
) -> int:
    body_font = Font(name="Aptos Narrow", size=10, color="000000")
    for idx, h in enumerate(headers):
        c = ws.cell(row=start_row, column=start_col + idx, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = _BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[start_row].height = 24

    r_cur = start_row + 1
    for r_idx, row_vals in enumerate(rows):
        for c_off, val in enumerate(row_vals):
            cell = ws.cell(row=r_cur, column=start_col + c_off, value=val)
            cell.font = body_font
            cell.border = _BORDER
            if r_idx % 2 == 1:
                cell.fill = alt_fill
            if c_off in pct_cols:
                cell.number_format = "0.00%"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_off in int_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_off in dec_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r_cur].height = 19
        r_cur += 1
    return r_cur - 1


def build_iris_workbook(
    snap: IrisSnapshot,
    kw_df: pd.DataFrame,
    comp_df: pd.DataFrame,
    kpis: dict[str, Any],
) -> Path:
    """Create a multi-sheet IRIS SOV, Competitor Share & Keyword CVR workbook with charts."""
    ensure_directories()
    wb = Workbook()
    ws_exec = wb.active
    ws_exec.title = "Executive Summary"

    hdr_fill, banner_fill, alt_fill, hdr_font, title_font = _palette(snap.brand)

    # Banner
    title_txt = (
        f"{snap.brand} — Flipkart IRIS SOV & Competitor Intelligence "
        f"({snap.channel_scope} | {snap.start_date} to {snap.end_date} | {snap.granularity})"
    )
    ws_exec.cell(row=1, column=1, value=title_txt)
    for c_i in range(1, 8):
        c = ws_exec.cell(row=1, column=c_i)
        c.fill = banner_fill
        c.font = title_font
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws_exec.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
    ws_exec.row_dimensions[1].height = 26

    # KPI Summary
    kpi_rows = [
        ["Keywords Analyzed", kpis.get("keywords_analyzed", 0)],
        ["IRIS Matched Keywords", kpis.get("iris_matched_keywords", 0)],
        ["Total Tracked Search Volume", kpis.get("total_search_volume", 0)],
        ["Weighted Organic SOV %", kpis.get("weighted_organic_sov_pct", 0.0) / 100.0],
        ["Weighted Ads SOV %", kpis.get("weighted_ads_sov_pct", 0.0) / 100.0],
        ["Blended My Keyword CVR %", kpis.get("blended_my_cvr_pct", 0.0) / 100.0],
        ["#1 Threat Competitor", kpis.get("top_threat_competitor", "-")],
        ["Scale High-CVR Opportunities", kpis.get("scale_opportunities", 0)],
        ["Brand Defense Alerts", kpis.get("defend_brand_alerts", 0)],
        ["Low-CVR / Audit Keywords", kpis.get("audit_low_cvr", 0)],
    ]
    _write_styled_table(
        ws_exec, 3, 1, ["Metric", "Value"], kpi_rows, hdr_fill, alt_fill, hdr_font,
    )
    for r_idx in (6, 7, 8):
        ws_exec.cell(r_idx + 1, 2).number_format = "0.00%"
    for r_idx in (3, 4, 5, 10, 11, 12):
        ws_exec.cell(r_idx + 1, 2).number_format = "#,##0"

    # Top 12 Keywords SOV table on Executive Summary for embedded stacked bar chart
    if not kw_df.empty:
        top12 = kw_df[kw_df["Has IRIS Data"]].head(12)
        chart_rows = [
            [
                r["Keyword"],
                float(r["Organic SOV %"]) / 100.0,
                float(r["Ads SOV %"]) / 100.0,
                float(r["Comp Ads SOV %"]) / 100.0,
                float(r["My CVR %"]) / 100.0,
                int(r["Volume"]),
            ]
            for _, r in top12.iterrows()
        ]
        last_c_row = _write_styled_table(
            ws_exec,
            15,
            1,
            ["Keyword", "My Organic SOV %", "My Ads SOV %", "Competitor Ads Share %", "My CVR %", "Volume"],
            chart_rows,
            hdr_fill,
            alt_fill,
            hdr_font,
            pct_cols={1, 2, 3, 4},
            int_cols={5},
        )
        if last_c_row >= 16:
            chart = BarChart()
            chart.type = "bar"
            chart.grouping = "stacked"
            chart.overlap = 100
            chart.title = f"{snap.brand} vs Competitors — Ads SOV Share (Top Search Keywords)"
            chart.style = 10
            data_ref = Reference(ws_exec, min_col=3, min_row=15, max_col=4, max_row=last_c_row)
            cats_ref = Reference(ws_exec, min_col=1, min_row=16, max_row=last_c_row)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.width = 20
            chart.height = 12
            ws_exec.add_chart(chart, "H3")

    for col_i, w in enumerate((34, 18, 16, 22, 14, 14, 24), start=1):
        ws_exec.column_dimensions[get_column_letter(col_i)].width = w

    # Sheet 2: Keyword SOV & CVR Matrix
    ws_kw = wb.create_sheet(title="Keyword SOV & CVR")
    kw_headers = [
        "Keyword", "Intent", "Portfolio", "Source", "Volume",
        "Organic SOV %", "Ads SOV %", "Comp Organic SOV %", "Comp Ads SOV %",
        "IRIS Ads CTR %", "IRIS Ads CPC",
        "My PLA Spend", "My Clicks", "My Orders", "My Revenue", "My CVR %", "My ROAS",
        "Top Organic Brand", "Top Ad Brand", "Top Clicked Ad Brand",
        "Top Ranked Organic Product", "Top Ranked PLA Product", "Action Recommendation",
    ]
    kw_rows = []
    if not kw_df.empty:
        for _, r in kw_df.iterrows():
            kw_rows.append([
                r["Keyword"], r["Intent"], r["Portfolio"], r["Source"], int(r["Volume"]),
                float(r["Organic SOV %"]) / 100.0,
                float(r["Ads SOV %"]) / 100.0,
                float(r["Comp Organic SOV %"]) / 100.0,
                float(r["Comp Ads SOV %"]) / 100.0,
                float(r["IRIS Ads CTR %"]) / 100.0,
                float(r["IRIS Ads CPC"]),
                float(r["My PLA Spend"]),
                int(r["My Clicks"]),
                int(r["My Orders"]),
                float(r["My Revenue"]),
                float(r["My CVR %"]) / 100.0,
                float(r["My ROAS"]),
                r["Top Organic Brand"],
                r["Top Ad Brand"],
                r["Top Clicked Ad Brand"],
                r["Top Ranked Organic Product"],
                r["Top Ranked PLA Product"],
                r["Action Recommendation"],
            ])
    last_kw = _write_styled_table(
        ws_kw, 1, 1, kw_headers, kw_rows, hdr_fill, alt_fill, hdr_font,
        pct_cols={5, 6, 7, 8, 9, 15},
        int_cols={4, 12, 13},
        dec_cols={10, 11, 14, 16},
    )
    ws_kw.freeze_panes = "B2"
    ws_kw.auto_filter.ref = f"A1:W{max(last_kw, 2)}"
    for i, w in enumerate([26, 10, 14, 16, 12, 13, 12, 16, 14, 13, 12, 13, 10, 10, 13, 11, 10, 18, 18, 18, 34, 34, 36], start=1):
        ws_kw.column_dimensions[get_column_letter(i)].width = w

    # Sheet 3: Competitor Dominance
    ws_comp = wb.create_sheet(title="Competitor Dominance")
    comp_headers = [
        "Brand", "Top Organic Wins", "Top Ad Wins", "Top Clicked Ad Wins",
        "Total Winning Slots", "Volume Exposed", "Sample Dominated Keywords",
    ]
    comp_rows = []
    if not comp_df.empty:
        for _, r in comp_df.iterrows():
            comp_rows.append([
                r["Brand"], int(r["Top Organic Wins"]), int(r["Top Ad Wins"]),
                int(r["Top Clicked Ad Wins"]), int(r["Total Winning Slots"]),
                int(r["Volume Exposed"]), r["Sample Keywords"],
            ])
    last_comp = _write_styled_table(
        ws_comp, 1, 1, comp_headers, comp_rows, hdr_fill, alt_fill, hdr_font,
        int_cols={1, 2, 3, 4, 5},
    )
    if last_comp >= 2:
        c2 = BarChart()
        c2.type = "col"
        c2.grouping = "clustered"
        c2.title = f"{snap.brand} Category — Top Slot Wins by Brand"
        c2.add_data(Reference(ws_comp, min_col=2, min_row=1, max_col=4, max_row=min(last_comp, 13)), titles_from_data=True)
        c2.set_categories(Reference(ws_comp, min_col=1, min_row=2, max_row=min(last_comp, 13)))
        c2.width = 18
        c2.height = 11
        ws_comp.add_chart(c2, "I2")
    for i, w in enumerate([22, 16, 14, 18, 18, 16, 44], start=1):
        ws_comp.column_dimensions[get_column_letter(i)].width = w

    # Sheet 4: FSN Funnel (IRIS)
    ws_fsn = wb.create_sheet(title="FSN Funnel (IRIS)")
    fsn_headers = ["FSN ID", "Product Name", "PPV", "ATC", "ATC Rate", "CVR", "Gross Units", "Gross Revenue"]
    fsn_rows = [
        [
            r.get("fsn_id", ""), r.get("product_name", ""),
            int(r.get("ppv", 0)), int(r.get("atc", 0)),
            float(r.get("atc_rate", 0)) / 100.0 if float(r.get("atc_rate", 0)) > 1 else float(r.get("atc_rate", 0)),
            float(r.get("cvr", 0)) / 100.0 if float(r.get("cvr", 0)) > 1 else float(r.get("cvr", 0)),
            int(r.get("units", 0)), float(r.get("revenue", 0)),
        ]
        for r in snap.fsn_funnel
    ]
    _write_styled_table(
        ws_fsn, 1, 1, fsn_headers, fsn_rows, hdr_fill, alt_fill, hdr_font,
        int_cols={2, 3, 6}, dec_cols={4, 5, 7},
    )
    for i, w in enumerate([20, 44, 12, 12, 12, 12, 13, 15], start=1):
        ws_fsn.column_dimensions[get_column_letter(i)].width = w

    stamp = datetime.now().strftime("%H%M")
    out_name = f"ITC_{snap.brand}_Iris_SOV_{snap.channel_scope}_{snap.start_date}_{snap.end_date}_{stamp}.xlsx"
    out_path = EXPORTS_DIR / out_name
    wb.save(str(out_path))
    return out_path
