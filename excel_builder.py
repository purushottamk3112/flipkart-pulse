

from __future__ import annotations

import calendar
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import (
    EXPORTS_DIR,
    GENDERS,
    INTENTS,
    PLACEMENTS_FKN,
    PLACEMENTS_FKQ,
    AccountConfig,
    ensure_directories,
    get_portfolios_for_channel,
    resolve_fsn_portfolio_for_channel,
)
from mappings import map_gender_from_campaign

# Visual palette matching ITC / Fiama WOW Auto standard
_FONT_FAMILY = "Aptos Narrow"
_NAVY_FILL = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
_BANNER_FILL = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
_SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
_TITLE_FILL = PatternFill(start_color="EDF2F8", end_color="EDF2F8", fill_type="solid")
_ALT_FILL = PatternFill(start_color="F8FAFD", end_color="F8FAFD", fill_type="solid")

_HDR_FONT = Font(name=_FONT_FAMILY, size=11, bold=True, color="FFFFFF")
_BANNER_FONT = Font(name=_FONT_FAMILY, size=11, bold=True, color="002060")
_TITLE_FONT = Font(name=_FONT_FAMILY, size=11, bold=True, color="002060")
_BOLD_FONT = Font(name=_FONT_FAMILY, size=11, bold=True, color="000000")
_BODY_FONT = Font(name=_FONT_FAMILY, size=11, bold=False, color="000000")

_THIN_GRAY = Side(border_style="thin", color="BFBFBF")
_THIN_NAVY = Side(border_style="thin", color="002060")
_MED_NAVY = Side(border_style="medium", color="002060")

_CELL_BORDER = Border(left=_THIN_GRAY, right=_THIN_GRAY, top=_THIN_GRAY, bottom=_THIN_GRAY)
_SUBTOTAL_BORDER = Border(left=_THIN_GRAY, right=_THIN_GRAY, top=_THIN_NAVY, bottom=_THIN_NAVY)
_TOTAL_BORDER = Border(left=_THIN_GRAY, right=_THIN_GRAY, top=_MED_NAVY, bottom=_MED_NAVY)
_BANNER_BORDER = Border(left=_MED_NAVY, right=_MED_NAVY, top=_MED_NAVY, bottom=_MED_NAVY)

# Engage-only palette: #A02B93 for headings, #782170 for rest (headers/subtotals/totals/borders)
_ENGAGE_HEADING_FILL = PatternFill(start_color="A02B93", end_color="A02B93", fill_type="solid")
_ENGAGE_REST_FILL = PatternFill(start_color="782170", end_color="782170", fill_type="solid")
_ENGAGE_ALT_FILL = PatternFill(start_color="F9EEF8", end_color="F9EEF8", fill_type="solid")
_THIN_ENGAGE = Side(border_style="thin", color="782170")
_MED_ENGAGE = Side(border_style="medium", color="782170")
_ENGAGE_SUBTOTAL_BORDER = Border(left=_THIN_GRAY, right=_THIN_GRAY, top=_THIN_ENGAGE, bottom=_THIN_ENGAGE)
_ENGAGE_TOTAL_BORDER = Border(left=_THIN_GRAY, right=_THIN_GRAY, top=_MED_ENGAGE, bottom=_MED_ENGAGE)
_ENGAGE_BANNER_BORDER = Border(left=_MED_ENGAGE, right=_MED_ENGAGE, top=_MED_ENGAGE, bottom=_MED_ENGAGE)


@dataclass(frozen=True)
class _SheetPalette:
    dark_fill: PatternFill
    banner_fill: PatternFill
    subheader_fill: PatternFill
    title_fill: PatternFill
    alt_fill: PatternFill
    hdr_font: Font
    banner_font: Font
    title_font: Font
    subtotal_font: Font
    subtotal_border: Border
    total_border: Border
    banner_border: Border


_DEFAULT_PALETTE = _SheetPalette(
    dark_fill=_NAVY_FILL,
    banner_fill=_BANNER_FILL,
    subheader_fill=_SUBHEADER_FILL,
    title_fill=_TITLE_FILL,
    alt_fill=_ALT_FILL,
    hdr_font=_HDR_FONT,
    banner_font=_BANNER_FONT,
    title_font=_TITLE_FONT,
    subtotal_font=_BOLD_FONT,
    subtotal_border=_SUBTOTAL_BORDER,
    total_border=_TOTAL_BORDER,
    banner_border=_BANNER_BORDER,
)

_ENGAGE_PALETTE = _SheetPalette(
    dark_fill=_ENGAGE_REST_FILL,
    banner_fill=_ENGAGE_HEADING_FILL,
    subheader_fill=_ENGAGE_REST_FILL,
    title_fill=_ENGAGE_HEADING_FILL,
    alt_fill=_ENGAGE_ALT_FILL,
    hdr_font=_HDR_FONT,
    banner_font=_HDR_FONT,
    title_font=_HDR_FONT,
    subtotal_font=_HDR_FONT,
    subtotal_border=_ENGAGE_SUBTOTAL_BORDER,
    total_border=_ENGAGE_TOTAL_BORDER,
    banner_border=_ENGAGE_BANNER_BORDER,
)


def _get_palette(brand: str) -> _SheetPalette:
    """Return Engage purple theme (#A02B93 headings / #782170 rest) or default ITC navy theme."""
    if str(brand).strip().lower() == "engage":
        return _ENGAGE_PALETTE
    return _DEFAULT_PALETTE

_ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
_ALIGN_CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")

_FMT_INT = "#,##0"
_FMT_DEC = "#,##0.0"
_FMT_DEC2 = "#,##0.00"
_FMT_PCT = "0.0%"
_FMT_DATE = "dd-mmm-yy"

METRIC_HEADERS = [
    "Spends",
    "Impressions",
    "Clicks",
    "Orders",
    "Revenue",
    "CTR",
    "CVR",
    "ACOS",
    "ROAS",
    "CPC",
    "AOV",
    "CPO",
    "Spend %",
    "Sales %",
    "Orders %",
]


@dataclass
class ChannelDataset:
    account: AccountConfig
    start_date: date
    end_date: date
    pla_fsn_df: pd.DataFrame
    pla_daily_df: pd.DataFrame
    pla_place_df: pd.DataFrame
    pca_daily_df: pd.DataFrame
    plan_targets: dict[str, Any]
    unmapped_fsns: list[dict[str, str]]
    pca_place_df: pd.DataFrame | None = None  # Kept optional for caller compatibility
    pla_kw_df: pd.DataFrame | None = None


def _resolve_portfolios(dataset: ChannelDataset) -> list[str]:
    base = get_portfolios_for_channel(dataset.account.brand, dataset.account.channel_code)
    observed: set[str] = set()
    # Keep PCA strictly out of PLA portfolio lists (PCA has its own dedicated table only).
    dfs = [dataset.pla_fsn_df, dataset.pla_daily_df, dataset.pla_place_df]
    if dataset.pla_kw_df is not None:
        dfs.append(dataset.pla_kw_df)
    for df in dfs:
        if not df.empty and "Portfolio" in df.columns:
            for v in df["Portfolio"].dropna().tolist():
                sv = str(v).strip()
                if sv and sv.upper() != "PCA":
                    observed.add(sv)
    for p in sorted(observed):
        if p not in base:
            base.append(p)
    return base or ["Other"]


def _ordinal_day(d: int) -> str:
    if 11 <= (d % 100) <= 13:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(d % 10, "th")
    return f"{d}{suffix}"


def _style_range(
    ws,
    r1: int,
    c1: int,
    r2: int,
    c2: int,
    *,
    fill: PatternFill | None = None,
    font: Font | None = None,
    border: Border | None = None,
    alignment: Alignment | None = None,
) -> None:
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            if fill is not None:
                cell.fill = fill
            if font is not None:
                cell.font = font
            if border is not None:
                cell.border = border
            if alignment is not None:
                cell.alignment = alignment


def _merge_banner(
    ws,
    row: int,
    c1: int,
    c2: int,
    text: str,
    *,
    fill: PatternFill | None = None,
    font: Font | None = None,
    border: Border | None = None,
    height: float = 22,
    pal: _SheetPalette = _DEFAULT_PALETTE,
) -> None:
    ws.cell(row=row, column=c1, value=text)
    _style_range(
        ws, row, c1, row, c2,
        fill=fill or pal.banner_fill,
        font=font or pal.banner_font,
        border=border or pal.banner_border,
        alignment=_ALIGN_CENTER,
    )
    if c2 > c1:
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, height)


def _merge_label(
    ws,
    r1: int,
    c1: int,
    r2: int,
    c2: int,
    text: str,
    *,
    fill: PatternFill | None = None,
    font: Font = _BOLD_FONT,
    border: Border = _CELL_BORDER,
    alignment: Alignment = _ALIGN_CENTER,
) -> None:
    ws.cell(row=r1, column=c1, value=text)
    _style_range(ws, r1, c1, r2, c2, fill=fill, font=font, border=border, alignment=alignment)
    if r2 > r1 or c2 > c1:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)


def _write_table_header(
    ws,
    row: int,
    start_col: int,
    labels: list[str],
    *,
    pal: _SheetPalette = _DEFAULT_PALETTE,
) -> None:
    for offset, label in enumerate(labels):
        cell = ws.cell(row=row, column=start_col + offset, value=label)
        cell.fill = pal.dark_fill
        cell.font = pal.hdr_font
        cell.border = _CELL_BORDER
        cell.alignment = _ALIGN_CENTER_WRAP
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 24)


def _apply_metric_row_styles_and_formulas(
    ws,
    row: int,
    spend_col: int,
    pct_denom_row: int,
    *,
    is_total: bool = False,
    is_subtotal: bool = False,
    is_pct_achieved: bool = False,
    zebra: bool = False,
    pal: _SheetPalette = _DEFAULT_PALETTE,
) -> None:
    """
    Populate derived KPI formulas (CTR, CVR, ACOS, ROAS, CPC, AOV, CPO, Spend %, Sales %, Orders %)
    and apply clean cell alignment, borders, and formats to a 15-metric row starting at `spend_col`.
    """
    sp = get_column_letter(spend_col)
    im = get_column_letter(spend_col + 1)
    cl = get_column_letter(spend_col + 2)
    od = get_column_letter(spend_col + 3)
    rv = get_column_letter(spend_col + 4)

    if not is_pct_achieved:
        ws.cell(row=row, column=spend_col + 5, value=f"=IFERROR({cl}{row}/{im}{row},0)")
        ws.cell(row=row, column=spend_col + 6, value=f"=IFERROR({od}{row}/{cl}{row},0)")
        ws.cell(row=row, column=spend_col + 7, value=f"=IFERROR({sp}{row}/{rv}{row},0)")
        ws.cell(row=row, column=spend_col + 8, value=f"=IFERROR({rv}{row}/{sp}{row},0)")
        ws.cell(row=row, column=spend_col + 9, value=f"=IFERROR({sp}{row}/{cl}{row},0)")
        ws.cell(row=row, column=spend_col + 10, value=f"=IFERROR({rv}{row}/{od}{row},0)")
        ws.cell(row=row, column=spend_col + 11, value=f"=IFERROR({sp}{row}/{od}{row},0)")
        ws.cell(row=row, column=spend_col + 12, value=f"=IFERROR({sp}{row}/${sp}${pct_denom_row},0)")
        ws.cell(row=row, column=spend_col + 13, value=f"=IFERROR({rv}{row}/${rv}${pct_denom_row},0)")
        ws.cell(row=row, column=spend_col + 14, value=f"=IFERROR({od}{row}/${od}${pct_denom_row},0)")

    formats = [
        _FMT_INT, _FMT_INT, _FMT_INT, _FMT_INT, _FMT_INT,
        _FMT_PCT, _FMT_PCT, _FMT_PCT, _FMT_DEC, _FMT_DEC,
        _FMT_INT, _FMT_DEC, _FMT_PCT, _FMT_PCT, _FMT_PCT,
    ]
    for offset, num_fmt in enumerate(formats):
        cell = ws.cell(row=row, column=spend_col + offset)
        cell.number_format = _FMT_PCT if is_pct_achieved else num_fmt
        cell.alignment = _ALIGN_CENTER
        if is_total:
            cell.fill = pal.dark_fill
            cell.font = pal.hdr_font
            cell.border = pal.total_border
        elif is_subtotal or is_pct_achieved:
            cell.fill = pal.subheader_fill
            cell.font = pal.subtotal_font
            cell.border = pal.subtotal_border
        else:
            if zebra:
                cell.fill = pal.alt_fill
            cell.font = _BODY_FONT
            cell.border = _CELL_BORDER
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 19)


def _write_dump_sheet(
    wb: Workbook,
    title: str,
    headers: list[str],
    rows: list[list[Any]],
    date_cols: tuple[int, ...] = (),
    pal: _SheetPalette = _DEFAULT_PALETTE,
) -> int:
    """Create a cleanly formatted raw dump tab with borders and auto-fit column widths."""
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title=title)
    ws.append(headers)
    for c_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=c_idx)
        c.fill = pal.dark_fill
        c.font = pal.hdr_font
        c.border = _CELL_BORDER
        c.alignment = _ALIGN_CENTER_WRAP
    ws.row_dimensions[1].height = 24

    if not rows:
        ws.append([None] * len(headers))
        for c_idx in range(1, len(headers) + 1):
            ws.cell(row=2, column=c_idx).border = _CELL_BORDER
    else:
        for row_vals in rows:
            ws.append(row_vals)
            r_idx = ws.max_row
            ws.row_dimensions[r_idx].height = 19
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font = _BODY_FONT
                cell.border = _CELL_BORDER
                if c_idx in date_cols and cell.value is not None:
                    cell.number_format = _FMT_DATE
                    cell.alignment = _ALIGN_CENTER
                elif isinstance(cell.value, (int, float)):
                    cell.number_format = _FMT_DEC2 if isinstance(cell.value, float) else _FMT_INT
                    cell.alignment = _ALIGN_CENTER
                else:
                    cell.alignment = _ALIGN_LEFT

    for c_idx, h in enumerate(headers, start=1):
        max_len = len(str(h))
        for r_idx in range(2, min(ws.max_row + 1, 200)):
            val = ws.cell(row=r_idx, column=c_idx).value
            if val is not None and not (isinstance(val, str) and val.startswith("=")):
                max_len = max(max_len, min(len(str(val)), 48))
        ws.column_dimensions[get_column_letter(c_idx)].width = max(max_len + 4, 13)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(ws.max_row, 2)}"
    return max(ws.max_row, 2)


def _populate_channel_dumps(
    wb: Workbook,
    dataset: ChannelDataset,
    fsn_master_last_row: int,
    fsn_master_sheet: str = "FSN Master",
    pal: _SheetPalette = _DEFAULT_PALETTE,
) -> dict[str, tuple[str, int]]:
    """
    Write formatted raw dump tabs for one channel.
    Note: PCA data is kept strictly in {CH}_PCA_Daily for the PCA & Overall tables only.
    """
    ch = dataset.account.channel_code

    # 1. PLA FSN Dump (Formulated XLOOKUP via INDEX/MATCH + Intent & Gender formulas)
    pla_fsn_sh = f"{ch}_PLA_FSN"
    pla_fsn_headers = [
        "Campaign ID", "Campaign Name", "Ad Group ID", "AdGroup Name",
        "FSN ID", "Product Name", "Fallback Portfolio", "Portfolio", "Intent",
        "Spends", "Impressions", "Clicks", "Orders", "Revenue",
        "Direct Units", "Indirect Units", "Direct Revenue", "Indirect Revenue",
        "Gender",
    ]
    fsn_rows: list[list[Any]] = []
    for idx, r in enumerate(dataset.pla_fsn_df.to_dict("records"), start=2):
        fsn_lookup_formula = (
            f"=IFERROR(INDEX('{fsn_master_sheet}'!$C$2:$C${fsn_master_last_row},"
            f"MATCH(E{idx},'{fsn_master_sheet}'!$A$2:$A${fsn_master_last_row},0)),G{idx})"
        )
        intent_formula = (
            f'=IF(OR(ISNUMBER(SEARCH("_c_",B{idx})),RIGHT(TRIM(B{idx}),2)="_c"),"Comp",'
            f'IF(OR(ISNUMBER(SEARCH("_b_",B{idx})),RIGHT(TRIM(B{idx}),2)="_b"),"Brand",'
            f'IF(OR(ISNUMBER(SEARCH("_g_",B{idx})),RIGHT(TRIM(B{idx}),2)="_g"),"Generic","Other")))'
        )
        gender_formula = (
            f'=IF(OR(ISNUMBER(SEARCH("_wn-ux_",B{idx})),RIGHT(TRIM(B{idx}),6)="_wn-ux",'
            f'ISNUMBER(SEARCH("_wn_",B{idx})),RIGHT(TRIM(B{idx}),3)="_wn"),"Women",'
            f'IF(OR(ISNUMBER(SEARCH("_mn_",B{idx})),RIGHT(TRIM(B{idx}),3)="_mn"),"Men",'
            f'IF(OR(ISNUMBER(SEARCH("_ux_",B{idx})),RIGHT(TRIM(B{idx}),3)="_ux"),"Unisex","Other")))'
        )
        fsn_rows.append([
            r["Campaign ID"], r["Campaign Name"], r["Ad Group ID"], r["AdGroup Name"],
            r["FSN ID"], r["Product Name"], r["Portfolio"], fsn_lookup_formula, intent_formula,
            r["Spends"], r["Impressions"], r["Clicks"], r["Orders"], r["Revenue"],
            r["Direct Units"], r["Indirect Units"], r["Direct Revenue"], r["Indirect Revenue"],
            gender_formula,
        ])
    fsn_last = _write_dump_sheet(wb, pla_fsn_sh, pla_fsn_headers, fsn_rows, pal=pal)

    # 2. PLA Daily Dump
    pla_daily_sh = f"{ch}_PLA_Daily"
    daily_headers = [
        "Date", "Campaign ID", "Campaign Name", "Portfolio", "Intent",
        "Spends", "Impressions", "Clicks", "Orders", "Revenue", "Gender",
    ]
    pd_rows: list[list[Any]] = []
    for r in dataset.pla_daily_df.to_dict("records"):
        dt_val = pd.to_datetime(r["Date"], errors="coerce")
        dt_py = dt_val.date() if pd.notna(dt_val) else None
        gender_val = r.get("Gender") or map_gender_from_campaign(r.get("Campaign Name"))
        pd_rows.append([
            dt_py, r["Campaign ID"], r["Campaign Name"], r["Portfolio"], r["Intent"],
            r["Spends"], r["Impressions"], r["Clicks"], r["Orders"], r["Revenue"], gender_val,
        ])
    pd_last = _write_dump_sheet(wb, pla_daily_sh, daily_headers, pd_rows, date_cols=(1,), pal=pal)

    # 3. PLA Placement Dump
    pla_pl_sh = f"{ch}_PLA_Place"
    pl_headers = [
        "Campaign ID", "Campaign Name", "Raw Placement", "Placement",
        "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue",
    ]
    pl_rows: list[list[Any]] = [
        [
            r["Campaign ID"], r["Campaign Name"], r["Raw Placement"], r["Placement"],
            r["Portfolio"], r["Intent"],
            r["Spends"], r["Impressions"], r["Clicks"], r["Orders"], r["Revenue"],
        ]
        for r in dataset.pla_place_df.to_dict("records")
    ]
    pl_last = _write_dump_sheet(wb, pla_pl_sh, pl_headers, pl_rows, pal=pal)

    # 4. PCA Daily Dump (used strictly for PCA table + Overall Day on Day)
    pca_daily_sh = f"{ch}_PCA_Daily"
    pca_daily_headers = [
        "Date", "Campaign ID", "Campaign Name", "Portfolio", "Intent",
        "Spends", "Impressions", "Clicks", "Orders", "Revenue",
    ]
    pcd_rows: list[list[Any]] = []
    for r in dataset.pca_daily_df.to_dict("records"):
        dt_val = pd.to_datetime(r["Date"], errors="coerce")
        dt_py = dt_val.date() if pd.notna(dt_val) else None
        pcd_rows.append([
            dt_py, r["Campaign ID"], r["Campaign Name"], r["Portfolio"], r["Intent"],
            r["Spends"], r["Impressions"], r["Clicks"], r["Orders"], r["Revenue"],
        ])
    pcd_last = _write_dump_sheet(wb, pca_daily_sh, pca_daily_headers, pcd_rows, date_cols=(1,), pal=pal)

    dumps: dict[str, tuple[str, int]] = {
        "pla_fsn": (pla_fsn_sh, fsn_last),
        "pla_daily": (pla_daily_sh, pd_last),
        "pla_place": (pla_pl_sh, pl_last),
        "pca_daily": (pca_daily_sh, pcd_last),
    }

    # 5. PLA Keyword Dump (Monthly mode; PLA ONLY - never mix PCA)
    if dataset.pla_kw_df is not None:
        pla_kw_sh = f"{ch}_PLA_KW"
        kw_headers = [
            "Campaign ID", "Campaign Name", "AdGroup ID", "KW", "Match Type",
            "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue",
        ]
        kw_rows: list[list[Any]] = []
        for idx, r in enumerate(dataset.pla_kw_df.to_dict("records"), start=2):
            kw_val = str(r.get("KW") or "").strip()
            intent_formula = (
                f'=IF(OR(ISNUMBER(SEARCH("_c_",B{idx})),RIGHT(TRIM(B{idx}),2)="_c"),"Comp",'
                f'IF(OR(ISNUMBER(SEARCH("_b_",B{idx})),RIGHT(TRIM(B{idx}),2)="_b"),"Brand",'
                f'IF(OR(ISNUMBER(SEARCH("_g_",B{idx})),RIGHT(TRIM(B{idx}),2)="_g"),"Generic","Other")))'
            )
            kw_rows.append([
                r["Campaign ID"], r["Campaign Name"], r["AdGroup ID"], kw_val, r["Match Type"],
                r["Portfolio"], intent_formula,
                r["Spends"], r["Impressions"], r["Clicks"], r["Orders"], r["Revenue"],
            ])
        kw_last = _write_dump_sheet(wb, pla_kw_sh, kw_headers, kw_rows, pal=pal)
        dumps["pla_kw"] = (pla_kw_sh, kw_last)

    return dumps


def _write_gender_perf_block(
    ws,
    dataset: ChannelDataset,
    portfolios: list[str],
    start_col: int,
    fsn_sh: str,
    fsn_n: int,
    fsn_sum_cols: list[str],
    month_label: str,
    range_label: str,
    pal: _SheetPalette,
) -> None:
    """Write Overall + per-portfolio Gender Perf block for Engage (SUMIFS on PLA FSN Gender Col S)."""
    acc = dataset.account
    gender_col_letter = "S"

    port_genders_map: dict[str, set[str]] = {p: set() for p in portfolios}
    all_genders_seen: set[str] = set()
    if not dataset.pla_fsn_df.empty:
        for r in dataset.pla_fsn_df.to_dict("records"):
            port = str(r.get("Portfolio") or "").strip()
            g_val = str(r.get("Gender") or "").strip() or map_gender_from_campaign(r.get("Campaign Name"))
            all_genders_seen.add(g_val)
            if port in port_genders_map:
                port_genders_map[port].add(g_val)

    overall_genders = list(GENDERS) + (["Other"] if "Other" in all_genders_seen else [])

    # Overall Gender table on top
    r_gov = 3
    _merge_banner(
        ws, r_gov, start_col, start_col + 16,
        f"{acc.channel_label} {month_label} Performance Overall (Gender) {range_label}",
        fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal,
    )
    _write_table_header(ws, r_gov + 1, start_col, ["Portfolio", "Gender"] + METRIC_HEADERS, pal=pal)
    gov_first = r_gov + 2
    gov_tot = gov_first + len(overall_genders)
    for idx, gender in enumerate(overall_genders):
        rr = gov_first + idx
        c_g = ws.cell(row=rr, column=start_col + 1, value=gender)
        c_g.font = _BODY_FONT
        c_g.border = _CELL_BORDER
        c_g.alignment = _ALIGN_CENTER
        if idx % 2 == 1:
            c_g.fill = pal.alt_fill
        gen_ref = f"${get_column_letter(start_col + 1)}{rr}"
        for m_i, col_l in enumerate(fsn_sum_cols):
            ws.cell(
                row=rr, column=start_col + 2 + m_i,
                value=f"=SUMIFS('{fsn_sh}'!${col_l}$2:${col_l}${fsn_n},'{fsn_sh}'!${gender_col_letter}$2:${gender_col_letter}${fsn_n},{gen_ref})",
            )
        _apply_metric_row_styles_and_formulas(ws, rr, start_col + 2, gov_tot, zebra=(idx % 2 == 1), pal=pal)

    _merge_label(ws, gov_first, start_col, gov_tot - 1, start_col, "Overall")
    _merge_label(
        ws, gov_tot, start_col, gov_tot, start_col + 1,
        "Overall Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border,
    )
    for m_i in range(5):
        col_l = get_column_letter(start_col + 2 + m_i)
        ws.cell(row=gov_tot, column=start_col + 2 + m_i, value=f"=SUM({col_l}{gov_first}:{col_l}{gov_tot - 1})")
    _apply_metric_row_styles_and_formulas(ws, gov_tot, start_col + 2, gov_tot, is_total=True, pal=pal)

    # Per-Portfolio Gender table below Overall
    r_gen_port = gov_tot + 3
    _merge_banner(
        ws, r_gen_port, start_col, start_col + 16,
        f"{acc.channel_label} {month_label} Gender Perf {range_label}",
        fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal,
    )
    _write_table_header(ws, r_gen_port + 1, start_col, ["Portfolio", "Gender"] + METRIC_HEADERS, pal=pal)

    port_gender_lists: dict[str, list[str]] = {}
    for port in portfolios:
        seen = port_genders_map.get(port, set())
        ordered = [g for g in GENDERS if g in seen] + (["Other"] if "Other" in seen else [])
        port_gender_lists[port] = ordered or ["Men", "Women"]

    gen_first_data = r_gen_port + 2
    total_port_rows = sum(len(port_gender_lists[p]) + 1 for p in portfolios)
    gen_grand_row = gen_first_data + total_port_rows
    gen_total_rows: list[int] = []

    r_gen = gen_first_data
    for port in portfolios:
        g_list = port_gender_lists[port]
        port_start_r = r_gen
        port_tot_r = port_start_r + len(g_list)
        port_ref = f"${get_column_letter(start_col)}${port_start_r}"
        for g_idx, g_name in enumerate(g_list):
            c_g = ws.cell(row=r_gen, column=start_col + 1, value=g_name)
            c_g.font = _BODY_FONT
            c_g.border = _CELL_BORDER
            c_g.alignment = _ALIGN_CENTER
            if g_idx % 2 == 1:
                c_g.fill = pal.alt_fill
            gen_ref = f"${get_column_letter(start_col + 1)}{r_gen}"
            for m_i, col_l in enumerate(fsn_sum_cols):
                ws.cell(
                    row=r_gen, column=start_col + 2 + m_i,
                    value=(
                        f"=SUMIFS('{fsn_sh}'!${col_l}$2:${col_l}${fsn_n},"
                        f"'{fsn_sh}'!$H$2:$H${fsn_n},{port_ref},"
                        f"'{fsn_sh}'!${gender_col_letter}$2:${gender_col_letter}${fsn_n},{gen_ref})"
                    ),
                )
            _apply_metric_row_styles_and_formulas(ws, r_gen, start_col + 2, port_tot_r, zebra=(g_idx % 2 == 1), pal=pal)
            r_gen += 1

        _merge_label(ws, port_start_r, start_col, port_tot_r - 1, start_col, port)
        _merge_label(
            ws, r_gen, start_col, r_gen, start_col + 1,
            f"{port} Total", fill=pal.subheader_fill, font=pal.subtotal_font, border=pal.subtotal_border,
        )
        for m_i in range(5):
            col_l = get_column_letter(start_col + 2 + m_i)
            ws.cell(row=r_gen, column=start_col + 2 + m_i, value=f"=SUM({col_l}{port_start_r}:{col_l}{r_gen - 1})")
        _apply_metric_row_styles_and_formulas(ws, r_gen, start_col + 2, gen_grand_row, is_subtotal=True, pal=pal)
        gen_total_rows.append(r_gen)
        r_gen += 1

    _merge_label(
        ws, gen_grand_row, start_col, gen_grand_row, start_col + 1,
        "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border,
    )
    for m_i in range(5):
        col_l = get_column_letter(start_col + 2 + m_i)
        refs = ",".join(f"{col_l}{tr}" for tr in gen_total_rows)
        ws.cell(row=gen_grand_row, column=start_col + 2 + m_i, value=f"=SUM({refs})")
    _apply_metric_row_styles_and_formulas(ws, gen_grand_row, start_col + 2, gen_grand_row, is_total=True, pal=pal)


def _build_channel_wow_sheet(
    wb: Workbook,
    dataset: ChannelDataset,
    dumps: dict[str, tuple[str, int]],
    report_mode: str = "Weekly",
) -> None:
    """Create a polished, cleanly organized `{CH} WOW Auto` or `{CH} Monthly` sheet."""
    acc = dataset.account
    ch = acc.channel_code
    pal = _get_palette(acc.brand)
    is_engage = acc.brand.strip().lower() == "engage"
    is_monthly = report_mode.lower() == "monthly"
    sheet_title = f"{ch} Monthly" if is_monthly else f"{ch} WOW Auto"
    if sheet_title in wb.sheetnames:
        del wb[sheet_title]
    ws = wb.create_sheet(title=sheet_title)
    ws.views.sheetView[0].showGridLines = True

    portfolios = _resolve_portfolios(dataset)
    placements = PLACEMENTS_FKQ if ch == "FKQ" else PLACEMENTS_FKN
    year = dataset.end_date.year
    month = dataset.end_date.month
    days_in_month = calendar.monthrange(year, month)[1]
    month_label = dataset.end_date.strftime("%B'%y")
    range_label = (
        f"({_ordinal_day(dataset.start_date.day)} {dataset.start_date.strftime('%b')} - "
        f"{_ordinal_day(dataset.end_date.day)} {dataset.end_date.strftime('%b')})"
    )

    fsn_sh, fsn_n = dumps["pla_fsn"]
    pd_sh, pd_n = dumps["pla_daily"]
    pl_sh, pl_n = dumps["pla_place"]
    pcd_sh, pcd_n = dumps["pca_daily"]

    # Column anchors (with 2-column clean spacers between every horizontal block)
    C_DOD = 1     # A..F (6 cols)
    C_PLAN = 8    # H..W (16 cols)
    C_WEEK = 25   # Y..AN (16 cols)
    C_BCG = 42    # AP..BF (17 cols: Portfolio, Intent, 15 metrics)
    C_PLACE = 61  # BI..BY (17 cols: Portfolio, Placement Type, 15 metrics)
    C_MAT = 80    # CB..CS (18 cols: Portfolio, Intent, Placement Type, 15 metrics)
    if is_engage:
        C_GENDER: int | None = 100  # CV..DL (17 cols: Portfolio, Gender, 15 metrics)
        C_FSN = 119                 # DO..EF (18 cols: Portfolio, FSN ID, Product Name, 15 metrics)
        C_KW = 139                  # EI..EZ (18 cols: Portfolio, Intent, KW, 15 metrics) - Monthly only
    else:
        C_GENDER = None
        C_FSN = 100                 # CV..DM (18 cols: Portfolio, FSN ID, Product Name, 15 metrics)
        C_KW = 120                  # DP..EG (18 cols: Portfolio, Intent, KW, 15 metrics) - Monthly only

    # Row 1 merged section banners
    _merge_banner(ws, 1, C_DOD, C_DOD + 5, acc.channel_label, pal=pal)
    _merge_banner(ws, 1, C_PLAN, C_PLAN + 15, "Plan vs Achieved - Portfolio", pal=pal)
    _merge_banner(ws, 1, C_WEEK, C_WEEK + 15, "Week Perf - Portfolio (PLA Only)", pal=pal)
    _merge_banner(ws, 1, C_BCG, C_BCG + 16, "BCG - Intent x Portfolio (PLA Only)", pal=pal)
    _merge_banner(ws, 1, C_PLACE, C_PLACE + 16, "Placement - Portfolio (PLA Only)", pal=pal)
    _merge_banner(ws, 1, C_MAT, C_MAT + 17, "Placement Matrix - Portfolio x Intent (PLA Only)", pal=pal)
    if C_GENDER is not None:
        _merge_banner(ws, 1, C_GENDER, C_GENDER + 16, "Gender Perf - Portfolio (PLA Only)", pal=pal)
    _merge_banner(ws, 1, C_FSN, C_FSN + 17, "FSN Perf - Portfolio (PLA Only)", pal=pal)
    if is_monthly:
        _merge_banner(ws, 1, C_KW, C_KW + 17, "KW Perf - Portfolio (PLA Only)", pal=pal)

    # ------------------------------------------------------------------
    # BLOCK 1: Day on Day Performance (Cols A..F)
    # ------------------------------------------------------------------
    plan_targets = dataset.plan_targets or {}
    plan_spend_total = float(plan_targets.get("monthly_spend_target") or 0.0)
    plan_rev_total = float(plan_targets.get("monthly_revenue_target") or 0.0)
    daily_plans: dict[str, float] = plan_targets.get("daily_planned_spend") or {}

    _merge_banner(
        ws, 3, C_DOD, C_DOD + 5, "Day on Day Performance",
        fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal,
    )
    first_day_row = 7
    last_day_row = first_day_row + days_in_month - 1
    total_dod_row = last_day_row + 1

    _merge_label(ws, 4, C_DOD, 4, C_DOD + 2, "Target", fill=pal.subheader_fill, font=pal.subtotal_font, border=_CELL_BORDER)
    ws.cell(row=4, column=C_DOD + 3, value=plan_spend_total).number_format = _FMT_INT
    ws.cell(row=4, column=C_DOD + 4, value=plan_rev_total).number_format = _FMT_INT
    ws.cell(row=4, column=C_DOD + 5, value="=IFERROR(E4/D4,0)").number_format = _FMT_DEC2
    _style_range(ws, 4, C_DOD + 3, 4, C_DOD + 5, fill=pal.subheader_fill, font=pal.subtotal_font, border=_CELL_BORDER, alignment=_ALIGN_CENTER)

    _merge_label(ws, 5, C_DOD, 5, C_DOD + 2, "MTY", fill=pal.subheader_fill, font=pal.subtotal_font, border=_CELL_BORDER)
    ws.cell(row=5, column=C_DOD + 3, value=f"=SUM(D{first_day_row}:D{last_day_row})").number_format = _FMT_DEC2
    ws.cell(row=5, column=C_DOD + 4, value=f"=SUM(E{first_day_row}:E{last_day_row})").number_format = _FMT_INT
    ws.cell(row=5, column=C_DOD + 5, value="=IFERROR(E5/D5,0)").number_format = _FMT_DEC2
    _style_range(ws, 5, C_DOD + 3, 5, C_DOD + 5, fill=pal.subheader_fill, font=pal.subtotal_font, border=_CELL_BORDER, alignment=_ALIGN_CENTER)
    ws.row_dimensions[4].height = 19
    ws.row_dimensions[5].height = 19

    _write_table_header(ws, 6, C_DOD, ["Day", "Date", "Planned Spend", "Achieved Spend", "Revenue", "ROAS"], pal=pal)
    default_daily_plan = round(plan_spend_total / days_in_month, 2) if plan_spend_total else 0.0

    for day_num in range(1, days_in_month + 1):
        r = first_day_row + day_num - 1
        cur_dt = date(year, month, day_num)
        zebra = (day_num % 2 == 0)
        c_day = ws.cell(row=r, column=C_DOD, value=f'=TEXT(B{r},"dddd")')
        c_dt = ws.cell(row=r, column=C_DOD + 1, value=cur_dt)
        c_dt.number_format = _FMT_DATE
        p_val = float(daily_plans.get(cur_dt.isoformat(), default_daily_plan))
        c_pl = ws.cell(row=r, column=C_DOD + 2, value=p_val)
        c_pl.number_format = _FMT_INT
        c_sp = ws.cell(
            row=r, column=C_DOD + 3,
            value=(
                f"=SUMIFS('{pd_sh}'!$F$2:$F${pd_n},'{pd_sh}'!$A$2:$A${pd_n},B{r})"
                f"+SUMIFS('{pcd_sh}'!$F$2:$F${pcd_n},'{pcd_sh}'!$A$2:$A${pcd_n},B{r})"
            ),
        )
        c_sp.number_format = _FMT_DEC2
        c_rv = ws.cell(
            row=r, column=C_DOD + 4,
            value=(
                f"=SUMIFS('{pd_sh}'!$J$2:$J${pd_n},'{pd_sh}'!$A$2:$A${pd_n},B{r})"
                f"+SUMIFS('{pcd_sh}'!$J$2:$J${pcd_n},'{pcd_sh}'!$A$2:$A${pcd_n},B{r})"
            ),
        )
        c_rv.number_format = _FMT_INT
        c_ro = ws.cell(row=r, column=C_DOD + 5, value=f"=IFERROR(E{r}/D{r},0)")
        c_ro.number_format = _FMT_DEC2
        _style_range(
            ws, r, C_DOD, r, C_DOD + 5,
            fill=pal.alt_fill if zebra else None, font=_BODY_FONT, border=_CELL_BORDER, alignment=_ALIGN_CENTER,
        )
        ws.row_dimensions[r].height = 19

    _merge_label(ws, total_dod_row, C_DOD, total_dod_row, C_DOD + 1, "Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    ws.cell(row=total_dod_row, column=C_DOD + 2, value=f"=SUM(C{first_day_row}:C{last_day_row})").number_format = _FMT_INT
    ws.cell(row=total_dod_row, column=C_DOD + 3, value=f"=SUM(D{first_day_row}:D{last_day_row})").number_format = _FMT_DEC2
    ws.cell(row=total_dod_row, column=C_DOD + 4, value=f"=SUM(E{first_day_row}:E{last_day_row})").number_format = _FMT_INT
    ws.cell(row=total_dod_row, column=C_DOD + 5, value=f"=IFERROR(E{total_dod_row}/D{total_dod_row},0)").number_format = _FMT_DEC2
    _style_range(ws, total_dod_row, C_DOD + 2, total_dod_row, C_DOD + 5, fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border, alignment=_ALIGN_CENTER)
    ws.row_dimensions[total_dod_row].height = 20

    # ------------------------------------------------------------------
    # BLOCK 2: Plan vs Achieved - Portfolio (Cols H..W)
    # ------------------------------------------------------------------
    port_plans: dict[str, dict[str, float]] = plan_targets.get("portfolios") or {}
    n_p = len(portfolios)

    def _plan_table_rows(start_r: int) -> tuple[int, int]:
        return start_r + 2, start_r + 2 + n_p

    # Table 2A: Plan Target
    r_pt = 3
    _merge_banner(ws, r_pt, C_PLAN, C_PLAN + 15, f"{acc.channel_label} {month_label} Plan Target", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_pt + 1, C_PLAN, ["Portfolio"] + METRIC_HEADERS, pal=pal)
    pt_first, pt_tot = _plan_table_rows(r_pt)
    for idx, port in enumerate(portfolios):
        rr = pt_first + idx
        c_p = ws.cell(row=rr, column=C_PLAN, value=port)
        c_p.font = _BOLD_FONT
        c_p.border = _CELL_BORDER
        c_p.alignment = _ALIGN_CENTER
        if idx % 2 == 1:
            c_p.fill = pal.alt_fill
        p_vals = port_plans.get(port, {})
        for m_i, key in enumerate(("Spends", "Impressions", "Clicks", "Orders", "Revenue")):
            ws.cell(row=rr, column=C_PLAN + 1 + m_i, value=float(p_vals.get(key) or 0.0))
        _apply_metric_row_styles_and_formulas(ws, rr, C_PLAN + 1, pt_tot, zebra=(idx % 2 == 1), pal=pal)

    _merge_label(ws, pt_tot, C_PLAN, pt_tot, C_PLAN, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_PLAN + 1 + m_i)
        ws.cell(row=pt_tot, column=C_PLAN + 1 + m_i, value=f"=SUM({col_l}{pt_first}:{col_l}{pt_tot - 1})")
    _apply_metric_row_styles_and_formulas(ws, pt_tot, C_PLAN + 1, pt_tot, is_total=True, pal=pal)

    # Identify any unportfolioed PCA buckets (e.g. brand/mix PCA campaigns) to show ONLY in PCA table
    pca_extra_ports: list[str] = []
    if not dataset.pca_daily_df.empty and "Portfolio" in dataset.pca_daily_df.columns:
        pca_obs = sorted(
            {
                str(v).strip()
                for v in dataset.pca_daily_df["Portfolio"].dropna().tolist()
                if str(v).strip()
            }
            - set(portfolios)
        )
        pca_extra_ports.extend(pca_obs)
    pca_rows_labels = list(portfolios) + pca_extra_ports

    r_ach = pt_tot + 3
    ach_first, ach_tot = _plan_table_rows(r_ach)
    r_pla = ach_tot + 3
    pla_first, pla_tot = _plan_table_rows(r_pla)
    r_pca = pla_tot + 3
    pca_first = r_pca + 2
    pca_tot = pca_first + len(pca_rows_labels)

    # Table 2B: Overall Plan Achieved (= PLA + PCA)
    _merge_banner(ws, r_ach, C_PLAN, C_PLAN + 15, f"{acc.channel_label} {month_label} Plan Achieved (PLA + PCA) {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_ach + 1, C_PLAN, ["Portfolio"] + METRIC_HEADERS, pal=pal)
    for idx, port in enumerate(portfolios):
        rr = ach_first + idx
        c_p = ws.cell(row=rr, column=C_PLAN, value=port)
        c_p.font = _BOLD_FONT
        c_p.border = _CELL_BORDER
        c_p.alignment = _ALIGN_CENTER
        if idx % 2 == 1:
            c_p.fill = pal.alt_fill
        for m_i in range(5):
            col_l = get_column_letter(C_PLAN + 1 + m_i)
            ws.cell(row=rr, column=C_PLAN + 1 + m_i, value=f"={col_l}{pla_first + idx}+{col_l}{pca_first + idx}")
        _apply_metric_row_styles_and_formulas(ws, rr, C_PLAN + 1, ach_tot, zebra=(idx % 2 == 1), pal=pal)
    _merge_label(ws, ach_tot, C_PLAN, ach_tot, C_PLAN, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_PLAN + 1 + m_i)
        ws.cell(row=ach_tot, column=C_PLAN + 1 + m_i, value=f"={col_l}{pla_tot}+{col_l}{pca_tot}")
    _apply_metric_row_styles_and_formulas(ws, ach_tot, C_PLAN + 1, ach_tot, is_total=True, pal=pal)

    # Table 2C: PLA Achieved (SUMIFS on PLA FSN Dump)
    _merge_banner(ws, r_pla, C_PLAN, C_PLAN + 15, f"{acc.channel_label} {month_label} PLA {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_pla + 1, C_PLAN, ["Portfolio"] + METRIC_HEADERS, pal=pal)
    fsn_sum_cols = ["J", "K", "L", "M", "N"]
    for idx, port in enumerate(portfolios):
        rr = pla_first + idx
        c_p = ws.cell(row=rr, column=C_PLAN, value=port)
        c_p.font = _BOLD_FONT
        c_p.border = _CELL_BORDER
        c_p.alignment = _ALIGN_CENTER
        if idx % 2 == 1:
            c_p.fill = pal.alt_fill
        port_ref = f"${get_column_letter(C_PLAN)}{rr}"
        for m_i, col_l in enumerate(fsn_sum_cols):
            ws.cell(
                row=rr, column=C_PLAN + 1 + m_i,
                value=f"=SUMIFS('{fsn_sh}'!${col_l}$2:${col_l}${fsn_n},'{fsn_sh}'!$H$2:$H${fsn_n},{port_ref})",
            )
        _apply_metric_row_styles_and_formulas(ws, rr, C_PLAN + 1, pla_tot, zebra=(idx % 2 == 1), pal=pal)
    _merge_label(ws, pla_tot, C_PLAN, pla_tot, C_PLAN, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_PLAN + 1 + m_i)
        ws.cell(row=pla_tot, column=C_PLAN + 1 + m_i, value=f"=SUM({col_l}{pla_first}:{col_l}{pla_tot - 1})")
    _apply_metric_row_styles_and_formulas(ws, pla_tot, C_PLAN + 1, pla_tot, is_total=True, pal=pal)

    # Table 2D: PCA Achieved (PCA Only, SUMIFS on PCA Daily Dump)
    _merge_banner(ws, r_pca, C_PLAN, C_PLAN + 15, f"{acc.channel_label} {month_label} PCA {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_pca + 1, C_PLAN, ["Portfolio"] + METRIC_HEADERS, pal=pal)
    pca_sum_cols = ["F", "G", "H", "I", "J"]
    for idx, port in enumerate(pca_rows_labels):
        rr = pca_first + idx
        c_p = ws.cell(row=rr, column=C_PLAN, value=port)
        c_p.font = _BOLD_FONT
        c_p.border = _CELL_BORDER
        c_p.alignment = _ALIGN_CENTER
        if idx % 2 == 1:
            c_p.fill = pal.alt_fill
        port_ref = f"${get_column_letter(C_PLAN)}{rr}"
        for m_i, col_l in enumerate(pca_sum_cols):
            ws.cell(
                row=rr, column=C_PLAN + 1 + m_i,
                value=f"=SUMIFS('{pcd_sh}'!${col_l}$2:${col_l}${pcd_n},'{pcd_sh}'!$D$2:$D${pcd_n},{port_ref})",
            )
        _apply_metric_row_styles_and_formulas(ws, rr, C_PLAN + 1, pca_tot, zebra=(idx % 2 == 1), pal=pal)
    _merge_label(ws, pca_tot, C_PLAN, pca_tot, C_PLAN, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_PLAN + 1 + m_i)
        ws.cell(row=pca_tot, column=C_PLAN + 1 + m_i, value=f"=SUM({col_l}{pca_first}:{col_l}{pca_tot - 1})")
    _apply_metric_row_styles_and_formulas(ws, pca_tot, C_PLAN + 1, pca_tot, is_total=True, pal=pal)

    # % Achieved vs Plan row
    r_pct_hdr = pca_tot + 2
    r_pct_val = pca_tot + 3
    _write_table_header(ws, r_pct_hdr, C_PLAN, ["% Achieved vs Plan"] + METRIC_HEADERS[:12], pal=pal)
    _merge_label(ws, r_pct_val, C_PLAN, r_pct_val, C_PLAN, "% Achieved", fill=pal.subheader_fill, font=pal.subtotal_font, border=pal.total_border)
    for m_i in range(12):
        col_l = get_column_letter(C_PLAN + 1 + m_i)
        ws.cell(row=r_pct_val, column=C_PLAN + 1 + m_i, value=f"=IFERROR({col_l}{ach_tot}/{col_l}{pt_tot},0)")
    _apply_metric_row_styles_and_formulas(ws, r_pct_val, C_PLAN + 1, ach_tot, is_pct_achieved=True, pal=pal)

    # ------------------------------------------------------------------
    # BLOCK 3: Week Perf - Portfolio (PLA Only, Cols Y..AN)
    # ------------------------------------------------------------------
    week_windows = [
        ("Week 1", 1, 7),
        ("Week 2", 8, 14),
        ("Week 3", 15, 21),
        ("Week 4", 22, days_in_month),
    ]
    daily_sum_cols = ["F", "G", "H", "I", "J"]
    cur_r = 3
    for w_label, w_s, w_e in week_windows:
        _merge_banner(
            ws, cur_r, C_WEEK, C_WEEK + 15,
            f"{w_label} — {acc.channel_label} {month_label} Perf ({_ordinal_day(w_s)} - {_ordinal_day(w_e)})",
            fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal,
        )
        _write_table_header(ws, cur_r + 1, C_WEEK, ["Portfolio"] + METRIC_HEADERS, pal=pal)
        w_first = cur_r + 2
        w_tot = w_first + n_p
        for idx, port in enumerate(portfolios):
            rr = w_first + idx
            c_p = ws.cell(row=rr, column=C_WEEK, value=port)
            c_p.font = _BOLD_FONT
            c_p.border = _CELL_BORDER
            c_p.alignment = _ALIGN_CENTER
            if idx % 2 == 1:
                c_p.fill = pal.alt_fill
            port_ref = f"${get_column_letter(C_WEEK)}{rr}"
            for m_i, col_l in enumerate(daily_sum_cols):
                ws.cell(
                    row=rr, column=C_WEEK + 1 + m_i,
                    value=(
                        f"=SUMIFS('{pd_sh}'!${col_l}$2:${col_l}${pd_n},"
                        f"'{pd_sh}'!$D$2:$D${pd_n},{port_ref},"
                        f"'{pd_sh}'!$A$2:$A${pd_n},\">=\"&DATE({year},{month},{w_s}),"
                        f"'{pd_sh}'!$A$2:$A${pd_n},\"<=\"&DATE({year},{month},{w_e}))"
                    ),
                )
            _apply_metric_row_styles_and_formulas(ws, rr, C_WEEK + 1, w_tot, zebra=(idx % 2 == 1), pal=pal)
        _merge_label(ws, w_tot, C_WEEK, w_tot, C_WEEK, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
        for m_i in range(5):
            col_l = get_column_letter(C_WEEK + 1 + m_i)
            ws.cell(row=w_tot, column=C_WEEK + 1 + m_i, value=f"=SUM({col_l}{w_first}:{col_l}{w_tot - 1})")
        _apply_metric_row_styles_and_formulas(ws, w_tot, C_WEEK + 1, w_tot, is_total=True, pal=pal)
        cur_r = w_tot + 3

    # ------------------------------------------------------------------
    # BLOCK 4: BCG - Portfolio (Intent Breakdown, PLA Only)
    # Overall placed on top, followed by per-portfolio Intent breakdown.
    # ------------------------------------------------------------------
    r_int_ov = 3
    _merge_banner(ws, r_int_ov, C_BCG + 1, C_BCG + 16, f"{acc.channel_label} {month_label} Performance Overall (Intent) {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_int_ov + 1, C_BCG + 1, ["Intent"] + METRIC_HEADERS, pal=pal)
    ov_first = r_int_ov + 2
    ov_tot = ov_first + len(INTENTS)
    for idx, intent in enumerate(INTENTS):
        rr = ov_first + idx
        c_i = ws.cell(row=rr, column=C_BCG + 1, value=intent)
        c_i.font = _BOLD_FONT
        c_i.border = _CELL_BORDER
        c_i.alignment = _ALIGN_CENTER
        if idx % 2 == 1:
            c_i.fill = pal.alt_fill
        int_ref = f"${get_column_letter(C_BCG + 1)}{rr}"
        for m_i, col_l in enumerate(fsn_sum_cols):
            ws.cell(
                row=rr, column=C_BCG + 2 + m_i,
                value=f"=SUMIFS('{fsn_sh}'!${col_l}$2:${col_l}${fsn_n},'{fsn_sh}'!$I$2:$I${fsn_n},{int_ref})",
            )
        _apply_metric_row_styles_and_formulas(ws, rr, C_BCG + 2, ov_tot, zebra=(idx % 2 == 1), pal=pal)
    _merge_label(ws, ov_tot, C_BCG + 1, ov_tot, C_BCG + 1, "Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_BCG + 2 + m_i)
        ws.cell(row=ov_tot, column=C_BCG + 2 + m_i, value=f"=SUM({col_l}{ov_first}:{col_l}{ov_tot - 1})")
    _apply_metric_row_styles_and_formulas(ws, ov_tot, C_BCG + 2, ov_tot, is_total=True, pal=pal)

    r_bcg_port_hdr = ov_tot + 3
    _merge_banner(ws, r_bcg_port_hdr, C_BCG, C_BCG + 16, f"{acc.channel_label} {month_label} Intent Perf {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_bcg_port_hdr + 1, C_BCG, ["Portfolio", "Intent"] + METRIC_HEADERS, pal=pal)

    bcg_first_data = r_bcg_port_hdr + 2
    bcg_total_rows: list[int] = []
    bcg_grand_row = bcg_first_data + n_p * (len(INTENTS) + 1)

    r_bcg = bcg_first_data
    for port in portfolios:
        port_start_r = r_bcg
        port_tot_r = port_start_r + len(INTENTS)
        for i_idx, intent in enumerate(INTENTS):
            c_int = ws.cell(row=r_bcg, column=C_BCG + 1, value=intent)
            c_int.font = _BODY_FONT
            c_int.border = _CELL_BORDER
            c_int.alignment = _ALIGN_CENTER
            if i_idx % 2 == 1:
                c_int.fill = pal.alt_fill
            port_ref = f"${get_column_letter(C_BCG)}${port_start_r}"
            int_ref = f"${get_column_letter(C_BCG + 1)}{r_bcg}"
            for m_i, col_l in enumerate(fsn_sum_cols):
                ws.cell(
                    row=r_bcg, column=C_BCG + 2 + m_i,
                    value=(
                        f"=SUMIFS('{fsn_sh}'!${col_l}$2:${col_l}${fsn_n},"
                        f"'{fsn_sh}'!$H$2:$H${fsn_n},{port_ref},"
                        f"'{fsn_sh}'!$I$2:$I${fsn_n},{int_ref})"
                    ),
                )
            _apply_metric_row_styles_and_formulas(ws, r_bcg, C_BCG + 2, port_tot_r, zebra=(i_idx % 2 == 1), pal=pal)
            r_bcg += 1

        _merge_label(ws, port_start_r, C_BCG, port_tot_r - 1, C_BCG, port)
        _merge_label(ws, r_bcg, C_BCG, r_bcg, C_BCG + 1, f"{port} Total", fill=pal.subheader_fill, font=pal.subtotal_font, border=pal.subtotal_border)
        for m_i in range(5):
            col_l = get_column_letter(C_BCG + 2 + m_i)
            ws.cell(row=r_bcg, column=C_BCG + 2 + m_i, value=f"=SUM({col_l}{port_start_r}:{col_l}{r_bcg - 1})")
        _apply_metric_row_styles_and_formulas(ws, r_bcg, C_BCG + 2, bcg_grand_row, is_subtotal=True, pal=pal)
        bcg_total_rows.append(r_bcg)
        r_bcg += 1

    _merge_label(ws, bcg_grand_row, C_BCG, bcg_grand_row, C_BCG + 1, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_BCG + 2 + m_i)
        refs = ",".join(f"{col_l}{tr}" for tr in bcg_total_rows)
        ws.cell(row=bcg_grand_row, column=C_BCG + 2 + m_i, value=f"=SUM({refs})")
    _apply_metric_row_styles_and_formulas(ws, bcg_grand_row, C_BCG + 2, bcg_grand_row, is_total=True, pal=pal)

    # ------------------------------------------------------------------
    # BLOCK 5: Placement - Portfolio (PLA Only)
    # Overall placed on top, followed by per-portfolio Placement breakdown.
    # ------------------------------------------------------------------
    pl_dump_cols = ["G", "H", "I", "J", "K"]
    r_pl_ov = 3
    _merge_banner(ws, r_pl_ov, C_PLACE + 1, C_PLACE + 16, f"{acc.channel_label} {month_label} Performance Overall (Placement) {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_pl_ov + 1, C_PLACE + 1, ["Placement Type"] + METRIC_HEADERS, pal=pal)
    pov_first = r_pl_ov + 2
    pov_tot = pov_first + len(placements)
    for idx, pname in enumerate(placements):
        rr = pov_first + idx
        c_pt = ws.cell(row=rr, column=C_PLACE + 1, value=pname)
        c_pt.font = _BOLD_FONT
        c_pt.border = _CELL_BORDER
        c_pt.alignment = _ALIGN_CENTER
        if idx % 2 == 1:
            c_pt.fill = pal.alt_fill
        pt_ref = f"${get_column_letter(C_PLACE + 1)}{rr}"
        for m_i, col_l in enumerate(pl_dump_cols):
            ws.cell(
                row=rr, column=C_PLACE + 2 + m_i,
                value=f"=SUMIFS('{pl_sh}'!${col_l}$2:${col_l}${pl_n},'{pl_sh}'!$D$2:$D${pl_n},{pt_ref})",
            )
        _apply_metric_row_styles_and_formulas(ws, rr, C_PLACE + 2, pov_tot, zebra=(idx % 2 == 1), pal=pal)
    _merge_label(ws, pov_tot, C_PLACE + 1, pov_tot, C_PLACE + 1, "Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_PLACE + 2 + m_i)
        ws.cell(row=pov_tot, column=C_PLACE + 2 + m_i, value=f"=SUM({col_l}{pov_first}:{col_l}{pov_tot - 1})")
    _apply_metric_row_styles_and_formulas(ws, pov_tot, C_PLACE + 2, pov_tot, is_total=True, pal=pal)

    r_pl_port_hdr = pov_tot + 3
    _merge_banner(ws, r_pl_port_hdr, C_PLACE, C_PLACE + 16, f"{acc.channel_label} {month_label} Placement Perf {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_pl_port_hdr + 1, C_PLACE, ["Portfolio", "Placement Type"] + METRIC_HEADERS, pal=pal)

    pl_first_data = r_pl_port_hdr + 2
    pl_total_rows: list[int] = []
    pl_grand_row = pl_first_data + n_p * (len(placements) + 1)

    r_pl = pl_first_data
    for port in portfolios:
        port_start_r = r_pl
        port_tot_r = port_start_r + len(placements)
        for p_idx, pname in enumerate(placements):
            c_pt = ws.cell(row=r_pl, column=C_PLACE + 1, value=pname)
            c_pt.font = _BODY_FONT
            c_pt.border = _CELL_BORDER
            c_pt.alignment = _ALIGN_CENTER
            if p_idx % 2 == 1:
                c_pt.fill = pal.alt_fill
            port_ref = f"${get_column_letter(C_PLACE)}${port_start_r}"
            pt_ref = f"${get_column_letter(C_PLACE + 1)}{r_pl}"
            for m_i, col_l in enumerate(pl_dump_cols):
                ws.cell(
                    row=r_pl, column=C_PLACE + 2 + m_i,
                    value=(
                        f"=SUMIFS('{pl_sh}'!${col_l}$2:${col_l}${pl_n},"
                        f"'{pl_sh}'!$E$2:$E${pl_n},{port_ref},"
                        f"'{pl_sh}'!$D$2:$D${pl_n},{pt_ref})"
                    ),
                )
            _apply_metric_row_styles_and_formulas(ws, r_pl, C_PLACE + 2, port_tot_r, zebra=(p_idx % 2 == 1), pal=pal)
            r_pl += 1

        _merge_label(ws, port_start_r, C_PLACE, port_tot_r - 1, C_PLACE, port)
        _merge_label(ws, r_pl, C_PLACE, r_pl, C_PLACE + 1, f"{port} Total", fill=pal.subheader_fill, font=pal.subtotal_font, border=pal.subtotal_border)
        for m_i in range(5):
            col_l = get_column_letter(C_PLACE + 2 + m_i)
            ws.cell(row=r_pl, column=C_PLACE + 2 + m_i, value=f"=SUM({col_l}{port_start_r}:{col_l}{r_pl - 1})")
        _apply_metric_row_styles_and_formulas(ws, r_pl, C_PLACE + 2, pl_grand_row, is_subtotal=True, pal=pal)
        pl_total_rows.append(r_pl)
        r_pl += 1

    _merge_label(ws, pl_grand_row, C_PLACE, pl_grand_row, C_PLACE + 1, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_PLACE + 2 + m_i)
        refs = ",".join(f"{col_l}{tr}" for tr in pl_total_rows)
        ws.cell(row=pl_grand_row, column=C_PLACE + 2 + m_i, value=f"=SUM({refs})")
    _apply_metric_row_styles_and_formulas(ws, pl_grand_row, C_PLACE + 2, pl_grand_row, is_total=True, pal=pal)

    # ------------------------------------------------------------------
    # BLOCK 6: Portfolio x Intent x Placement Matrix (PLA Only)
    # Overall placed on top, followed by per-portfolio Matrix breakdown.
    # ------------------------------------------------------------------
    r_mov = 3
    _merge_banner(ws, r_mov, C_MAT + 1, C_MAT + 17, f"{acc.channel_label} {month_label} Performance Overall (Intent x Placement) {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_mov + 1, C_MAT + 1, ["Intent", "Placement Type"] + METRIC_HEADERS, pal=pal)
    mov_first = r_mov + 2
    mov_tot = mov_first + len(INTENTS) * len(placements)
    r_mo = mov_first
    for intent in INTENTS:
        mo_int_start = r_mo
        for p_idx, pname in enumerate(placements):
            c_pt = ws.cell(row=r_mo, column=C_MAT + 2, value=pname)
            c_pt.font = _BODY_FONT
            c_pt.border = _CELL_BORDER
            c_pt.alignment = _ALIGN_CENTER
            if p_idx % 2 == 1:
                c_pt.fill = pal.alt_fill
            int_ref = f"${get_column_letter(C_MAT + 1)}${mo_int_start}"
            pt_ref = f"${get_column_letter(C_MAT + 2)}{r_mo}"
            for m_i, col_l in enumerate(pl_dump_cols):
                ws.cell(
                    row=r_mo, column=C_MAT + 3 + m_i,
                    value=(
                        f"=SUMIFS('{pl_sh}'!${col_l}$2:${col_l}${pl_n},"
                        f"'{pl_sh}'!$F$2:$F${pl_n},{int_ref},"
                        f"'{pl_sh}'!$D$2:$D${pl_n},{pt_ref})"
                    ),
                )
            _apply_metric_row_styles_and_formulas(ws, r_mo, C_MAT + 3, mov_tot, zebra=(p_idx % 2 == 1), pal=pal)
            r_mo += 1
        _merge_label(ws, mo_int_start, C_MAT + 1, r_mo - 1, C_MAT + 1, intent)
    _merge_label(ws, mov_tot, C_MAT + 1, mov_tot, C_MAT + 2, "Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_MAT + 3 + m_i)
        ws.cell(row=mov_tot, column=C_MAT + 3 + m_i, value=f"=SUM({col_l}{mov_first}:{col_l}{mov_tot - 1})")
    _apply_metric_row_styles_and_formulas(ws, mov_tot, C_MAT + 3, mov_tot, is_total=True, pal=pal)

    r_mat_port_hdr = mov_tot + 3
    _merge_banner(ws, r_mat_port_hdr, C_MAT, C_MAT + 17, f"{acc.channel_label} {month_label} Matrix Perf {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, r_mat_port_hdr + 1, C_MAT, ["Portfolio", "Intent", "Placement Type"] + METRIC_HEADERS, pal=pal)

    mat_first_data = r_mat_port_hdr + 2
    mat_total_rows: list[int] = []
    mat_grand_row = mat_first_data + n_p * (len(INTENTS) * len(placements) + 1)

    r_mat = mat_first_data
    for port in portfolios:
        port_start_r = r_mat
        port_tot_r = port_start_r + len(INTENTS) * len(placements)
        for intent in INTENTS:
            intent_start_r = r_mat
            for p_idx, pname in enumerate(placements):
                c_pt = ws.cell(row=r_mat, column=C_MAT + 2, value=pname)
                c_pt.font = _BODY_FONT
                c_pt.border = _CELL_BORDER
                c_pt.alignment = _ALIGN_CENTER
                if p_idx % 2 == 1:
                    c_pt.fill = pal.alt_fill

                port_ref = f"${get_column_letter(C_MAT)}${port_start_r}"
                int_ref = f"${get_column_letter(C_MAT + 1)}${intent_start_r}"
                pt_ref = f"${get_column_letter(C_MAT + 2)}{r_mat}"
                for m_i, col_l in enumerate(pl_dump_cols):
                    ws.cell(
                        row=r_mat, column=C_MAT + 3 + m_i,
                        value=(
                            f"=SUMIFS('{pl_sh}'!${col_l}$2:${col_l}${pl_n},"
                            f"'{pl_sh}'!$E$2:$E${pl_n},{port_ref},"
                            f"'{pl_sh}'!$F$2:$F${pl_n},{int_ref},"
                            f"'{pl_sh}'!$D$2:$D${pl_n},{pt_ref})"
                        ),
                    )
                _apply_metric_row_styles_and_formulas(ws, r_mat, C_MAT + 3, port_tot_r, zebra=(p_idx % 2 == 1), pal=pal)
                r_mat += 1
            _merge_label(ws, intent_start_r, C_MAT + 1, r_mat - 1, C_MAT + 1, intent)

        _merge_label(ws, port_start_r, C_MAT, port_tot_r - 1, C_MAT, port)
        _merge_label(ws, r_mat, C_MAT, r_mat, C_MAT + 2, f"{port} Total", fill=pal.subheader_fill, font=pal.subtotal_font, border=pal.subtotal_border)
        for m_i in range(5):
            col_l = get_column_letter(C_MAT + 3 + m_i)
            ws.cell(row=r_mat, column=C_MAT + 3 + m_i, value=f"=SUM({col_l}{port_start_r}:{col_l}{r_mat - 1})")
        _apply_metric_row_styles_and_formulas(ws, r_mat, C_MAT + 3, mat_grand_row, is_subtotal=True, pal=pal)
        mat_total_rows.append(r_mat)
        r_mat += 1

    _merge_label(ws, mat_grand_row, C_MAT, mat_grand_row, C_MAT + 2, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
    for m_i in range(5):
        col_l = get_column_letter(C_MAT + 3 + m_i)
        refs = ",".join(f"{col_l}{tr}" for tr in mat_total_rows)
        ws.cell(row=mat_grand_row, column=C_MAT + 3 + m_i, value=f"=SUM({refs})")
    _apply_metric_row_styles_and_formulas(ws, mat_grand_row, C_MAT + 3, mat_grand_row, is_total=True, pal=pal)

    # ------------------------------------------------------------------
    # BLOCK 6B (Engage Only): Gender Perf - Portfolio (PLA Only)
    # ------------------------------------------------------------------
    if C_GENDER is not None:
        _write_gender_perf_block(
            ws, dataset, portfolios, C_GENDER, fsn_sh, fsn_n, fsn_sum_cols, month_label, range_label, pal,
        )

    # ------------------------------------------------------------------
    # BLOCK 7: FSN Perf - Portfolio (PLA Only, sorted Spend DESC within Portfolio)
    # ------------------------------------------------------------------
    _merge_banner(ws, 3, C_FSN, C_FSN + 17, f"{acc.channel_label} {month_label} FSN Perf {range_label}", fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal)
    _write_table_header(ws, 4, C_FSN, ["Portfolio", "FSN ID", "Product Name"] + METRIC_HEADERS, pal=pal)

    fsn_groups: dict[str, list[tuple[str, str]]] = {p: [] for p in portfolios}
    if not dataset.pla_fsn_df.empty:
        grouped_fsn = (
            dataset.pla_fsn_df.groupby(["Portfolio", "FSN ID"], as_index=False)
            .agg({"Product Name": "first", "Spends": "sum"})
            .sort_values(["Portfolio", "Spends"], ascending=[True, False])
        )
        for _, gr in grouped_fsn.iterrows():
            p_name = str(gr["Portfolio"]).strip()
            fsn_groups.setdefault(p_name, []).append((str(gr["FSN ID"]).strip(), str(gr["Product Name"]).strip()))

    active_fsn_ports = [p for p in portfolios if fsn_groups.get(p)]
    r_fsn = 5
    fsn_tot_rows: list[int] = []
    total_fsn_block_rows = sum(len(fsn_groups[p]) + 1 for p in active_fsn_ports)
    fsn_grand_row = 5 + total_fsn_block_rows

    if active_fsn_ports:
        for port in active_fsn_ports:
            items = fsn_groups[port]
            p_start_r = r_fsn
            p_tot_r = p_start_r + len(items)
            for idx_f, (fsn_id, prod_name) in enumerate(items):
                c_fid = ws.cell(row=r_fsn, column=C_FSN + 1, value=fsn_id)
                c_fid.font = _BODY_FONT
                c_fid.border = _CELL_BORDER
                c_fid.alignment = _ALIGN_CENTER
                c_pnm = ws.cell(row=r_fsn, column=C_FSN + 2, value=prod_name)
                c_pnm.font = _BODY_FONT
                c_pnm.border = _CELL_BORDER
                c_pnm.alignment = _ALIGN_LEFT
                if idx_f % 2 == 1:
                    c_fid.fill = pal.alt_fill
                    c_pnm.fill = pal.alt_fill
                port_ref = f"${get_column_letter(C_FSN)}${p_start_r}"
                fid_ref = f"${get_column_letter(C_FSN + 1)}{r_fsn}"
                for m_i, col_l in enumerate(fsn_sum_cols):
                    ws.cell(
                        row=r_fsn, column=C_FSN + 3 + m_i,
                        value=(
                            f"=SUMIFS('{fsn_sh}'!${col_l}$2:${col_l}${fsn_n},"
                            f"'{fsn_sh}'!$H$2:$H${fsn_n},{port_ref},"
                            f"'{fsn_sh}'!$E$2:$E${fsn_n},{fid_ref})"
                        ),
                    )
                _apply_metric_row_styles_and_formulas(ws, r_fsn, C_FSN + 3, p_tot_r, zebra=(idx_f % 2 == 1), pal=pal)
                r_fsn += 1

            _merge_label(ws, p_start_r, C_FSN, p_tot_r - 1, C_FSN, port)
            _merge_label(ws, r_fsn, C_FSN, r_fsn, C_FSN + 2, f"{port} Total", fill=pal.subheader_fill, font=pal.subtotal_font, border=pal.subtotal_border)
            for m_i in range(5):
                col_l = get_column_letter(C_FSN + 3 + m_i)
                ws.cell(row=r_fsn, column=C_FSN + 3 + m_i, value=f"=SUM({col_l}{p_start_r}:{col_l}{r_fsn - 1})")
            _apply_metric_row_styles_and_formulas(ws, r_fsn, C_FSN + 3, fsn_grand_row, is_subtotal=True, pal=pal)
            fsn_tot_rows.append(r_fsn)
            r_fsn += 1

        _merge_label(ws, fsn_grand_row, C_FSN, fsn_grand_row, C_FSN + 2, "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border)
        for m_i in range(5):
            col_l = get_column_letter(C_FSN + 3 + m_i)
            refs = ",".join(f"{col_l}{tr}" for tr in fsn_tot_rows)
            ws.cell(row=fsn_grand_row, column=C_FSN + 3 + m_i, value=f"=SUM({refs})")
        _apply_metric_row_styles_and_formulas(ws, fsn_grand_row, C_FSN + 3, fsn_grand_row, is_total=True, pal=pal)

    # ------------------------------------------------------------------
    # BLOCK 8 (Monthly Only): KW Perf - Portfolio (Top 5 Brand/Comp/Generic, Spend DESC)
    # ------------------------------------------------------------------
    if is_monthly and "pla_kw" in dumps:
        kw_sh, kw_n = dumps["pla_kw"]
        kw_sum_cols = ["H", "I", "J", "K", "L"]
        _merge_banner(
            ws, 3, C_KW, C_KW + 17,
            f"{acc.channel_label} {month_label} Top 5 Keyword Perf {range_label}",
            fill=pal.title_fill, font=pal.title_font, border=pal.subtotal_border, height=20, pal=pal,
        )
        _write_table_header(ws, 4, C_KW, ["Portfolio", "Intent", "KW"] + METRIC_HEADERS, pal=pal)

        kw_df = dataset.pla_kw_df if dataset.pla_kw_df is not None else pd.DataFrame()
        if not kw_df.empty:
            kw_agg = (
                kw_df.assign(KW_exact=kw_df["KW"].astype(str).str.strip())
                .groupby(["Portfolio", "Intent", "KW_exact"], as_index=False)
                .agg({"Spends": "sum"})
            )
            kw_tree: dict[str, list[tuple[str, list[str]]]] = {}
            for port in portfolios:
                p_sub = kw_agg[kw_agg["Portfolio"] == port]
                if p_sub.empty:
                    continue
                int_blocks: list[tuple[str, list[str]]] = []
                for intent in INTENTS:  # Brand, Comp, Generic -> Top 5 each
                    i_sub = (
                        p_sub[p_sub["Intent"] == intent]
                        .sort_values("Spends", ascending=False)
                        .head(5)
                    )
                    if not i_sub.empty:
                        int_blocks.append((intent, i_sub["KW_exact"].tolist()))
                if int_blocks:
                    kw_tree[port] = int_blocks

            active_kw_ports = [p for p in portfolios if p in kw_tree]
            total_kw_rows = sum(
                sum(len(kws) for _, kws in kw_tree[p]) + 1
                for p in active_kw_ports
            )
            kw_grand_row = 5 + total_kw_rows
            r_kw = 5
            kw_tot_rows: list[int] = []

            for port in active_kw_ports:
                p_start_r = r_kw
                port_kw_count = sum(len(kws) for _, kws in kw_tree[port])
                p_tot_r = p_start_r + port_kw_count
                port_ref = f"${get_column_letter(C_KW)}${p_start_r}"

                for intent, kw_list in kw_tree[port]:
                    int_start_r = r_kw
                    int_ref = f"${get_column_letter(C_KW + 1)}${int_start_r}"
                    for idx_k, kw_str in enumerate(kw_list):
                        c_kw = ws.cell(row=r_kw, column=C_KW + 2, value=kw_str)
                        c_kw.font = _BODY_FONT
                        c_kw.border = _CELL_BORDER
                        c_kw.alignment = _ALIGN_LEFT
                        if idx_k % 2 == 1:
                            c_kw.fill = pal.alt_fill
                        kw_ref = f"${get_column_letter(C_KW + 2)}{r_kw}"
                        for m_i, col_l in enumerate(kw_sum_cols):
                            ws.cell(
                                row=r_kw, column=C_KW + 3 + m_i,
                                value=(
                                    f"=SUMPRODUCT('{kw_sh}'!${col_l}$2:${col_l}${kw_n}"
                                    f"*('{kw_sh}'!$F$2:$F${kw_n}={port_ref})"
                                    f"*('{kw_sh}'!$G$2:$G${kw_n}={int_ref})"
                                    f"*EXACT('{kw_sh}'!$D$2:$D${kw_n},{kw_ref}))"
                                ),
                            )
                        _apply_metric_row_styles_and_formulas(ws, r_kw, C_KW + 3, p_tot_r, zebra=(idx_k % 2 == 1), pal=pal)
                        r_kw += 1
                    _merge_label(ws, int_start_r, C_KW + 1, r_kw - 1, C_KW + 1, intent)

                _merge_label(ws, p_start_r, C_KW, p_tot_r - 1, C_KW, port)
                _merge_label(
                    ws, r_kw, C_KW, r_kw, C_KW + 2,
                    f"{port} Total", fill=pal.subheader_fill, font=pal.subtotal_font, border=pal.subtotal_border,
                )
                for m_i, col_l in enumerate(kw_sum_cols):
                    ws.cell(
                        row=r_kw, column=C_KW + 3 + m_i,
                        value=f"=SUMIFS('{kw_sh}'!${col_l}$2:${col_l}${kw_n},'{kw_sh}'!$F$2:$F${kw_n},{port_ref})",
                    )
                _apply_metric_row_styles_and_formulas(ws, r_kw, C_KW + 3, kw_grand_row, is_subtotal=True, pal=pal)
                kw_tot_rows.append(r_kw)
                r_kw += 1

            _merge_label(
                ws, kw_grand_row, C_KW, kw_grand_row, C_KW + 2,
                "Grand Total", fill=pal.dark_fill, font=pal.hdr_font, border=pal.total_border,
            )
            for m_i in range(5):
                col_l = get_column_letter(C_KW + 3 + m_i)
                refs = ",".join(f"{col_l}{tr}" for tr in kw_tot_rows)
                ws.cell(row=kw_grand_row, column=C_KW + 3 + m_i, value=f"=SUM({refs})")
            _apply_metric_row_styles_and_formulas(ws, kw_grand_row, C_KW + 3, kw_grand_row, is_total=True, pal=pal)

    # Generous, structured column widths with narrow 3.5-width spacer gaps
    spacer_cols = {7, 24, 41, 59, 60, 78, 79, C_FSN - 2, C_FSN - 1}
    if C_GENDER is not None:
        spacer_cols.update({C_GENDER - 2, C_GENDER - 1})
    if is_monthly:
        spacer_cols.update({C_KW - 2, C_KW - 1})
    label_wide = {C_DOD, C_DOD + 1, C_PLAN, C_WEEK, C_BCG, C_PLACE, C_PLACE + 1, C_MAT, C_MAT + 2, C_FSN, C_KW}
    if C_GENDER is not None:
        label_wide.add(C_GENDER)
    max_col = (C_KW + 18) if is_monthly else (C_FSN + 18)
    for c_idx in range(1, max_col):
        col_l = get_column_letter(c_idx)
        if c_idx in spacer_cols:
            ws.column_dimensions[col_l].width = 3.5
        elif c_idx == C_FSN + 1:
            ws.column_dimensions[col_l].width = 20
        elif c_idx == C_FSN + 2:
            ws.column_dimensions[col_l].width = 40
        elif is_monthly and c_idx == C_KW + 2:
            ws.column_dimensions[col_l].width = 34
        elif c_idx in label_wide:
            ws.column_dimensions[col_l].width = 16.5
        elif c_idx in (C_DOD + 2, C_DOD + 3, C_DOD + 4):
            ws.column_dimensions[col_l].width = 15.5
        elif (
            c_idx in (C_BCG + 1, C_MAT + 1)
            or (C_GENDER is not None and c_idx == C_GENDER + 1)
            or (is_monthly and c_idx == C_KW + 1)
        ):
            ws.column_dimensions[col_l].width = 12
        else:
            ws.column_dimensions[col_l].width = 12.5


def build_report_workbook(
    brand: str,
    datasets: list[ChannelDataset],
    fsn_master_df: pd.DataFrame,
    report_type_label: str = "Weekly",
) -> Path:
    """Build a cleanly organized, 100% Excel-formulated Weekly or Monthly workbook."""
    ensure_directories()
    if not datasets:
        raise ValueError("At least one ChannelDataset is required.")

    wb = Workbook()
    default_ws = wb.active

    def _resolve_fsn_rows(ch_code: str) -> list[list[Any]]:
        return [
            [
                r["FSN ID"],
                r["Product Name"],
                resolve_fsn_portfolio_for_channel(brand, ch_code, str(r["Portfolio"]).strip()),
            ]
            for r in fsn_master_df.to_dict("records")
        ]

    if len(datasets) == 1:
        fsn_rows = _resolve_fsn_rows(datasets[0].account.channel_code)
    else:
        fsn_rows = [
            [r["FSN ID"], r["Product Name"], r["Portfolio"]]
            for r in fsn_master_df.to_dict("records")
        ]
    pal = _get_palette(brand)
    fsn_master_last = _write_dump_sheet(wb, "FSN Master", ["FSN ID", "Product Name", "Portfolio"], fsn_rows, pal=pal)

    for ds in datasets:
        ch = ds.account.channel_code
        ch_fsn_rows = _resolve_fsn_rows(ch)
        if ch_fsn_rows != fsn_rows:
            ch_sheet = f"{ch}_FSN_Master"
            ch_last = _write_dump_sheet(wb, ch_sheet, ["FSN ID", "Product Name", "Portfolio"], ch_fsn_rows, pal=pal)
        else:
            ch_sheet = "FSN Master"
            ch_last = fsn_master_last
        dumps = _populate_channel_dumps(wb, ds, ch_last, fsn_master_sheet=ch_sheet, pal=pal)
        _build_channel_wow_sheet(wb, ds, dumps, report_mode=report_type_label)

    if default_ws and default_ws.title in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb[default_ws.title]

    main_tabs = [s for s in wb.sheetnames if "WOW Auto" in s or s.endswith(" Monthly")]
    other_tabs = [s for s in wb.sheetnames if s not in main_tabs]
    wb._sheets = [wb[s] for s in main_tabs + other_tabs]

    ch_codes = "_".join(ds.account.channel_code for ds in datasets)
    d0 = datasets[0].start_date
    d1 = datasets[0].end_date
    date_tag = f"{d0.strftime('%d%b')}-{d1.strftime('%d%b%y')}"
    out_name = f"ITC_{brand}_{ch_codes}_{report_type_label}_{date_tag}.xlsx"
    out_path = EXPORTS_DIR / out_name
    wb.save(str(out_path))
    return out_path


def build_weekly_workbook(
    brand: str,
    datasets: list[ChannelDataset],
    fsn_master_df: pd.DataFrame,
    report_type_label: str = "Weekly",
) -> Path:
    """Backwards-compatible alias for building Weekly or Monthly workbooks."""
    return build_report_workbook(brand, datasets, fsn_master_df, report_type_label=report_type_label)
