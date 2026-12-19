

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd

from config import get_account
from excel_builder import ChannelDataset, build_report_workbook
from mappings import (
    load_fsn_mapping,
    load_plan_targets,
    normalize_pca_daily_df,
    normalize_pla_daily_df,
    normalize_pla_fsn_df,
    normalize_pla_keyword_df,
    normalize_pla_placement_df,
    read_flipkart_report_csv,
)
from reports_downloader import download_account_reports


def _audit_workbook(out_path: Path, report_mode: str) -> None:
    wb = openpyxl.load_workbook(out_path, data_only=False)
    formula_count = 0
    bad_refs: list[tuple[str, str, str]] = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    formula_count += 1
                    for err_tok in ("#REF!", "#NAME?", "#VALUE!", "#N/A", "ERR"):
                        if err_tok in v and err_tok != "IFERROR":
                            if err_tok in v.replace("IFERROR", ""):
                                bad_refs.append((sname, cell.coordinate, v))

    print(f"BUILT {out_path.name} | sheets={wb.sheetnames} | formula_cells={formula_count}", flush=True)
    if bad_refs:
        raise AssertionError(f"Broken formula tokens found: {bad_refs[:5]}")

    if report_mode.lower() == "monthly":
        main_tabs = [s for s in wb.sheetnames if s.endswith(" Monthly")]
        kw_tabs = [s for s in wb.sheetnames if s.endswith("_PLA_KW")]
        assert main_tabs, f"Expected '* Monthly' sheet, got {wb.sheetnames}"
        assert kw_tabs, f"Expected '*_PLA_KW' dump sheet, got {wb.sheetnames}"
        for st in main_tabs:
            ws = wb[st]
            assert ws["DP1"].value == "KW Perf - Portfolio (PLA Only)", (
                f"Expected DP1 KW banner in {st}, got {ws['DP1'].value!r}"
            )


def run_brand_e2e(
    brand: str,
    channels: list[str],
    sd: date,
    ed: date,
    report_mode: str = "Weekly",
    headless: bool = False,
) -> Path:
    is_monthly = report_mode.lower() == "monthly"
    fsn_df = load_fsn_mapping(brand)
    fsn_lookup = {
        str(r["FSN ID"]).strip().upper(): str(r["Portfolio"]).strip()
        for _, r in fsn_df.iterrows()
        if str(r["FSN ID"]).strip()
    }
    datasets: list[ChannelDataset] = []
    for ch in channels:
        acc = get_account(brand, ch)
        res = download_account_reports(
            acc,
            sd,
            ed,
            include_keywords=is_monthly,
            headless=headless,
            progress_cb=lambda m: print("[DL]", m, flush=True),
        )

        def _df(k: str) -> pd.DataFrame:
            p = res.files.get(k)
            if not p or not p.exists():
                return pd.DataFrame()
            _, df = read_flipkart_report_csv(p)
            return df

        pla_fsn_df, unmapped = normalize_pla_fsn_df(_df("pla_fsn"), brand, fsn_lookup)
        pla_daily_df = normalize_pla_daily_df(_df("pla_daily"), brand)
        pla_place_df = normalize_pla_placement_df(_df("pla_placement"), brand)
        pca_daily_df = normalize_pca_daily_df(_df("pca_daily"), brand)
        pla_kw_df = normalize_pla_keyword_df(_df("pla_keyword"), brand) if is_monthly else None

        kw_cnt = len(pla_kw_df) if pla_kw_df is not None else 0
        print(
            f"  [{brand} {acc.channel_code}] FSN={len(pla_fsn_df)} Daily={len(pla_daily_df)} "
            f"Place={len(pla_place_df)} PCA_Daily={len(pca_daily_df)} KW={kw_cnt} Unmapped_FSNs={len(unmapped)}",
            flush=True,
        )
        print("    PLA FSN Portfolio Spend:", pla_fsn_df.groupby("Portfolio")["Spends"].sum().to_dict(), flush=True)
        if pla_kw_df is not None and not pla_kw_df.empty:
            top3 = (
                pla_kw_df.groupby(["Portfolio", "Intent", "KW"], as_index=False)["Spends"]
                .sum()
                .sort_values("Spends", ascending=False)
                .head(5)
                .to_dict("records")
            )
            print("    PLA Top Keywords:", top3, flush=True)

        datasets.append(
            ChannelDataset(
                account=acc,
                start_date=sd,
                end_date=ed,
                pla_fsn_df=pla_fsn_df,
                pla_daily_df=pla_daily_df,
                pla_place_df=pla_place_df,
                pca_daily_df=pca_daily_df,
                plan_targets=load_plan_targets(brand, acc.channel_code, ed.strftime("%Y-%m")),
                unmapped_fsns=unmapped,
                pla_kw_df=pla_kw_df,
            )
        )

    out_path = build_report_workbook(brand, datasets, fsn_df, report_type_label=report_mode)
    _audit_workbook(out_path, report_mode)
    return out_path


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--brand", default="Savlon")
    parser.add_argument("--channels", nargs="+", default=["National", "Minutes"])
    parser.add_argument("--start", default="2026-11-01")
    parser.add_argument("--end", default="2026-11-30")
    parser.add_argument("--mode", default="Monthly", choices=["Weekly", "Monthly"])
    parser.add_argument("--headless", action="store_true")
    args = parser.parse_args()

    run_brand_e2e(
        args.brand,
        args.channels,
        date.fromisoformat(args.start),
        date.fromisoformat(args.end),
        report_mode=args.mode,
        headless=args.headless,
    )
