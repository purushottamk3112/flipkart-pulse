

from __future__ import annotations

import compileall
import io
import re
import sys
import tomllib
import unittest
from datetime import date
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent.parent
if str(PROJECT_DIR) not in sys.path:
    sys.path.insert(0, str(PROJECT_DIR))

import openpyxl
import pandas as pd

import config
import excel_builder
import iris_analyzer
import iris_downloader
import iris_excel
import mappings


class StudioCompileAndSecurityTests(unittest.TestCase):
    def test_all_python_modules_compile_cleanly(self) -> None:
        ok = compileall.compile_dir(str(PROJECT_DIR), maxlevels=1, quiet=1)
        self.assertTrue(ok, "All FlipPulse Studio Python modules must compile without syntax errors.")

    def test_streamlit_config_enforces_local_security(self) -> None:
        cfg_path = PROJECT_DIR / ".streamlit" / "config.toml"
        self.assertTrue(cfg_path.exists(), ".streamlit/config.toml must exist")
        parsed = tomllib.loads(cfg_path.read_text(encoding="utf-8"))
        srv = parsed.get("server", {})
        self.assertEqual(srv.get("address"), "127.0.0.1")
        self.assertTrue(srv.get("enableXsrfProtection"))
        self.assertEqual(srv.get("allowedHosts"), ["127.0.0.1", "localhost"])
        self.assertFalse(parsed.get("browser", {}).get("gatherUsageStats", True))

    def test_gitignore_excludes_sensitive_local_data(self) -> None:
        gi_path = PROJECT_DIR / ".gitignore"
        self.assertTrue(gi_path.exists(), ".gitignore must exist")
        lines = {ln.strip() for ln in gi_path.read_text(encoding="utf-8").splitlines() if ln.strip()}
        for required in ("data/", "exports/", ".env", "*.xlsx", ".venv/"):
            self.assertIn(required, lines)

    def test_no_unsafe_execution_primitives_in_studio_code(self) -> None:
        for py_file in PROJECT_DIR.glob("*.py"):
            text = py_file.read_text(encoding="utf-8")
            self.assertNotRegex(text, r"\b(eval|exec|pickle\.loads)\s*\(", f"Unsafe call in {py_file.name}")
            self.assertNotIn("shell=True", text, f"shell=True forbidden in {py_file.name}")
            self.assertNotIn("verify=False", text, f"verify=False forbidden in {py_file.name}")

    def test_upload_rejects_oversized_files(self) -> None:
        # Must fail (ValueError) before trying to parse >10 MB untrusted uploads
        oversized = b"FSN ID,Portfolio\n" + (b"FSN123,Soap\n" * 1_000_000)  # >10 MB
        self.assertGreater(len(oversized), 10 * 1024 * 1024)
        with self.assertRaises(ValueError):
            mappings.parse_uploaded_fsn_mapping("huge.csv", oversized)


class StudioHealthAndReportInvariantsTests(unittest.TestCase):
    def test_brand_registry_and_fsn_masters_healthy(self) -> None:
        brands = config.get_brands()
        self.assertEqual(brands, ["Nimyle", "Fiama", "Savlon", "Vivel", "Engage"])
        for b in brands:
            accounts = config.get_accounts_for_brand(b)
            self.assertGreaterEqual(len(accounts), 2)
            df = mappings.load_fsn_mapping(b)
            self.assertFalse(df.empty, f"{b} FSN master should have seeded entries")

        # Per-channel portfolio hygiene checks across brands
        self.assertNotIn("JHM BW", config.get_portfolios_for_channel("Fiama", "FKQ"))
        self.assertIn("JHM BW", config.get_portfolios_for_channel("Fiama", "FKN"))
        self.assertEqual(config.get_portfolios_for_channel("Savlon", "FKQ"), ["ASL", "HW 1300", "HW 650", "Soap", "Wipes", "Spray"])
        self.assertEqual(config.get_portfolios_for_channel("Savlon", "FKN"), ["ASL", "HW", "Acne BW", "Melanin BW", "Soap"])
        self.assertNotIn("1500ml Refill BW", config.get_portfolios_for_channel("Vivel", "FKQ"))
        self.assertNotIn("400ml Refill BW", config.get_portfolios_for_channel("Vivel", "FKN"))
        self.assertNotIn("200ml Bottle-Ghar", config.get_portfolios_for_channel("Vivel", "FKN"))
        self.assertNotIn("New EDP", config.get_portfolios_for_channel("Engage", "FKQ"))
        self.assertIn("New EDP", config.get_portfolios_for_channel("Engage", "FKN"))

    def test_savlon_weekly_and_national_portfolio_rules(self) -> None:
        # FKQ Minutes splits HW 1300 vs HW 650 and separates Spray from Wipes
        self.assertEqual(
            mappings.map_portfolio_from_campaign("Savlon", "FKQ_SOK_Savlon_Savlon Hand Wash_Hand Wash_PLA_KT_G_NA_TOS-ROS_Exact_HSV_PAN_1300ml-SP_BAU_MAEN", channel_code="FKQ"),
            "HW 1300",
        )
        self.assertEqual(
            mappings.map_portfolio_from_campaign("Savlon", "FKQ_SOK_Savlon_Savlon Hand Wash_Hand Wash_PLA_Auto_G_NA_ALL_Auto_NA_PAN_650ML-SP_BAU_MAEN", channel_code="FKQ"),
            "HW 650",
        )
        self.assertEqual(
            mappings.map_portfolio_from_campaign("Savlon", "FKQ_SOK_Savlon_Wipes_Wipes_PLA_KT_B_NA_TOS-ROS_Exact_HSV_PAN_NA_BAU_MAEN", channel_code="FKQ"),
            "Wipes",
        )
        # FKN National groups Hand Wash as HW and splits Acne BW vs Melanin BW
        self.assertEqual(
            mappings.map_portfolio_from_campaign("Savlon", "FKN_SOK_Savlon_Savlon Hand Wash_Hand Wash_PLA_Auto_G_NA_ALL_Auto_NA_PAN_NA_BAU_MAEN", channel_code="FKN"),
            "HW",
        )
        self.assertEqual(
            mappings.map_portfolio_from_campaign("Savlon", "FKN_SOK_Savlon_Savlon Body Wash_New Body Wash_PLA_Auto_G_NA_PP_Auto_NA_PAN_Acne_BAU_MAEN", channel_code="FKN"),
            "Acne BW",
        )
        self.assertEqual(
            mappings.map_portfolio_from_campaign("Savlon", "FKN_SOK_Savlon_Savlon Body Wash_New Body Wash_PLA_KT_G_NA_TOB-ROB_Phrase_HSV_PAN_Melanin_BAU_MAEN", channel_code="FKN"),
            "Melanin BW",
        )
        # Channel-resolved FSN master maps 1.3L Handwash to HW 1300 in FKQ and HW in FKN, and Spray in FKQ
        savlon_df = mappings.load_fsn_mapping("Savlon")
        fkq_map = dict(zip(mappings.resolve_fsn_df_for_channel(savlon_df, "Savlon", "FKQ")["FSN ID"], mappings.resolve_fsn_df_for_channel(savlon_df, "Savlon", "FKQ")["Portfolio"]))
        fkn_map = dict(zip(mappings.resolve_fsn_df_for_channel(savlon_df, "Savlon", "FKN")["FSN ID"], mappings.resolve_fsn_df_for_channel(savlon_df, "Savlon", "FKN")["Portfolio"]))
        self.assertEqual(fkq_map["HWSFQY6FNQZRQTJ9"], "HW 1300")
        self.assertEqual(fkq_map["HWSF9Z35JGBYJZK3"], "HW 650")
        self.assertEqual(fkq_map["ANSFQTAMVHNGGXHH"], "Spray")
        self.assertEqual(fkq_map["HWSGRMBGFDWUV43S"], "HW 650")
        self.assertEqual(fkn_map["HWSFQY6FNQZRQTJ9"], "HW")
        self.assertEqual(fkn_map["BWSHM2C54AGYE4PX"], "Acne BW")
        self.assertEqual(fkn_map["BWSHMKYKHHAKQ5TA"], "Melanin BW")
        self.assertEqual(fkn_map["SOPHN5UWF9SZCZMR"], "Soap")

    def test_engage_campaign_rules_and_top_overall_layout(self) -> None:
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "FKQ_SOK_Engage_Perfume EDP_New EDP_PLA_KT_B"), "New EDP")
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "FKQ_SOK_Engage_Perfume EDP_Old EDP_PLA_Auto_G"), "Old EDP")
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "FKN_SOK_Engage_EDT_Lamante EDT_PLA_Auto_G"), "Lamante")
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "Travel_mn_window_g_exact"), "Travel EDP")
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "FKQ_SOK_Engage_Mass Gifting_Vibes_PLA_KT_G"), "Vibes")
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "FKQ_SOK_Engage_Roll On_Roll On_PLA_KT_B"), "Roll On")
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "Mini Deo Experiment_CartPage"), "Deo")
        self.assertEqual(mappings.map_portfolio_from_campaign("Engage", "FKQ_SOK_Engage_Perfume Spray_Perfume Spray_PLA"), "Perfume Spray")

        # Verify Overall appears ABOVE per-portfolio blocks in Weekly & Monthly sheets,
        # and Fiama Minutes excludes 'JHM BW' everywhere.
        acc = config.get_account("Fiama", "Minutes")
        fsn_df = pd.DataFrame([
            {"Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Fiama_Soap_PLA_KT_G", "Ad Group ID": "a1", "AdGroup Name": "ag", "FSN ID": "SOPFZC384NZRPDWP", "Product Name": "Fiama Soap", "Portfolio": "Soap", "Intent": "Generic", "Fallback Used": "No", "Spends": 500.0, "Impressions": 1000, "Clicks": 50, "Orders": 5, "Revenue": 1500.0, "Direct Units": 5, "Indirect Units": 0, "Direct Revenue": 1500.0, "Indirect Revenue": 0.0}
        ])
        daily_df = pd.DataFrame([
            {"Date": "2026-11-01", "Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Fiama_Soap_PLA_KT_G", "Portfolio": "Soap", "Intent": "Generic", "Spends": 500.0, "Impressions": 1000, "Clicks": 50, "Orders": 5, "Revenue": 1500.0}
        ])
        place_df = pd.DataFrame([
            {"Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Fiama_Soap_PLA_KT_G", "Raw Placement": "Top of Search", "Placement": "Top of Search", "Portfolio": "Soap", "Intent": "Generic", "Spends": 500.0, "Impressions": 1000, "Clicks": 50, "Orders": 5, "Revenue": 1500.0}
        ])
        pca_df = pd.DataFrame(columns=["Date", "Campaign ID", "Campaign Name", "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue"])
        master_df = mappings.load_fsn_mapping("Fiama")

        for mode, sheet_name in (("Weekly", "FKQ WOW Auto"), ("Monthly", "FKQ Monthly")):
            ds = excel_builder.ChannelDataset(
                account=acc,
                start_date=date(2026, 11, 1),
                end_date=date(2026, 11, 7) if mode == "Weekly" else date(2026, 11, 30),
                pla_fsn_df=fsn_df,
                pla_daily_df=daily_df,
                pla_place_df=place_df,
                pca_daily_df=pca_df,
                plan_targets={},
                unmapped_fsns=[],
                pla_kw_df=pd.DataFrame(columns=["Campaign ID", "Campaign Name", "AdGroup ID", "KW", "Match Type", "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue"]) if mode == "Monthly" else None,
            )
            out_path = excel_builder.build_report_workbook("Fiama", [ds], master_df, report_type_label=mode)
            try:
                wb = openpyxl.load_workbook(out_path, data_only=False)
                ws = wb[sheet_name]
                # Intent Overall banner at row 3 col 43 (C_BCG + 1), Intent Perf banner below it
                self.assertIn("Performance Overall (Intent)", str(ws.cell(3, 43).value))
                intent_port_row = next(r for r in range(4, 30) if "Intent Perf" in str(ws.cell(r, 42).value))
                self.assertGreater(intent_port_row, 8)
                # Placement Overall banner at row 3 col 62 (C_PLACE + 1), Placement Perf banner below it
                self.assertIn("Performance Overall (Placement)", str(ws.cell(3, 62).value))
                place_port_row = next(r for r in range(4, 30) if "Placement Perf" in str(ws.cell(r, 61).value))
                self.assertGreater(place_port_row, 10)
                # Matrix Overall banner at row 3 col 81 (C_MAT + 1), Matrix Perf banner below it
                self.assertIn("Performance Overall (Intent x Placement)", str(ws.cell(3, 81).value))
                mat_port_row = next(r for r in range(4, 40) if "Matrix Perf" in str(ws.cell(r, 80).value))
                self.assertGreater(mat_port_row, 20)
                # Verify JHM BW is cleanly excluded from all Fiama Minutes report blocks
                for r in range(1, ws.max_row + 1):
                    for col_c in (8, 25, 42, 61, 80, 100):
                        self.assertNotIn(ws.cell(r, col_c).value, ("JHM BW", "JHM BW Total"))
            finally:
                if out_path.exists():
                    out_path.unlink()

    def test_monthly_top5_exact_case_and_pca_isolation(self) -> None:
        acc = config.get_account("Savlon", "Minutes")
        # Mixed-case keywords ('Soap' vs 'soap') plus >5 Generic keywords + Mix PCA row
        kw_rows = [
            {"Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_G", "AdGroup ID": "a1", "KW": "Soap", "Match Type": "Exact", "Portfolio": "Soap", "Intent": "Generic", "Spends": 500.0, "Impressions": 1000, "Clicks": 50, "Orders": 5, "Revenue": 1500.0},
            {"Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_G", "AdGroup ID": "a1", "KW": "soap", "Match Type": "Exact", "Portfolio": "Soap", "Intent": "Generic", "Spends": 300.0, "Impressions": 600, "Clicks": 30, "Orders": 3, "Revenue": 900.0},
        ]
        for i in range(6):
            kw_rows.append(
                {"Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_G", "AdGroup ID": "a1", "KW": f"kw_gen_{i}", "Match Type": "Phrase", "Portfolio": "Soap", "Intent": "Generic", "Spends": float(100 - i * 10), "Impressions": 200, "Clicks": 10, "Orders": 1, "Revenue": 200.0}
            )
        kw_rows.append(
            {"Campaign ID": "c2", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_B", "AdGroup ID": "a2", "KW": "savlon soap", "Match Type": "Exact", "Portfolio": "Soap", "Intent": "Brand", "Spends": 400.0, "Impressions": 800, "Clicks": 40, "Orders": 4, "Revenue": 1200.0}
        )
        kw_rows.append(
            {"Campaign ID": "c3", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_C", "AdGroup ID": "a3", "KW": "dettol soap", "Match Type": "Exact", "Portfolio": "Soap", "Intent": "Comp", "Spends": 250.0, "Impressions": 500, "Clicks": 25, "Orders": 2, "Revenue": 600.0}
        )

        fsn_df = pd.DataFrame([
            {"Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_G", "Ad Group ID": "a1", "AdGroup Name": "ag", "FSN ID": "SAVFSN1", "Product Name": "Savlon Soap", "Portfolio": "Soap", "Intent": "Generic", "Fallback Used": "No", "Spends": 1200.0, "Impressions": 5000, "Clicks": 150, "Orders": 20, "Revenue": 4000.0, "Direct Units": 15, "Indirect Units": 5, "Direct Revenue": 3000.0, "Indirect Revenue": 1000.0}
        ])
        daily_df = pd.DataFrame([
            {"Date": "2026-11-01", "Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_G", "Portfolio": "Soap", "Intent": "Generic", "Spends": 1200.0, "Impressions": 5000, "Clicks": 150, "Orders": 20, "Revenue": 4000.0}
        ])
        place_df = pd.DataFrame([
            {"Campaign ID": "c1", "Campaign Name": "FKQ_SOK_Savlon_Soap_PLA_KT_G", "Raw Placement": "Top of Search", "Placement": "Top of Search", "Portfolio": "Soap", "Intent": "Generic", "Spends": 1200.0, "Impressions": 5000, "Clicks": 150, "Orders": 20, "Revenue": 4000.0}
        ])
        # Mix PCA campaign mapped as "PCA" must stay strictly inside PCA table ONLY!
        pca_df = pd.DataFrame([
            {"Date": "2026-11-01", "Campaign ID": "p1", "Campaign Name": "FKQ_SOK_Savlon_Mix_PCA", "Portfolio": "PCA", "Intent": "Generic", "Spends": 999.0, "Impressions": 3000, "Clicks": 40, "Orders": 5, "Revenue": 1500.0}
        ])

        ds = excel_builder.ChannelDataset(
            account=acc,
            start_date=date(2026, 11, 1),
            end_date=date(2026, 11, 30),
            pla_fsn_df=fsn_df,
            pla_daily_df=daily_df,
            pla_place_df=place_df,
            pca_daily_df=pca_df,
            plan_targets={},
            unmapped_fsns=[],
            pla_kw_df=pd.DataFrame(kw_rows),
        )
        master_df = mappings.load_fsn_mapping("Savlon")
        out_path = excel_builder.build_report_workbook("Savlon", [ds], master_df, report_type_label="Monthly")
        try:
            wb = openpyxl.load_workbook(out_path, data_only=False)
            ws = wb["FKQ Monthly"]
            # Check Top-5 Generic kept exact 'Soap' and 'soap' as separate rows (not merged) using SUMPRODUCT + EXACT
            kws_found = []
            for r in range(5, ws.max_row + 1):
                kw_val = ws.cell(r, 122).value
                if kw_val is not None:
                    kws_found.append(kw_val)
                    self.assertIn("EXACT", str(ws.cell(r, 123).value))
            self.assertIn("Soap", kws_found)
            self.assertIn("soap", kws_found)
            # Total Generic KWs capped at 5
            generic_rows = [k for k in kws_found if k in ("Soap", "soap") or k.startswith("kw_gen_")]
            self.assertEqual(len(generic_rows), 5)

            # Check ZERO 'PCA' portfolio leakage in PLA/Week/Intent/Placement/Matrix/FSN/KW
            for col_c in (25, 42, 61, 80, 100, 120):
                for r in range(1, ws.max_row + 1):
                    self.assertNotIn(ws.cell(r, col_c).value, ("PCA", "PCA Total"))
            # Check 'PCA' does not appear in Plan Target (rows 5..10)
            for r in range(5, 11):
                self.assertNotEqual(ws.cell(r, 8).value, "PCA")
        finally:
            if out_path.exists():
                out_path.unlink()

    def test_engage_gender_mapping_and_workbook_theme_and_gender_perf(self) -> None:
        # 1. Verify campaign -> Gender mapping rules (_wn-ux_ checked before _ux_)
        self.assertEqual(
            mappings.map_gender_from_campaign("FKQ_SOK_Engage_Deo_Deo_PLA_KT_B_Wn-Ux_TOS-ROS"),
            "Women",
        )
        self.assertEqual(
            mappings.map_gender_from_campaign("FKQ_SOK_Engage_EDT_Lamante EDT_PLA_KT_B_Wn_TOS-ROS"),
            "Women",
        )
        self.assertEqual(
            mappings.map_gender_from_campaign("FKQ_SOK_Engage_Roll On_Roll On_PLA_KT_B_Mn_ROS-ROB"),
            "Men",
        )
        self.assertEqual(
            mappings.map_gender_from_campaign("FKQ_SOK_Engage_Premium Gifting_Lamante EDP_PLA_KT_B_Ux_TOS"),
            "Unisex",
        )
        self.assertEqual(mappings.map_gender_from_campaign("Mini Deo Experiment_CartPage"), "Other")

        # 2. Verify Engage Monthly & Weekly workbook layout, Gender Perf formulas, and #A02B93/#782170 palette
        acc = config.get_account("Engage", "Minutes")
        pla_fsn_raw = pd.DataFrame([
            {
                "Campaign ID": "C1",
                "Campaign Name": "FKQ_SOK_Engage_Deo_Deo_PLA_KT_B_Mn_TOS",
                "Ad Group ID": "A1",
                "AdGroup Name": "Deo",
                "FSN ID": "DEOF1",
                "Product Name": "Engage Deo Men",
                "Ad Spend": 100.0,
                "Views": 1000,
                "Actions": 20,
                "Units Sold (Direct)": 2,
                "Units Sold (Indirect)": 1,
                "Direct Revenue": 400.0,
                "Indirect Revenue": 200.0,
            },
            {
                "Campaign ID": "C2",
                "Campaign Name": "FKQ_SOK_Engage_Deo_Deo_PLA_KT_B_Wn-Ux_TOS",
                "Ad Group ID": "A2",
                "AdGroup Name": "Deo",
                "FSN ID": "DEOF2",
                "Product Name": "Engage Deo Women",
                "Ad Spend": 200.0,
                "Views": 2000,
                "Actions": 40,
                "Units Sold (Direct)": 4,
                "Units Sold (Indirect)": 0,
                "Direct Revenue": 800.0,
                "Indirect Revenue": 0.0,
            },
            {
                "Campaign ID": "C3",
                "Campaign Name": "FKQ_SOK_Engage_EDT_Lamante EDT_PLA_KT_G_Ux_TOS",
                "Ad Group ID": "A3",
                "AdGroup Name": "Lamante",
                "FSN ID": "PERF1",
                "Product Name": "Engage Lamante Unisex",
                "Ad Spend": 300.0,
                "Views": 3000,
                "Actions": 60,
                "Units Sold (Direct)": 6,
                "Units Sold (Indirect)": 0,
                "Direct Revenue": 1200.0,
                "Indirect Revenue": 0.0,
            },
        ])
        fsn_df, unm = mappings.normalize_pla_fsn_df(
            pla_fsn_raw,
            "Engage",
            {"DEOF1": "Deo", "DEOF2": "Deo", "PERF1": "Lamante"},
            channel_code="FKQ",
        )
        self.assertEqual(unm, [])
        self.assertEqual(fsn_df["Gender"].tolist(), ["Men", "Women", "Unisex"])

        pla_daily = pd.DataFrame([
            {
                "Date": "2026-11-10", "Campaign ID": "C1", "Campaign Name": "FKQ_SOK_Engage_Deo_Deo_PLA_KT_B_Mn_TOS",
                "Portfolio": "Deo", "Intent": "Brand", "Gender": "Men",
                "Spends": 100.0, "Impressions": 1000, "Clicks": 20, "Orders": 3, "Revenue": 600.0,
            },
        ])
        pla_place = pd.DataFrame([
            {
                "Campaign ID": "C1", "Campaign Name": "FKQ_SOK_Engage_Deo_Deo_PLA_KT_B_Mn_TOS",
                "Raw Placement": "Top of Search", "Placement": "Top of Search", "Portfolio": "Deo", "Intent": "Brand",
                "Spends": 100.0, "Impressions": 1000, "Clicks": 20, "Orders": 3, "Revenue": 600.0,
            },
        ])
        pca_daily = pd.DataFrame(columns=["Date", "Campaign ID", "Campaign Name", "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue"])
        pla_kw = pd.DataFrame([
            {
                "Campaign ID": "C1", "Campaign Name": "FKQ_SOK_Engage_Deo_Deo_PLA_KT_B_Mn_TOS",
                "AdGroup ID": "A1", "KW": "engage deo", "Match Type": "Exact",
                "Portfolio": "Deo", "Intent": "Brand",
                "Spends": 100.0, "Impressions": 1000, "Clicks": 20, "Orders": 3, "Revenue": 600.0,
            },
        ])
        fsn_master = pd.DataFrame([
            {"FSN ID": "DEOF1", "Product Name": "Engage Deo Men", "Portfolio": "Deo"},
            {"FSN ID": "DEOF2", "Product Name": "Engage Deo Women", "Portfolio": "Deo"},
            {"FSN ID": "PERF1", "Product Name": "Engage Lamante Unisex", "Portfolio": "Lamante"},
        ])
        ds = excel_builder.ChannelDataset(
            account=acc,
            start_date=date(2026, 11, 1),
            end_date=date(2026, 11, 30),
            pla_fsn_df=fsn_df,
            pla_daily_df=pla_daily,
            pla_place_df=pla_place,
            pca_daily_df=pca_daily,
            plan_targets={},
            unmapped_fsns=[],
            pla_kw_df=pla_kw,
        )
        out_path = excel_builder.build_report_workbook("Engage", [ds], fsn_master, report_type_label="Monthly")
        try:
            wb = openpyxl.load_workbook(out_path, data_only=False)
            ws = wb["FKQ Monthly"]
            # Palette checks: #A02B93 headings, #782170 rest (headers/subtotals/totals)
            self.assertEqual(ws.cell(1, 1).fill.start_color.rgb[-6:], "A02B93")
            self.assertEqual(ws.cell(3, 100).fill.start_color.rgb[-6:], "A02B93")
            self.assertEqual(ws.cell(4, 100).fill.start_color.rgb[-6:], "782170")
            self.assertEqual(ws.cell(6, 1).fill.start_color.rgb[-6:], "782170")
            self.assertEqual(wb["FKQ_PLA_FSN"].cell(1, 1).fill.start_color.rgb[-6:], "782170")

            # Gender Perf banner at col 100, FSN at col 119, KW at col 139
            self.assertIn("Gender Perf", str(ws.cell(1, 100).value))
            self.assertIn("Performance Overall (Gender)", str(ws.cell(3, 100).value))
            self.assertEqual(ws.cell(5, 100).value, "Overall")
            self.assertEqual(ws.cell(5, 101).value, "Men")
            self.assertIn("$S$2:$S$", str(ws.cell(5, 102).value))
            self.assertEqual(ws.cell(8, 100).value, "Overall Total")
            self.assertEqual(ws.cell(8, 100).fill.start_color.rgb[-6:], "782170")
            self.assertIn("FSN Perf", str(ws.cell(1, 119).value))
            self.assertIn("KW Perf", str(ws.cell(1, 139).value))

            # Verify Gender formula in FKQ_PLA_FSN Col S checks _wn-ux_ before _ux_
            gen_formula = str(wb["FKQ_PLA_FSN"].cell(2, 19).value)
            self.assertIn("_wn-ux_", gen_formula)
            self.assertLess(gen_formula.index("_wn-ux_"), gen_formula.index("_ux_"))

            # Find Gender Perf per-portfolio section, subtotal & Grand Total
            g_col_vals = [ws.cell(r, 100).value for r in range(1, ws.max_row + 1)]
            self.assertIn("Deo Total", g_col_vals)
            self.assertIn("Grand Total", g_col_vals)
            gt_row = next(r for r in range(10, ws.max_row + 1) if ws.cell(r, 100).value == "Grand Total")
            self.assertEqual(ws.cell(gt_row, 100).fill.start_color.rgb[-6:], "782170")
            deo_tot_row = next(r for r in range(10, ws.max_row + 1) if ws.cell(r, 100).value == "Deo Total")
            self.assertEqual(ws.cell(deo_tot_row, 100).fill.start_color.rgb[-6:], "782170")
        finally:
            if out_path.exists():
                out_path.unlink()

    def test_non_engage_keeps_navy_palette_and_no_gender_column_shift(self) -> None:
        acc = config.get_account("Fiama", "National")
        fsn_df = pd.DataFrame([
            {
                "Campaign ID": "C1", "Campaign Name": "FKN_SOK_Fiama_DW_DW_PLA_B_X",
                "Ad Group ID": "A1", "AdGroup Name": "AG", "FSN ID": "FSN1", "Product Name": "Body Wash",
                "Portfolio": "Body Wash", "Intent": "Brand", "Gender": "Other",
                "Spends": 100.0, "Impressions": 1000, "Clicks": 10, "Orders": 1, "Revenue": 200.0,
                "Direct Units": 1, "Indirect Units": 0, "Direct Revenue": 200.0, "Indirect Revenue": 0.0,
            }
        ])
        pla_daily = pd.DataFrame([
            {
                "Date": "2026-11-10", "Campaign ID": "C1", "Campaign Name": "FKN_SOK_Fiama_DW_DW_PLA_B_X",
                "Portfolio": "Body Wash", "Intent": "Brand", "Gender": "Other",
                "Spends": 100.0, "Impressions": 1000, "Clicks": 10, "Orders": 1, "Revenue": 200.0,
            }
        ])
        pla_place = pd.DataFrame([
            {
                "Campaign ID": "C1", "Campaign Name": "FKN_SOK_Fiama_DW_DW_PLA_B_X",
                "Raw Placement": "Top of Search", "Placement": "Top of Search", "Portfolio": "Body Wash", "Intent": "Brand",
                "Spends": 100.0, "Impressions": 1000, "Clicks": 10, "Orders": 1, "Revenue": 200.0,
            }
        ])
        pca_daily = pd.DataFrame(columns=["Date", "Campaign ID", "Campaign Name", "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue"])
        fsn_master = pd.DataFrame([{"FSN ID": "FSN1", "Product Name": "Body Wash", "Portfolio": "Body Wash"}])
        ds = excel_builder.ChannelDataset(
            account=acc, start_date=date(2026, 11, 1), end_date=date(2026, 11, 30),
            pla_fsn_df=fsn_df, pla_daily_df=pla_daily, pla_place_df=pla_place,
            pca_daily_df=pca_daily, plan_targets={}, unmapped_fsns=[],
        )
        out_path = excel_builder.build_report_workbook("Fiama", [ds], fsn_master, report_type_label="Weekly")
        try:
            wb = openpyxl.load_workbook(out_path, data_only=False)
            ws = wb["FKN WOW Auto"]
            self.assertEqual(ws.cell(1, 1).fill.start_color.rgb[-6:], "B4C6E7")
            self.assertEqual(ws.cell(6, 1).fill.start_color.rgb[-6:], "002060")
            self.assertIn("FSN Perf", str(ws.cell(1, 100).value))
        finally:
            if out_path.exists():
                out_path.unlink()

    def test_iris_keyword_analysis_competitor_dominance_and_excel_export(self) -> None:
        # 1. Verify brand seed keyword collection & offline CSV upload parser
        seeds = iris_downloader.collect_brand_seed_keywords("Nimyle", channel_scope="Minutes")
        self.assertIn("floor cleaner", seeds)
        self.assertIn("phenyl", seeds)

        csv_bytes = (
            b"Keyword,Volume,Organic SOV,Ads SOV,Ads CTR,Ads CPC,Top Ranked Organic Product,Top Ranked PLA Product,Top Clicked Organic Product,Top Clicked PLA Product\n"
            b"floor cleaner,70024,4.84%,17.86%,2.01%,23.45,Flipkart Supermart Natural Floor Disinfectant,Beco Pure & Natural Floor Cleaner,Flipkart Supermart Jasmine,Flipkart Supermart Jasmine\n"
            b"nimyle,10079,39.59%,8.31%,6.04%,18.90,Nimyle Floor Cleaner - Pine,NIRMOYA WHITE PHENYL NEEM,Nimyle Citro,Nimyle Floor Cleaner - Pine\n"
            b"surf excel powder,370693,0%,0.48%,0.36%,19.50,Surf excel Easy Wash,Surf excel Matic,Surf excel Easy Wash,Ghadi Detergent\n"
        )
        parsed = iris_downloader.parse_uploaded_iris_keywords("iris_nimyle.csv", csv_bytes)
        self.assertEqual(len(parsed), 3)
        self.assertAlmostEqual(parsed[0]["organic_sov"], 0.0484, places=4)
        self.assertAlmostEqual(parsed[0]["ads_sov"], 0.1786, places=4)

        snap = iris_downloader.IrisSnapshot(
            brand="Nimyle",
            channel_scope="Both",
            marketplace="all",
            category="householdsuppliesandconsummables",
            start_date="2026-11-08",
            end_date="2026-12-05",
            granularity="WEEK",
            fetched_at="2026-12-18T13:00:00",
            date_bounds={"DAILY": ("2026-10-14", "2026-12-12"), "WEEKLY": ("2026-06-21", "2026-11-29")},
            keywords=parsed,
            discovery_series=[],
            ads_organic_series=[],
            fsn_funnel=[
                {"fsn_id": "BCRGUTZNNRHGYVJJ", "product_name": "Nimyle Floor Cleaner - Neem", "ppv": 1000, "atc": 500, "atc_rate": 0.5, "cvr": 0.3, "units": 300, "revenue": 30000.0},
            ],
        )

        # Relevant filter drops surf excel powder while preserving nimyle & floor cleaner
        kw_df, comp_df, kpis = iris_analyzer.build_iris_keyword_analysis(snap, relevant_only=True)
        self.assertNotIn("surf excel powder", kw_df["Keyword"].str.lower().tolist())
        self.assertIn("floor cleaner", kw_df["Keyword"].str.lower().tolist())
        nimyle_row = kw_df[kw_df["Keyword"].str.lower() == "nimyle"].iloc[0]
        self.assertTrue(nimyle_row["Action Recommendation"].startswith("Defend Brand Term"))
        self.assertFalse(comp_df.empty)
        self.assertGreater(kpis["weighted_organic_sov_pct"], 0)

        # Build Iris Excel export and verify sheets & charts
        xl_path = iris_excel.build_iris_workbook(snap, kw_df, comp_df, kpis)
        try:
            wb = openpyxl.load_workbook(xl_path)
            self.assertEqual(
                wb.sheetnames,
                ["Executive Summary", "Keyword SOV & CVR", "Competitor Dominance", "FSN Funnel (IRIS)"],
            )
            self.assertEqual(len(wb["Executive Summary"]._charts), 1)
            self.assertEqual(len(wb["Competitor Dominance"]._charts), 1)
        finally:
            if xl_path.exists():
                xl_path.unlink()


if __name__ == "__main__":
    unittest.main()
