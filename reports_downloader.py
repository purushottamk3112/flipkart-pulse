

from __future__ import annotations

import shutil
import time
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable
from urllib.parse import urlparse

from playwright.sync_api import Page, sync_playwright

from config import (
    BROWSER_PROFILE_DIR,
    RAW_DOWNLOADS_DIR,
    SOURCE_MONITOR_PROFILE_DIR,
    AccountConfig,
    ensure_directories,
)


class AuthenticationRequiredError(RuntimeError):
    """Raised when Flipkart Ads requires login."""


@dataclass
class DownloadedReportSet:
    account: AccountConfig
    start_date: date
    end_date: date
    output_dir: Path
    files: dict[str, Path]  # keys: pla_fsn, pla_daily, pla_placement, pca_daily, pca_placement, pla_keyword, pca_keyword


_AUTH_MARKERS = ("login", "signin", "sign-in", "auth", "otp", "sso", "oauth")
_IGNORE_CACHE_DIRS = {
    "Cache",
    "Code Cache",
    "GPUCache",
    "GrShaderCache",
    "ShaderCache",
    "DawnGraphiteCache",
    "DawnWebGPUCache",
    "component_crx_cache",
    "extensions_crx_cache",
    "Crashpad",
}


def _cookie_file(profile_dir: Path) -> Path | None:
    for rel in ("Default/Network/Cookies", "Default/Cookies"):
        p = profile_dir / rel
        if p.exists():
            return p
    return None


def sync_chromium_profile_from_monitor(force: bool = False) -> bool:
    """
    Copy saved Chromium session read-only from flipkart-ads-monitor if our local
    profile is missing, stale (older Cookies mtime than monitor), or force=True.
    Never writes to flipkart-ads-monitor.
    """
    ensure_directories()
    if not SOURCE_MONITOR_PROFILE_DIR.exists():
        return False

    src_cookie = _cookie_file(SOURCE_MONITOR_PROFILE_DIR)
    dst_cookie = _cookie_file(BROWSER_PROFILE_DIR)
    needs_sync = force or (dst_cookie is None)
    if not needs_sync and src_cookie is not None and dst_cookie is not None:
        if src_cookie.stat().st_mtime > dst_cookie.stat().st_mtime + 2:
            needs_sync = True

    if not needs_sync:
        return True

    def _ignore(_dir: str, names: list[str]) -> list[str]:
        return [n for n in names if n in _IGNORE_CACHE_DIRS]

    if BROWSER_PROFILE_DIR.exists() and force:
        shutil.rmtree(BROWSER_PROFILE_DIR, ignore_errors=True)
    try:
        shutil.copytree(
            SOURCE_MONITOR_PROFILE_DIR,
            BROWSER_PROFILE_DIR,
            ignore=_ignore,
            dirs_exist_ok=True,
        )
    except shutil.Error:
        # Locked files (e.g. if monitor's Chromium is running) shouldn't crash if Cookies exist
        return _cookie_file(BROWSER_PROFILE_DIR) is not None
    return True


def _is_login_url(url: str) -> bool:
    parsed = urlparse(url or "")
    combined = f"{parsed.netloc}{parsed.path}".lower()
    return any(m in combined for m in _AUTH_MARKERS)


def _wait_for_no_overlay(page: Page, timeout_ms: int = 8000) -> None:
    """Dismiss any FTUE/onboarding popups and wait for blocking overlays to clear."""
    for _ in range(3):
        try:
            for txt in ("Done!", "Got it", "Skip"):
                btn = page.locator(f"button:text-is('{txt}'), div:text-is('{txt}')").first
                if btn.count() > 0 and btn.is_visible():
                    btn.click(timeout=2000)
                    page.wait_for_timeout(400)
        except Exception:
            pass
        overlay = page.locator("div[class*='MouseEventsBlockingOverlay']")
        if overlay.count() == 0 or not overlay.first.is_visible():
            return
        try:
            overlay.first.wait_for(state="hidden", timeout=min(timeout_ms, 2500))
            return
        except Exception:
            pass


def _ensure_other_reports_ready(
    page: Page,
    account: AccountConfig,
    headless: bool,
    login_wait_seconds: int = 180,
) -> None:
    page.goto(account.reports_url, wait_until="domcontentloaded", timeout=30000)
    page.wait_for_timeout(3500)
    _wait_for_no_overlay(page)

    if "/error" in page.url:
        # Retry once via root/home before failing with a clear session error
        page.goto(account.reports_url, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(3500)
        _wait_for_no_overlay(page)
        if "/error" in page.url:
            raise AuthenticationRequiredError(
                f"Flipkart Ads returned /error ('Something went wrong!') for {account.account_name} ({account.account_id}). "
                "Your session cookie likely rotated/expired — click 'Sync Saved Login' (or 'Open Login Browser') in the sidebar and retry."
            )

    if _is_login_url(page.url):
        if headless:
            raise AuthenticationRequiredError(
                "Flipkart Ads session requires login. Uncheck headless mode or click 'Open Browser to Login'."
            )
        deadline = time.time() + login_wait_seconds
        while time.time() < deadline:
            if not _is_login_url(page.url) and "advertising.flipkart.com" in page.url:
                break
            page.wait_for_timeout(1500)
        if _is_login_url(page.url):
            raise AuthenticationRequiredError("Timed out waiting for manual Flipkart Ads login.")
        page.goto(account.reports_url, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(3500)

    # Ensure Other Reports tab is active
    if "/reports/others" not in page.url:
        tab = page.locator("button[role='tab']:has-text('Other Reports')")
        if tab.count() > 0:
            tab.first.click(timeout=8000)
            page.wait_for_timeout(2500)


def _navigate_calendar_to_month(page: Page, target_dt: date) -> int:
    """
    Ensure target_dt's Month+Year is visible in one of the two calendar tables.
    Returns the table index (0 or 1).
    """
    target_month = target_dt.strftime("%B")
    target_year = str(target_dt.year)
    target_ym = (target_dt.year, target_dt.month)

    month_names = {
        "January": 1, "February": 2, "March": 3, "April": 4,
        "May": 5, "June": 6, "July": 7, "August": 8,
        "September": 9, "October": 10, "November": 11, "December": 12,
    }

    for _ in range(24):
        info = page.evaluate("""() => {
            const tables = Array.from(document.querySelectorAll("table"));
            return tables.map((t, idx) => {
                const parent = t.parentElement;
                const txt = parent ? parent.innerText : "";
                const btns = parent ? Array.from(parent.querySelectorAll("button, svg, [role='button']"))
                    .map(el => {
                        const r = el.getBoundingClientRect();
                        return {x: r.left + r.width/2, y: r.top + r.height/2, w: r.width, h: r.height};
                    })
                    .filter(b => b.w > 0 && b.w < 45 && b.y < t.getBoundingClientRect().top) : [];
                return {idx, header: txt.split("\\n").slice(0, 4).join(" "), buttons: btns};
            });
        }""")
        for item in info:
            hdr = item["header"]
            if target_month in hdr and target_year in hdr:
                return int(item["idx"])

        # Determine direction from table 0's header
        if not info:
            break
        hdr0 = info[0]["header"]
        cur_ym = None
        for mname, mnum in month_names.items():
            if mname in hdr0:
                for token in hdr0.split():
                    if token.isdigit() and len(token) == 4:
                        cur_ym = (int(token), mnum)
                        break
                break
        if cur_ym is None:
            break

        # Left-most arrow on table 0 goes back; right-most arrow on last table goes forward
        if target_ym < cur_ym:
            btns = sorted(info[0]["buttons"], key=lambda b: b["x"])
            if not btns:
                break
            page.mouse.click(btns[0]["x"], btns[0]["y"])
        else:
            last_tbl = info[-1]
            btns = sorted(last_tbl["buttons"], key=lambda b: b["x"])
            if not btns:
                break
            page.mouse.click(btns[-1]["x"], btns[-1]["y"])
        page.wait_for_timeout(300)

    raise RuntimeError(f"Could not navigate Flipkart date picker to {target_month} {target_year}")


def _click_calendar_day(page: Page, table_idx: int, target_dt: date) -> None:
    """Click target_dt's non-disabled cell, avoiding leading/trailing days from adjacent months."""
    loc = page.locator("table").nth(table_idx).locator(
        f"td:not(.disabled):text-is('{target_dt.day}')"
    )
    target_cell = loc.first if target_dt.day <= 14 else loc.last
    target_cell.click(timeout=5000)


def _select_date_range(page: Page, start_dt: date, end_dt: date) -> None:
    """Open Date picker, click start_dt & end_dt across any month, click Done, and verify."""
    today = date.today()
    if start_dt > today:
        raise ValueError(f"Start date {start_dt.isoformat()} cannot be in the future (today is {today.isoformat()}).")
    effective_end = min(end_dt, today)
    if start_dt > effective_end:
        raise ValueError(f"Start date {start_dt.isoformat()} must be on or before {effective_end.isoformat()}.")

    expected_s = start_dt.strftime("%d-%b-%y")
    expected_e = effective_end.strftime("%d-%b-%y")
    date_trigger = page.locator("div:has(> div:text-is('Date')) > div").nth(1)

    for _attempt in range(2):
        date_trigger.click(timeout=5000)
        page.wait_for_timeout(500)

        t_start = _navigate_calendar_to_month(page, start_dt)
        _click_calendar_day(page, t_start, start_dt)
        page.wait_for_timeout(250)

        t_end = _navigate_calendar_to_month(page, effective_end)
        _click_calendar_day(page, t_end, effective_end)
        page.wait_for_timeout(300)

        page.locator("text='Done'").last.click(timeout=5000)
        page.wait_for_timeout(700)

        txt = date_trigger.inner_text()
        if expected_s in txt and expected_e in txt:
            return
        if start_dt == effective_end and expected_s in txt:
            return

    raise RuntimeError(
        f"Date picker did not confirm range {expected_s} - {expected_e} (got {date_trigger.inner_text()!r})"
    )


def _select_dropdown(page: Page, hdr_idx: int, option_text: str) -> None:
    _wait_for_no_overlay(page)
    headers = page.locator("div[class*='DropdownHeader']")
    headers.nth(hdr_idx).wait_for(state="visible", timeout=10000)
    headers.nth(hdr_idx).click(timeout=6000)
    page.wait_for_timeout(400)
    page.locator(f"div:text-is('{option_text}'), span:text-is('{option_text}')").last.click(timeout=6000)
    page.wait_for_timeout(450)


def _click_download_and_save(page: Page, dest_path: Path) -> Path:
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    with page.expect_download(timeout=35000) as dl_info:
        page.locator("button:has-text('Download')").click(timeout=6000)
    dl = dl_info.value
    dl.save_as(str(dest_path))
    return dest_path


def download_account_reports(
    account: AccountConfig,
    start_date: date,
    end_date: date,
    *,
    include_keywords: bool = False,
    headless: bool = False,
    progress_cb: Callable[[str], None] | None = None,
) -> DownloadedReportSet:
    """
    Download PLA + PCA reports from Flipkart Ads Reports -> Other Reports
    for one account and date range.
    """
    ensure_directories()
    sync_chromium_profile_from_monitor(force=False)
    today = date.today()
    if start_date > today:
        raise ValueError(f"Start date {start_date.isoformat()} cannot be in the future (today is {today.isoformat()}).")
    end_date = min(end_date, today)
    if start_date > end_date:
        raise ValueError(f"Start date {start_date.isoformat()} must be on or before {end_date.isoformat()}.")

    run_dir = (
        RAW_DOWNLOADS_DIR
        / f"{account.brand.lower()}_{account.channel_code.lower()}_{start_date.isoformat()}_{end_date.isoformat()}"
    )
    run_dir.mkdir(parents=True, exist_ok=True)
    files: dict[str, Path] = {}

    def _log(msg: str) -> None:
        if progress_cb:
            progress_cb(msg)

    def _run_once() -> None:
        with sync_playwright() as p:
            ctx = p.chromium.launch_persistent_context(
                user_data_dir=str(BROWSER_PROFILE_DIR),
                headless=headless,
                accept_downloads=True,
                viewport={"width": 1440, "height": 900},
                args=["--disable-blink-features=AutomationControlled"],
            )
            try:
                page = ctx.pages[0] if ctx.pages else ctx.new_page()
                _log(f"Opening Flipkart Ads Other Reports for {account.account_name} ({account.channel_code})...")
                _ensure_other_reports_ready(page, account, headless=headless)

                # 1. PLA Reports
                _log(f"[{account.channel_code}] Selecting Ad Product = PLA, Report For = {account.report_for}...")
                _select_dropdown(page, 0, "PLA")
                _select_dropdown(page, 1, account.report_for)

                pla_reports = [
                    ("Consolidated FSN Report", "pla_fsn"),
                    ("Consolidated Daily Report", "pla_daily"),
                    ("Placement Performance Report", "pla_placement"),
                ]
                if include_keywords:
                    pla_reports.append(("Keyword Report", "pla_keyword"))

                for rt_label, key in pla_reports:
                    _log(f"[{account.channel_code}] Downloading PLA {rt_label} ({start_date} to {end_date})...")
                    _select_dropdown(page, 2, rt_label)
                    _select_date_range(page, start_date, end_date)
                    files[key] = _click_download_and_save(page, run_dir / f"{key}.csv")

                # 2. PCA Reports
                _log(f"[{account.channel_code}] Switching Ad Product = PCA...")
                _select_dropdown(page, 0, "PCA")
                page.wait_for_timeout(600)

                pca_reports = [
                    ("Consolidated Daily Report", "pca_daily"),
                ]

                for rt_label, key in pca_reports:
                    _log(f"[{account.channel_code}] Downloading PCA {rt_label} ({start_date} to {end_date})...")
                    # When PCA is active, Select Report For disappears so Report Type is index 1
                    _select_dropdown(page, 1, rt_label)
                    _select_date_range(page, start_date, end_date)
                    files[key] = _click_download_and_save(page, run_dir / f"{key}.csv")

            finally:
                ctx.close()

    try:
        _run_once()
    except AuthenticationRequiredError as exc:
        if "/error" in str(exc):
            _log("Flipkart Ads returned /error; refreshing saved session and retrying once...")
            sync_chromium_profile_from_monitor(force=True)
            _run_once()
        else:
            raise

    return DownloadedReportSet(
        account=account,
        start_date=start_date,
        end_date=end_date,
        output_dir=run_dir,
        files=files,
    )


def open_browser_for_login() -> None:
    """Launch visible Chromium with this project's profile so user can sign into Flipkart Ads."""
    ensure_directories()
    sync_chromium_profile_from_monitor(force=False)
    today = date.today()
    if start_date > today:
        raise ValueError(f"Start date {start_date.isoformat()} cannot be in the future (today is {today.isoformat()}).")
    end_date = min(end_date, today)
    if start_date > end_date:
        raise ValueError(f"Start date {start_date.isoformat()} must be on or before {end_date.isoformat()}.")
    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_PROFILE_DIR),
            headless=False,
            viewport={"width": 1440, "height": 900},
            args=["--disable-blink-features=AutomationControlled"],
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto("https://advertising.flipkart.com/", wait_until="domcontentloaded", timeout=30000)
        # Wait until user closes the browser window
        try:
            page.wait_for_event("close", timeout=600000)
        except Exception:
            pass
        ctx.close()
