

from __future__ import annotations

import subprocess
import sys
import time
import urllib.request
from pathlib import Path

from playwright.sync_api import sync_playwright

PROJECT_DIR = Path(__file__).resolve().parent.parent
PORT = 18502


def main() -> int:
    streamlit_exe = Path(sys.executable).parent / "streamlit.exe"
    proc = subprocess.Popen(
        [
            str(streamlit_exe),
            "run",
            str(PROJECT_DIR / "app.py"),
            "--server.port",
            str(PORT),
            "--server.headless",
            "true",
        ],
        cwd=str(PROJECT_DIR),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    try:
        health_url = f"http://127.0.0.1:{PORT}/_stcore/health"
        healthy = False
        for _ in range(40):
            try:
                with urllib.request.urlopen(health_url, timeout=2) as resp:
                    if resp.status == 200:
                        body = resp.read().decode().strip()
                        print(f"HEALTH_200: {body}")
                        healthy = True
                        break
            except Exception:
                time.sleep(0.5)
        if not healthy:
            raise RuntimeError("FlipPulse Studio failed /_stcore/health within 20s")

        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True)
            page = browser.new_page(viewport={"width": 1440, "height": 900})
            page_errors: list[str] = []
            console_errors: list[str] = []
            page.on("pageerror", lambda err: page_errors.append(str(err)))
            page.on(
                "console",
                lambda msg: console_errors.append(msg.text) if msg.type == "error" else None,
            )
            page.goto(f"http://127.0.0.1:{PORT}", wait_until="networkidle", timeout=30_000)
            page.wait_for_selector("h1.hero-heading", timeout=20_000)
            page.wait_for_selector('[role="tab"]', timeout=15_000)
            page.wait_for_timeout(800)

            heading = page.locator("h1.hero-heading").inner_text().strip()
            bg_img = page.evaluate(
                '() => getComputedStyle(document.querySelector(".stApp")).backgroundImage'
            )
            tab_loc = page.locator('[role="tab"]')
            tabs = [t.strip() for t in tab_loc.all_inner_texts()]
            sidebar_txt = page.locator('section[data-testid="stSidebar"]').inner_text()

            assert "FlipPulse Studio" in sidebar_txt, "Missing FlipPulse Studio sidebar title"
            assert "flipkart login session" in sidebar_txt.lower(), (
                f"Missing Login Session status box in sidebar: {sidebar_txt!r}"
            )
            assert "Nimyle" in heading, f"Unexpected heading: {heading!r}"
            assert "linear-gradient" in bg_img, f"Expected non-white gradient bg, got {bg_img!r}"
            assert len(tabs) >= 4, f"Expected 4 main tabs, got {tabs}"

            # Smoke-click through all 4 tabs and verify no runtime/JS errors
            for idx in range(min(len(tabs), 4)):
                tab_loc.nth(idx).click()
                page.wait_for_timeout(350)

            assert not page_errors, f"Uncaught page errors: {page_errors}"
            assert not console_errors, f"Console errors: {console_errors}"

            print(
                f"LIVE_SMOKE_OK: heading={heading!r} | tabs={tabs} | "
                f"gradient_active={'linear-gradient' in bg_img} | errors=0"
            )
            browser.close()
        return 0
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()


if __name__ == "__main__":
    raise SystemExit(main())
