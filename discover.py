"""
One-time reconnaissance against rrcsearch3.neubus.com.

- Launches Chromium (headful).
- Waits for the reCAPTCHA v3 bootstrap to set window.currentPublicToken.
- Intercepts and records every XHR call + response into discovery/.
- Performs ONE test search for registration "08-0169" on profile 29 (T-1)
  and saves the result listing.
- Attempts to open the first result to capture the detail/view payload.

Run once. Inspect discovery/calls.jsonl to see the real API shapes before
building the full scraper.
"""
from __future__ import annotations

import json
import sys
import time
from pathlib import Path

from playwright.sync_api import sync_playwright, Page, Request, Response

HERE = Path(__file__).resolve().parent
OUT = HERE / "discovery"
OUT.mkdir(exist_ok=True)

TEST_REG = "08-0169"
PROFILE_ID = 29  # T-1 Transportation/Storage Reports
START_URL = f"https://rrcsearch3.neubus.com/search-profile?profileId={PROFILE_ID}"


def main() -> None:
    calls_path = OUT / "calls.jsonl"
    calls_path.write_text("")  # truncate

    with sync_playwright() as p:
        # Use installed Chrome (bundled Chromium has SxS config errors on this Windows box)
        browser = p.chromium.launch(channel="chrome", headless=False)
        context = browser.new_context()
        page = context.new_page()

        # Capture every request + response body
        pending: dict[str, dict] = {}

        def on_request(req: Request) -> None:
            if "rrcsearch3.neubus.com" not in req.url and "ndeiam.neubus.com" not in req.url:
                return
            entry = {
                "url": req.url,
                "method": req.method,
                "post_data": req.post_data,
                "headers_req": dict(req.headers),
            }
            pending[req.url + "|" + str(time.time())] = entry
            pending["_latest_" + req.url] = entry

        def on_response(resp: Response) -> None:
            req = resp.request
            if "rrcsearch3.neubus.com" not in req.url and "ndeiam.neubus.com" not in req.url:
                return
            entry = pending.get("_latest_" + req.url, {
                "url": req.url, "method": req.method,
                "post_data": req.post_data, "headers_req": dict(req.headers),
            })
            try:
                body = resp.text()
            except Exception as e:
                body = f"<body-read-error: {e}>"
            entry.update({
                "status": resp.status,
                "headers_resp": dict(resp.headers),
                "body": body[:200_000],  # cap
            })
            with calls_path.open("a", encoding="utf-8") as f:
                f.write(json.dumps(entry, ensure_ascii=False) + "\n")

        page.on("request", on_request)
        page.on("response", on_response)

        print(f"[1/5] Navigating to {START_URL}")
        page.goto(START_URL, wait_until="networkidle", timeout=60_000)

        # Wait for public token to be populated (reCAPTCHA flow)
        print("[2/5] Waiting for window.currentPublicToken to populate (reCAPTCHA bootstrap)...")
        token = None
        for i in range(60):
            token = page.evaluate("() => window.currentPublicToken || null")
            if token:
                break
            time.sleep(1)
        if not token:
            print("  WARN: no public token after 60s. The page may require login.")
        else:
            print(f"  OK: got public token (length {len(token)})")
            (OUT / "public_token.txt").write_text(token)

        # Save cookies + storage state
        context.storage_state(path=str(OUT / "storage_state.json"))

        # Save full rendered HTML of the search page
        (OUT / "search_page.html").write_text(page.content(), encoding="utf-8")
        page.screenshot(path=str(OUT / "search_page.png"), full_page=True)
        print("[3/5] Saved search page HTML + screenshot")

        # Fill in the "Registration Number" field and click Search
        print(f"[4/5] Running test search for {TEST_REG}...")
        try:
            # The form field label is "Registration Number"
            inp = page.get_by_label("Registration Number").first
            inp.fill(TEST_REG)
            page.get_by_role("button", name="Search").first.click()
            page.wait_for_load_state("networkidle", timeout=60_000)
            time.sleep(2)
            (OUT / "results_page.html").write_text(page.content(), encoding="utf-8")
            page.screenshot(path=str(OUT / "results_page.png"), full_page=True)
            print("  Saved results_page.html + screenshot")
        except Exception as e:
            print(f"  Search interaction failed: {e}")

        # Try to click the first result row to capture the detail view
        print("[5/5] Attempting to open first result for detail capture...")
        try:
            # Usual pattern: first <tr> in a result table, or a 'View' button
            candidates = [
                "table tbody tr:first-child",
                "[role='row']:nth-child(2)",
                "button:has-text('View')",
                "a:has-text('View')",
            ]
            opened = False
            for sel in candidates:
                try:
                    loc = page.locator(sel).first
                    if loc.count() > 0:
                        loc.click(timeout=5000)
                        page.wait_for_load_state("networkidle", timeout=30_000)
                        time.sleep(2)
                        (OUT / "detail_page.html").write_text(page.content(), encoding="utf-8")
                        page.screenshot(path=str(OUT / "detail_page.png"), full_page=True)
                        print(f"  Opened detail via selector: {sel}")
                        opened = True
                        break
                except Exception:
                    continue
            if not opened:
                print("  Could not auto-open a result. That's OK — capture from results_page.html is enough.")
        except Exception as e:
            print(f"  Detail-open failed: {e}")

        print()
        print(f"Discovery artifacts saved to: {OUT}")
        print("Files to inspect:")
        for f in sorted(OUT.glob("*")):
            print(f"  {f.name}  ({f.stat().st_size} bytes)")
        print()
        print("Browser stays open for 10s for manual inspection...")
        time.sleep(10)
        browser.close()


if __name__ == "__main__":
    main()
