"""
Download ONE T-1 PDF for registration 08-0169 via Playwright and
report whether it's form-fillable text (easy to parse) or a scanned image.
"""
from __future__ import annotations

import time
from pathlib import Path

from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
OUT_DIR = HERE / "discovery"
OUT_DIR.mkdir(exist_ok=True)
PDF_OUT = OUT_DIR / "sample_t1.pdf"

PROFILE_ID = 29
TEST_REG = "08-0169"

with sync_playwright() as p:
    browser = p.chromium.launch(channel="chrome", headless=False)
    context = browser.new_context(accept_downloads=True)
    page = context.new_page()

    page.goto(f"https://rrcsearch3.neubus.com/search-profile?profileId={PROFILE_ID}",
              wait_until="networkidle", timeout=60_000)

    # Wait for public token
    for _ in range(60):
        if page.evaluate("() => window.currentPublicToken || null"):
            break
        time.sleep(1)

    # Run a search
    page.get_by_label("Registration Number").first.fill(TEST_REG)
    page.get_by_role("button", name="Search").first.click()
    page.wait_for_load_state("networkidle", timeout=60_000)
    time.sleep(2)

    # Click the first row to open the detail view
    page.locator("table tbody tr").first.click()
    page.wait_for_load_state("networkidle", timeout=30_000)
    time.sleep(3)

    # Capture all network requests (to find the PDF url and endpoint pattern)
    pdf_urls: list[str] = []
    page.on("response", lambda r: (
        pdf_urls.append(r.url)
        if ("pdf" in (r.headers.get("content-type") or "").lower()
            or r.url.endswith(".pdf")
            or "getDownload" in r.url
            or "requestDoc" in r.url
            or "Attachment" in r.url)
        else None
    ))

    # Click the PDF file row (has aria-label="Name 29-320_364.pdf" etc)
    file_btn = page.locator("button[aria-label^='Name ']").first
    if file_btn.count() == 0:
        print("No file button found.")
    else:
        try:
            with page.expect_download(timeout=20_000) as dl:
                file_btn.click()
            dl.value.save_as(str(PDF_OUT))
            print(f"Downloaded -> {PDF_OUT} ({PDF_OUT.stat().st_size} bytes)")
        except Exception as e:
            print(f"Click didn't produce direct download: {e}")
            print("Waiting to see if a preview iframe loads a PDF...")
            time.sleep(6)

    print("\n=== PDF-ish URLs seen ===")
    for u in pdf_urls:
        print(f"  {u}")

    page.screenshot(path=str(OUT_DIR / "after_pdf_click.png"), full_page=True)

    time.sleep(5)
    browser.close()
