"""
Download one T-1 PDF via the discovered file-server endpoint and test whether
its text is extractable. Also tries a RECENT filing (2025) vs the OLDEST
(2013) to see if format varies.
"""
from __future__ import annotations
import time
from pathlib import Path

import requests
from playwright.sync_api import sync_playwright

HERE = Path(__file__).resolve().parent
OUT = HERE / "discovery"
OUT.mkdir(exist_ok=True)

PROFILE_ID = 29
TEST_REG = "08-0169"


def bootstrap():
    with sync_playwright() as p:
        browser = p.chromium.launch(channel="chrome", headless=False)
        ctx = browser.new_context()
        page = ctx.new_page()
        page.goto(f"https://rrcsearch3.neubus.com/search-profile?profileId={PROFILE_ID}",
                  wait_until="networkidle", timeout=60_000)
        token = None
        for _ in range(60):
            token = page.evaluate("() => window.currentPublicToken || null")
            if token:
                break
            time.sleep(1)
        csrf = page.evaluate("() => document.querySelector('meta[name=\"csrf-token\"]')?.content || null")
        ua = page.evaluate("() => navigator.userAgent")
        cookies = {c["name"]: c["value"] for c in ctx.cookies()}
        browser.close()
        return token, csrf, ua, cookies


def make_session(token, csrf, ua, cookies):
    s = requests.Session()
    s.headers.update({
        "authorization": f"Bearer {token}",
        "x-csrf-token": csrf or "",
        "x-xsrf-token": csrf or "",
        "x-requested-with": "XMLHttpRequest",
        "accept": "application/json, text/plain, */*",
        "origin": "https://rrcsearch3.neubus.com",
        "referer": f"https://rrcsearch3.neubus.com/search-profile?profileId={PROFILE_ID}",
        "user-agent": ua,
    })
    for k, v in cookies.items():
        s.cookies.set(k, v, domain="rrcsearch3.neubus.com")
    return s


def search(s, reg):
    body = {"excludeName":"","excludeValue":"","extraParams":"","includeName":"",
            "order":"desc","orderBy":"report_period_year","page":1,"pageSize":5,
            "profile":PROFILE_ID,"recordFromDate":None,"recordToDate":None,"saveSearch":"false",
            "Searchitems":{"item":[{"key":"registration_number","value":reg,"label":"Registration Number","type":"TEXT"}]},
            "strict":"true"}
    r = s.post("https://rrcsearch3.neubus.com/getSearchImages", json=body, timeout=60)
    r.raise_for_status()
    return r.json()["data"]["data"]["search_results"]["images"]


def get_doc_id_pieces(s, doc_id):
    """View the record to get the child 'pieces' (actual files)."""
    body = {"doc_id": doc_id, "profile_id": PROFILE_ID}
    r = s.post("https://rrcsearch3.neubus.com/getViewRecordOauth", json=body, timeout=60)
    r.raise_for_status()
    return r.json()["data"]["data"]["Main"]


def get_file_nuid(s, image_id):
    body = {"profile_id": PROFILE_ID, "image_id": image_id, "page": 1, "page_size": 5, "order_by": "", "order": ""}
    r = s.post("https://rrcsearch3.neubus.com/getTabFilesOauth", json=body, timeout=60)
    r.raise_for_status()
    return r.json()["data"]["data"]["files"]


def download_pdf(s, nuid, out_path):
    url = f"https://rrcsearch3fs.neubus.com/api/v1/single/{nuid}?profileId={PROFILE_ID}"
    r = s.get(url, timeout=120)
    r.raise_for_status()
    out_path.write_bytes(r.content)
    return len(r.content)


def main():
    token, csrf, ua, cookies = bootstrap()
    print(f"[bootstrap] token len={len(token)}")
    s = make_session(token, csrf, ua, cookies)

    # Fetch a larger page and sort client-side to ensure we get the LATEST
    body = {"excludeName":"","excludeValue":"","extraParams":"","includeName":"",
            "order":"desc","orderBy":"processing_date","page":1,"pageSize":200,
            "profile":PROFILE_ID,"recordFromDate":None,"recordToDate":None,"saveSearch":"false",
            "Searchitems":{"item":[{"key":"registration_number","value":TEST_REG,"label":"Registration Number","type":"TEXT"}]},
            "strict":"true"}
    r = s.post("https://rrcsearch3.neubus.com/getSearchImages", json=body, timeout=60)
    r.raise_for_status()
    all_imgs = r.json()["data"]["data"]["search_results"]["images"]

    def key(img):
        f = {x["field_name"]: x["field_value"] for x in img["image_fields"]}
        try:
            return (int(f.get("report_period_year") or 0), int(f.get("report_period_month") or 0))
        except Exception:
            return (0, 0)

    all_imgs.sort(key=key, reverse=True)
    images = [all_imgs[0]]  # most recent only
    print(f"Most recent filing period: year={key(all_imgs[0])[0]} month={key(all_imgs[0])[1]}")

    for idx, img in enumerate(images):
        doc_id = img["doc_id"]
        fields = {f["field_name"]: f["field_value"] for f in img["image_fields"]}
        period = f"{fields.get('report_period_year')}-{fields.get('report_period_month')}"
        print(f"\n--- #{idx} period={period}  doc_id={doc_id[:20]}... ---")
        pieces = get_doc_id_pieces(s, doc_id)
        print(f"  {len(pieces)} piece(s)")
        for piece in pieces:
            image_id = piece["doc_id"]
            files = get_file_nuid(s, image_id)
            for f in files:
                name = f["name"]
                nuid = f["nuid"]
                out_path = OUT / f"sample_{period}_{name}"
                size = download_pdf(s, nuid, out_path)
                print(f"    saved {out_path.name} ({size} bytes)")


if __name__ == "__main__":
    main()
