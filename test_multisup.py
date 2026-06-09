import re
from datetime import datetime
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# --------------------
# CANADA
# --------------------

CANADA_URL = "https://www.navcanada.ca/en/aeronautical-information/aip-canada/aip-canada-supplements-sup.aspx"

def parse_canada_date(text):
    text = text.strip()
    try:
        return datetime.strptime(text, "%B %d, %Y").date()
    except Exception:
        return None

def scrape_canada():
    docs = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage"])
        page = browser.new_page()
        try:
            page.goto(CANADA_URL, timeout=60000, wait_until="domcontentloaded")

            # Cookie banner is required before content becomes fully usable.
            for selector in [
                "#onetrust-accept-btn-handler",
                "button:has-text('Accept')",
                "button:has-text('Accept All')",
                "button:has-text('I Accept')",
            ]:
                try:
                    btn = page.locator(selector).first
                    if btn.count() > 0 and btn.is_visible():
                        btn.click(timeout=2000)
                        page.wait_for_timeout(1200)
                        break
                except Exception:
                    continue

            try:
                page.wait_for_selector("#col_aimfilter_result .card.card-service-notice", timeout=25000)
            except PWTimeout:
                page.wait_for_timeout(3000)

            html = page.content()
        finally:
            browser.close()

    soup = BeautifulSoup(html, "html.parser")

    base = "https://www.navcanada.ca"
    container = soup.find("div", id="col_aimfilter_result") or soup
    cards = container.find_all("div", class_=lambda c: c and "card-service-notice" in c)
    for card in cards:
        h2 = card.find("h2")
        a = card.find("a", href=True)
        if not h2 or not a:
            continue
        title = re.sub(r"\s+", " ", h2.get_text(" ", strip=True)).strip()
        href = urljoin(base, a["href"])

        doc_match = re.search(r"SUP\s*\d{3}/\d{4}", title, flags=re.IGNORECASE)
        doc_id = doc_match.group(0).upper().replace("  ", " ") if doc_match else title.split(":")[0].strip()

        eff_date = None
        for p in card.find_all("p"):
            spans = p.find_all("span")
            if len(spans) < 2:
                continue
            label = spans[0].get_text(" ", strip=True).lower()
            if label == "effective from":
                eff_date = parse_canada_date(spans[1].get_text(" ", strip=True))
                break

        docs.append({
            "doc_id":  doc_id,
            "title":   title,
            "url":     href,
            "published_date": "",
            "effective_date": str(eff_date) if eff_date else "",
            "valid_from":     str(eff_date) if eff_date else "",
            "valid_to":       "",
        })
    return docs

# --------------------
# HONG KONG
# --------------------

HK_URL = "https://www.ais.gov.hk/#"

def scrape_hongkong():
    docs = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=["--no-sandbox","--disable-dev-shm-usage"])
        page = browser.new_page()
        try:
            page.goto(HK_URL, timeout=60000, wait_until="domcontentloaded")

            # tick checkbox and click Continue
            page.check("input[type='checkbox']")
            page.click("button:has-text('Continue')")
            page.wait_for_load_state("networkidle")

            # expand AIP SUP card and click More...
            page.click("#tabSup a[role='button']")
            try:
                page.click("button#SUP_details", timeout=5000)
            except PWTimeout:
                pass

            html = page.content()
            soup = BeautifulSoup(html, "html.parser")
            base = "https://www.ais.gov.hk/"

            for p in soup.select("#supList p.sup a"):
                # onclick="window.open('HKAIP/sup/SUP04-26.pdf','_blank');return false;"
                onclick = p.get("onclick", "")
                m = re.search(r"window\.open\('([^']+)'", onclick)
                if not m:
                    continue
                rel = m.group(1)
                href = urljoin(base, rel)
                text = p.get_text(strip=True)
                number = text.split()[0]  # "04/26"

                docs.append({
                    "doc_id":  f"HK-SUP-{number}",
                    "title":   text,
                    "url":     href,
                    "published_date": "",
                    "effective_date": "",
                    "valid_from": "",
                    "valid_to":   "",
                })
        finally:
            browser.close()
    return docs

# --------------------
# MAIN TEST
# --------------------

def main():
    print("CANADA:")
    ca = scrape_canada()
    for d in ca[:5]:
        print(d["doc_id"], d["title"], d["url"])

    print("\nHONG KONG:")
    hk = scrape_hongkong()
    for d in hk[:5]:
        print(d["doc_id"], d["title"], d["url"])

if __name__ == "__main__":
    main()