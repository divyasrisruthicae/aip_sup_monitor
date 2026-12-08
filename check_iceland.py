# check_iceland2.py  --  shows exactly what the tool reads around "Currently Effective Issue"
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

with sync_playwright() as pw:
    b = pw.chromium.launch(headless=True)
    p = b.new_page()
    p.goto("https://eaip.avians.is/", timeout=90000, wait_until="domcontentloaded")
    p.wait_for_timeout(5000)
    for f in p.frames:
        html = f.content()
        if "Currently Effective Issue" not in html:
            continue
        soup = BeautifulSoup(html, "html.parser")

        # 1) Which tag does the tool pick as the heading?
        h = soup.find(lambda t: t.name in ("h1", "h2", "h3", "h4")
                      and "currently effective issue" in t.get_text().lower())
        print("HEADING TAG:", h.name if h else None, "|", (h.get_text(" ", strip=True)[:80] if h else ""))

        # 2) Which table comes right after it, and what links are in it?
        t = h.find_next("table") if h else None
        print("TABLE FOUND:", t is not None)
        if t:
            for tr in t.find_all("tr"):
                a = tr.find("a", href=True)
                print("  ROW:", tr.get_text(" | ", strip=True)[:100],
                      "| LINK:", a["href"] if a else None)

        # 3) Raw HTML around the heading text
        i = html.find("Currently Effective Issue")
        print("\nRAW HTML:\n", html[i - 300:i + 900])
        break
    b.close()