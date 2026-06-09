import re
import unicodedata
from datetime import date
from functools import lru_cache
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

try:
    from deep_translator import GoogleTranslator
except ImportError:
    GoogleTranslator = None

ARG_URL = "https://ais.anac.gob.ar/sup?___store=english"

MONTHS_ARG = {
    "Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6,
    "Jul": 7, "Aug": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12,
}


def parse_arg_date(text):
    text = text.strip()
    m = re.match(r"(\d{1,2})-(\w{3})-(\d{2,4})", text)
    if not m:
        return None
    d = int(m.group(1))
    mon = MONTHS_ARG.get(m.group(2).title(), 0)
    y = int(m.group(3))
    if y < 100:
        y += 2000
    if mon == 0:
        return None
    try:
        return date(y, mon, d)
    except Exception:
        return None


def normalize_text(text):
    t = unicodedata.normalize("NFKC", text or "")
    t = re.sub(r"\s+", " ", t).strip()
    t = t.replace("\u2013", "-").replace("\u2014", "-").replace("\u2212", "-")
    return t


def looks_spanish(text):
    u = (text or "").upper()
    if re.search(r"[ÁÉÍÓÚÑ]", text or ""):
        return True
    spanish_tokens = [
        "MODIFICACIONES", "CAMBIOS", "NOVEDADES", "PARTE", "DATOS", "AERONAUTICOS",
        "PLANOS", "MANTENIMIENTO", "LUCES", "FRANJA", "HORAS", "FUNCIONAMIENTO",
    ]
    return any(tok in u for tok in spanish_tokens)


@lru_cache(maxsize=4096)
def translate_spanish_to_english(text):
    src = normalize_text(text)
    if not src:
        return src
    if GoogleTranslator is None:
        return src
    try:
        translated = GoogleTranslator(source="es", target="en").translate(src)
        return normalize_text(translated)
    except Exception:
        return src


def english_score(text):
    u = (text or "").upper()
    score = 0
    for tok in ["MODIFICATION", "MODIFICATIONS", "CHANGES", "AERONAUTICAL", "RUNWAY", "AIP", "TEMP", "PERM", "NEWS", "CHARTS"]:
        if tok in u:
            score += 2
    for tok in ["MODIFICACIONES", "CAMBIOS", "NOVEDADES", "PARTE", "DATOS", "PLANOS"]:
        if tok in u:
            score -= 3
    return score


def normalize_argentina_title(raw_title):
    title = normalize_text(raw_title)

    if ":" in title:
        prefix, body = title.split(":", 1)
        prefix = prefix.strip() + ":"
        body = body.strip()
    else:
        prefix = ""
        body = title

    parts = [p.strip() for p in re.split(r"\s+/\s+", body) if p.strip()]
    if not parts:
        return title

    translated_parts = []
    for part in parts:
        translated_parts.append(translate_spanish_to_english(part) if looks_spanish(part) else normalize_text(part))

    best_idx = max(range(len(translated_parts)), key=lambda i: (english_score(translated_parts[i]), i))
    chosen = translated_parts[best_idx]

    if "(ESP/ENG)" in body.upper() and "(ESP/ENG)" not in chosen.upper():
        m = re.search(r"(\(ESP/ENG\)\s*-\s*(?:TEMP|PERM|AIRAC)\s*[--]?)", body, flags=re.IGNORECASE)
        chosen = f"{chosen} {m.group(1) if m else '(ESP/ENG)'}".strip()

    return f"{prefix} {chosen}".strip() if prefix else chosen


def scrape_argentina():
    docs = []
    seen_ids = set()

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage"])
        page = browser.new_page()
        try:
            page.goto(ARG_URL, timeout=60000, wait_until="domcontentloaded")
            page.wait_for_selector("#datatable", timeout=30000)
            page.wait_for_timeout(1200)

            active_box = page.locator("#active")
            if active_box.count() > 0 and not active_box.is_checked():
                active_box.check()
                page.wait_for_timeout(900)

            serie_a_tab = page.locator("ul.nav-tabs li a", has_text="Serie A").first
            if serie_a_tab.count() > 0:
                serie_a_tab.click()
                page.wait_for_timeout(1200)

            try:
                page.wait_for_selector("#datatable_paginate a", timeout=10000)
            except Exception:
                pass

            page_numbers = []
            for txt in page.locator("#datatable_paginate a").all_text_contents():
                t = txt.strip()
                if t.isdigit():
                    page_numbers.append(int(t))
            max_page = max(page_numbers) if page_numbers else 1

            for page_num in range(1, max_page + 1):
                if page_num > 1:
                    page_btn = page.locator("#datatable_paginate a", has_text=str(page_num)).first
                    if page_btn.count() == 0:
                        break
                    page_btn.click()
                    page.wait_for_timeout(900)

                html = page.content()
                soup = BeautifulSoup(html, "html.parser")
                base = "https://ais.anac.gob.ar"

                table = soup.find("table", id="datatable")
                if not table:
                    break
                tbody = table.find("tbody")
                if not tbody:
                    break

                for tr in tbody.find_all("tr"):
                    nr = tr.find("td", id="nroanno")
                    title_td = tr.find("td", id="title")
                    from_td = tr.find("td", id="from")
                    cells = tr.find_all("td")
                    if (not nr or not title_td or not from_td) and len(cells) < 3:
                        continue

                    number = nr.get_text(strip=True) if nr else cells[0].get_text(strip=True)
                    title_cell = title_td if title_td else cells[1]
                    from_cell = from_td if from_td else cells[2]

                    a = title_cell.find("a", href=True)
                    if not a:
                        continue

                    raw_title = a.get_text(" ", strip=True) or title_cell.get_text(" ", strip=True)
                    title = normalize_argentina_title(raw_title)
                    href = urljoin(base, a["href"])
                    pub_date = parse_arg_date(from_cell.get_text(strip=True))

                    doc_id = number or href
                    if doc_id in seen_ids:
                        continue
                    seen_ids.add(doc_id)

                    docs.append({
                        "doc_id": doc_id,
                        "title": title,
                        "url": href,
                        "published_date": str(pub_date) if pub_date else "",
                        "effective_date": "",
                        "valid_from": str(pub_date) if pub_date else "",
                        "valid_to": "",
                    })
        finally:
            browser.close()

    return docs


def main():
    if GoogleTranslator is None:
        print("WARNING: deep-translator is not installed. Install with: pip install deep-translator")

    docs = scrape_argentina()
    print(f"ARGENTINA: {len(docs)} docs")
    for d in docs[:10]:
        print(d["doc_id"], d["title"], d["url"])


if __name__ == "__main__":
    main()
