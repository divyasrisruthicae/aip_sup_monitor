# =============================================================
#  aip_monitor_new.py  --  NEW countries (Saudi Arabia, Malaysia, Taiwan)
#
#  aip_monitor.py is NOT changed. This file only BORROWS its shared parts:
#    diff (compare), load_snapshot, save_snapshot, generate_excel, send_email
#
#  How it works for each country:
#    1. Open the eAIP History page
#    2. Take every issue already in force (Current + Expired, not "Next")
#       and sort by PUBLICATION date (newest first):
#         newest  = CURRENT issue
#         2nd one = PREVIOUS issue
#       AIRAC or non-AIRAC doesn't matter.
#    3. Open each issue, click the "SUPs" tab, read the SUP table
#    4. Compare PREVIOUS -> CURRENT: added / deleted / updated / expired
#    5. If "compare_next" is True in config_new.py (Saudi), ALSO compare
#       CURRENT -> each NEXT issue (what is coming), one report sheet per next issue
#    6. Failed countries are retried, then saved to failed_sources_new.json
#
#  Run:
#    python aip_monitor_new.py                 -> all new countries
#    python aip_monitor_new.py --retry-failed  -> only the ones that failed
# =============================================================

import json
import re
import shutil
import sys
import time
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
import config_new as NCFG
import aip_monitor
# Borrow the shared logic from the main tool (importing does NOT run it)

from aip_monitor import (
    HEADERS, diff, save_snapshot, load_snapshot,generate_excel, send_email, playwright_available,
    resolve_storage_dir, write_section, fill, border, sanitize, COLORS,
)
BASE_DIR    = Path(__file__).resolve().parent
FAILED_FILE = BASE_DIR / "failed_sources_new.json"   # separate from the main tool
REPORT_NAME = "AIP_Monitor_New_Latest.xlsx"           # separate report file

MONTHS = {"JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
          "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12}

# Country code used in doc IDs (e.g. MY-SUP-49-2026)
CODES = {"saudi_sans": "SA", "malaysia_caam": "MY", "taiwan_caa": "TW", "korea_koca": "KR",
         "singapore_caas": "SG", "japan_swim": "JP",
         "iceland_avians": "IS", "finland_fintraffic": "FI", "cocesna": "CS", "panama_aac": "PA",
         "asecna": "AS", "rwanda_asecna": "RW"}

# Chinese / Japanese / full-width characters (used to keep only the English part of titles)
CJK = r"[\u2e80-\u2fdf\u3000-\u9fff\uf900-\ufaff\uff00-\uffef]"


# =============================================================
#  SMALL HELPERS
# =============================================================

def clean(text):
    # Turns messy spaces / new lines into single spaces
    return re.sub(r"\s+", " ", (text or "").replace("\xa0", " ")).strip()


def english_only(text):
    # Taiwan subjects are "Chinese / ENGLISH". Keep only the English part.
    #   "臺北松山機場鄰近區域超高吊裝作業 / CRANES IN THE VICINITY ..." -> "CRANES IN THE VICINITY ..."
    # Text with no Chinese characters is returned unchanged.
    if not re.search(CJK, text or ""):
        return text
    english = re.sub(r"^.*" + CJK, "", text).strip(" /")
    return english or text


def parse_date(token):
    # Reads "29 OCT 2026", "29 Oct 2026", "11 SEPT 2028" or "02 SEP 27" -> date
    m = re.search(r"(\d{1,2})\s+([A-Za-z]{3})[A-Za-z]*\s+(\d{2,4})", token or "")
    if not m:
        return None
    mon = MONTHS.get(m.group(2).upper())
    year = int(m.group(3))
    if year < 100:
        year += 2000
    try:
        return date(year, mon, int(m.group(1))) if mon else None
    except Exception:
        return None


def sup_id(code, text):
    # Builds a stable ID from the SUP number:
    #   "49/24"         -> MY-SUP-49-2024
    #   "19/22"         -> TW-SUP-19-2022
    #   "AIP SUP 24/24" -> SA-SUP-24-2024
    m = re.search(r"(\d{1,3})\s*/\s*(\d{2,4})", text or "")
    if not m:
        return None
    num, yr = int(m.group(1)), m.group(2)
    year = "20" + yr if len(yr) == 2 else yr
    # Saudi numbers TWO series separately, so "08/2026" and "AIP SUP 08/26" are DIFFERENT SUPs:
    #   "AIP SUP 08/26" -> SA-SUP-08-2026      "08/2026" -> SA-AIRACSUP-08-2026
    if code == "SA" and not re.match(r"\s*AIP\s+SUP", text or "", re.I):
        return f"{code}-AIRACSUP-{num:02d}-{year}"
    return f"{code}-SUP-{num:02d}-{year}"

def dname(d):
    # date -> "29 OCT 2026"
    return f"{d:%d %b %Y}".upper()


def empty_changes(total=0):
    # A "nothing changed" result
    return {"added": [], "deleted": [], "updated": [], "expired": [], "total": total}

def full_url(base_url, href):
    # Makes a full link. Fixes Windows "\" and spaces in folder names (Saudi, Taiwan, Malaysia).
    return urljoin(base_url, href.replace("\\", "/")).replace(" ", "%20")


# =============================================================
#  STEP 1: HISTORY PAGE -> current, previous and next issues
# =============================================================

def parse_history(html, base_url, use_site=False):
    # use_site=True -> current = row in "Currently Effective Issue",
    #                  previous = newest row (by effective date) in "Expired Issues"
    # Reads the History page tables.
    # Returns (current, previous, next_issues, pdf_sups)
    #   issue       = {"date": effective date, "pub": publication date, "label": "...", "url": "..."}
    #   next_issues = list of issues under "Next Issues" that have a link
    #   pdf_sups    = SUP PDF rows listed under the current issue (Saudi only)
    soup = BeautifulSoup(html, "html.parser")

    def rows_under(heading):
        # Finds the first table after a heading like "Currently Effective Issue".
        # (Malaysia/Saudi use class "Table-all-0-left", Taiwan uses class "HISTORY",
        #  so we just take the next table after the heading.)
        h = soup.find(lambda t: t.name in ("h1", "h2", "h3", "h4")
                      and heading.lower() in t.get_text().lower())
        if not h:
            return []
        # Take the first table after the heading that actually has rows.
        # (Iceland has an EMPTY <table></table> right after "Currently Effective Issue")
        table = next((t for t in h.find_all_next("table") if t.find("tr")), None)
        if not table:
            return []
        out = []
        for tr in table.find_all("tr"):           # includes rows inside <thead> (Malaysia has one)
            a = tr.find("a", href=True)
            if not a:
                continue                          # header rows / rows without a link
            cells = tr.find_all(["td", "th"])
            out.append({
                "date":  parse_date(a.get_text()),
                # 2nd column = publication date
                "pub":   parse_date(cells[1].get_text(" ")) if len(cells) > 1 else None,
                "label": clean(cells[-1].get_text(" ")) if cells else "",
                "url":   full_url(base_url, a["href"]),
                "href":  a["href"],
            })
        return out

    def is_issue(r):
        # An issue link opens an eAIP package (index.html / index-en-XX.html), not a PDF
        # Most sites link to index.html; Iceland links to the issue FOLDER (ends with "/")
        h = r["href"].lower().strip()
        return ("index" in h or h.endswith("/")) and not h.endswith(".pdf")


    current_rows = rows_under("Currently Effective Issue")
    next_rows    = rows_under("Next Issues")
    expired_rows = rows_under("Expired Issues")

    if use_site:
        # Exactly what the site labels: current table vs newest expired issue
        cur_issues = [r for r in current_rows if is_issue(r) and r["date"]]
        exp_issues = [r for r in expired_rows if is_issue(r) and r["date"]]
        current  = max(cur_issues, key=lambda r: r["date"]) if cur_issues else None
        previous = max(exp_issues, key=lambda r: r["date"]) if exp_issues else None
    else:
        # Default (Saudi / Malaysia / Taiwan): newest publication date first
        issues = [r for r in current_rows + expired_rows if is_issue(r) and r["date"]]
        issues.sort(key=lambda r: (r["pub"] or r["date"], r["date"]), reverse=True)
        current  = issues[0] if issues else None
        previous = issues[1] if len(issues) > 1 else None

    # Next issues, earliest effective date first
    next_issues = sorted([r for r in next_rows if is_issue(r) and r["date"]],
                         key=lambda r: r["date"])

    # Saudi: separate PDF rows like "AIP SUP 45/26 Malham Airport (OESL)"
    pdf_sups = [r for r in current_rows
                if r["href"].lower().endswith(".pdf") and re.match(r"AIP\s+SUP", r["label"], re.I)]
    return current, previous, next_issues, pdf_sups


# =============================================================
#  STEP 2: ONE ISSUE -> its SUP table
# =============================================================

def parse_sup_table(html, base_url, code):
    # Reads the standard eAIP SUP table (class="SupTable").
    # Row 1: NR/Year | sections | "From 26 NOV 2026 to 02 SEP 27"
    # Row 2 (Malaysia / Taiwan): Subject
    # Taiwan has TWO rows per SUP (Chinese + English) before the Subject row.
    # We skip the Chinese row and use the English one (its dates are in English).
    soup = BeautifulSoup(html, "html.parser")
    table = soup.find("table", class_="SupTable")
    if not table:
        return []
    docs, current = [], None
    for tr in (table.find("tbody") or table).find_all("tr"):
        nr_td = tr.find("td", class_="SupTable-NRYear-td")
        if nr_td:
            a = nr_td.find("a", href=True)
            # Taiwan: skip the Chinese copy of the row (link ends in "-zh-TW.html")
            # Skip the local-language copy of the row: Taiwan "-zh-TW.html", Iceland "-is-IS.html"
            if a and re.search(r"-(zh|is)-[A-Za-z]{2}\.html", a["href"]):
                continue
            label = clean(nr_td.get_text(" "))
            did = sup_id(code, label)
            if not did:
                current = None
                continue
            # Most sites use "SupTable-Period-td"; Singapore uses "SupTable-Period-from-td"
            period = clean((tr.find("td", class_=re.compile(r"SupTable-Period")) or tr).get_text(" "))
            # "From X to Y" / "from X" / "From X to UFN"
            dates = re.findall(r"\d{1,2}\s+[A-Za-z]{3,}\s+\d{2,4}", period)
            vf = parse_date(dates[0]) if dates else None
            vt = parse_date(dates[1]) if len(dates) > 1 else None
            current = {
                "doc_id":     did,
                "title":      label,
                "url":        full_url(base_url, a["href"]) if a else base_url,
                "valid_from": str(vf) if vf else "",
                "valid_to":   str(vt) if vt else "",          # blank = UFN / not given
                "note":       "UFN" if "UFN" in period.upper() else ("PERM" if "PERM" in period.upper() else ""),
            }
            docs.append(current)
            continue
        subj = tr.find("td", class_="SupTable-Subject-td")
        if subj and current is not None:
            # Subject line belongs to the SUP row just above it
            text = english_only(clean(subj.get_text(" ")))
            if text:
                current["title"] = f"{current['title']} - {text}"
        current = None   # a subject without its own SUP row above is ignored

    # Remove repeats (same SUP number twice) -- keep the first
    seen, unique = set(), []
    for d in docs:
        if d["doc_id"] not in seen:
            seen.add(d["doc_id"])
            unique.append(d)
    return unique


def fetch_issue_sups(page, issue_url, code):
    # Opens one issue, clicks the "SUPs" tab, and reads the SUP table
    # from whichever frame it appears in (eAIPs use frames).
    page.goto(issue_url, timeout=90000, wait_until="domcontentloaded")
    page.wait_for_timeout(4000)

    # Click the SUP tab in the left menu frame ("SUPs" on most sites, "SUP" on Singapore)
    clicked = False
    for label in ("SUPs", "SUP"):
        for f in page.frames:
            try:
                tab = f.locator(f"a:text-is('{label}')").first
                if tab.count() > 0:
                    tab.click(timeout=5000)
                    clicked = True
                    break
            except Exception:
                continue
        if clicked:
            break

    # Wait up to ~20s for a SUP table to show up in any frame
    for _ in range(10):
        page.wait_for_timeout(2000)
        for f in page.frames:
            try:
                if f.locator("table.SupTable").count() > 0:
                    return parse_sup_table(f.content(), f.url, code)
            except Exception:
                continue
    return []


# =============================================================
#  ONE COUNTRY  (returns list of result rows, ok)
# =============================================================

def check_country(src):
    # Sites with no issue history (Singapore): compare with the last run's snapshot instead
    if src.get("mode") == "snapshot":
        return check_snapshot_country(src)
    if src.get("mode") == "japan":
        return check_japan_country(src)
    if src.get("mode") == "static_page":
        return check_static_country(src)
    from playwright.sync_api import sync_playwright
    code = CODES.get(src["id"], src["id"][:2].upper())
    next_lists = []   # [(next_issue, its SUP list)]

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage"])
        page = browser.new_page(user_agent=HEADERS["User-Agent"])
        try:
            # 1) History page (may sit inside a frame -> find the frame that has it)
            page.goto(src["url"], timeout=90000, wait_until="domcontentloaded")
            page.wait_for_timeout(5000)
            hist_html, hist_url = None, None
            for f in page.frames:
                try:
                    html = f.content()
                except Exception:
                    continue
                if "Currently Effective Issue" in html:
                    hist_html, hist_url = html, f.url
                    break
            if not hist_html:
                print("    History table not found")
                return None, False

            current, previous, next_issues, pdf_sups = parse_history(
                hist_html, hist_url, src.get("current_from_site", False))
            # Iceland: old issues have NO links -> "no_previous": True in config_new.py
            # Then we only compare CURRENT -> NEXT issue(s)
            no_prev = src.get("no_previous", False)
            if no_prev:
                previous = None
            if not current or (not previous and not no_prev):
                print("    Could not find current and/or previous issue")
                return None, False
            print(f"    Current : eff {current['date']}  pub {current['pub']}  {current['label'][:50]}")
            if previous:
                print(f"    Previous: eff {previous['date']}  pub {previous['pub']}  {previous['label'][:50]}")
            else:
                print("    Previous: none (no link on the site) -- comparing CURRENT vs NEXT only")

            # 2) SUP list of current + previous issue
            cur_docs = fetch_issue_sups(page, current["url"], code)
            print(f"    Current issue SUPs : {len(cur_docs)}")
            prev_docs = []
            if previous:
                prev_docs = fetch_issue_sups(page, previous["url"], code)
                print(f"    Previous issue SUPs: {len(prev_docs)}")

            # 3) Optional: SUP list of each NEXT issue
            if src.get("compare_next"):
                if not next_issues:
                    print("    Next issues: none with a link")
                limit = src.get("next_limit")             # e.g. 1 = only the first next issue
                for nx in (next_issues[:limit] if limit else next_issues):
                    try:
                        nx_docs = fetch_issue_sups(page, nx["url"], code)
                    except Exception as e:
                        print(f"    Next {nx['date']}: could not open ({e})")
                        nx_docs = []
                    print(f"    Next     : eff {nx['date']}  pub {nx['pub']}  {nx['label'][:50]}"
                          f"  -> SUPs: {len(nx_docs)}")
                    next_lists.append((nx, nx_docs))
        finally:
            browser.close()

    if not cur_docs or (previous and not prev_docs):
        print("    0 SUPs in one of the issues -- treating as failed")
        return None, False

    # 4) Saudi: add the separate SUP PDFs listed under the current issue
    pdf_ids = set()   # SUPs that only exist as separate PDFs (not in any issue's SUP table yet)
    if src.get("include_history_pdf_sups"):
        have = {d["doc_id"] for d in cur_docs}
        for r in pdf_sups:
            did = sup_id(code, r["label"])
            if did and did not in have:
                cur_docs.append({
                    "doc_id": did, "title": r["label"], "url": r["url"],
                    "valid_from": str(r["date"]) if r["date"] else "", "valid_to": "",
                    "note": "Published after current AMDT (separate PDF)",
                })
                have.add(did)
                pdf_ids.add(did)
        print(f"    + separate SUP PDFs -> current total {len(cur_docs)}")


    cur_name = dname(current["date"])
    prev_name = dname(previous["date"]) if previous else "(none - no link on site)"

    # 5) COMPARISON 1: CURRENT vs PREVIOUS
    # No previous issue (Iceland): compare current with itself -> nothing added/deleted,
    # but EXPIRED and "Since last run" still work
    old = ({d["doc_id"]: d for d in prev_docs} if previous
           else {d["doc_id"]: dict(d) for d in cur_docs})
    last_run = load_snapshot(src["id"])      # list saved on the LAST RUN
    already_reported = {doc_id for doc_id, d in last_run.items() if d.get("_expired_seen")}

    changes = diff(old, cur_docs, src["id"])
    changes["expired"] = [d for d in changes["expired"] if d["doc_id"] not in already_reported]
    print(f"  [{src['country']}] CURRENT {cur_name} vs PREVIOUS {prev_name}: "
          f"+{len(changes['added'])} added  -{len(changes['deleted'])} deleted  "
          f"~{len(changes['updated'])} updated  !{len(changes['expired'])} expired")

    # "Since last run" (copies, so the main result is not changed)
    if last_run:
        since = diff(last_run, [dict(d) for d in cur_docs], src["id"] + "_lastrun")
        n_new = len(since["added"]) + len(since["deleted"]) + len(since["updated"])
        print(f"    Since last run: +{len(since['added'])} added  "
              f"-{len(since['deleted'])} deleted  ~{len(since['updated'])} updated")
        run_note = (f"NEW CHANGES SINCE LAST RUN: +{len(since['added'])} added, "
                    f"-{len(since['deleted'])} deleted, ~{len(since['updated'])} updated"
                    if n_new else "No changes since the last run")
    else:
        print("    Since last run: first run (nothing to compare yet)")
        run_note = "First run (nothing to compare with yet)"

    save_snapshot(src["id"], cur_docs)   # keep a copy of the current list (with expired marks)

    # Each comparison = its own table block in the Excel sheet
    blocks = []
    if previous:
        blocks.append({"title": f"CURRENT {cur_name}  vs  PREVIOUS {prev_name}",
                       "diff": changes, "show_expired": True})

    # 6) COMPARISON 2+: each NEXT issue vs the issue before it (chain, no duplicates)
    # Each expired SUP shown only once: skip ones shown in the current block AND ones reported on earlier runs
    shown_expired = {d["doc_id"] for d in changes["expired"]} | already_reported
    before_map  = {d["doc_id"]: dict(d) for d in cur_docs}
    before_name, before_kind = cur_name, "CURRENT"
    for nx, nx_docs in next_lists:
        nx_name = dname(nx["date"])
        title = f"NEXT {nx_name}  vs  {before_kind} {before_name}"
        exp_title = f"STILL LISTED BUT ENDS BEFORE {nx_name}"
        if not nx_docs:
            print(f"  [{src['country']}] {title}: not checked (0 SUPs)")
            blocks.append({"title": title + "  (NOT CHECKED - could not read)",
                           "diff": empty_changes(), "show_expired": True,
                           "expired_title": exp_title})
            continue
        nchg = diff(before_map, [dict(d) for d in nx_docs], src["id"] + "_next")

        # SUPs this NEXT issue still lists, but whose end date is before it takes effect.
        # (SUPs the site removed are already under DELETED, so no duplicates.)
        nchg["expired"] = []
        for d in nx_docs:
            if d["doc_id"] in shown_expired or not d.get("valid_to"):
                continue
            try:
                vt = date.fromisoformat(d["valid_to"])
            except Exception:
                continue
            # Only SUPs that END in the future (today or later) but before this next issue.
            # SUPs that already ended belong to the CURRENT block's EXPIRED section.
            if date.today() <= vt < nx["date"]:
                nchg["expired"].append(dict(d))
                shown_expired.add(d["doc_id"])

        print(f"  [{src['country']}] {title}: +{len(nchg['added'])} added  "
              f"-{len(nchg['deleted'])} deleted  ~{len(nchg['updated'])} updated  "
              f"!{len(nchg['expired'])} still listed but ending")
        blocks.append({"title": title, "diff": nchg, "show_expired": True,
                       "expired_title": exp_title})
        before_map  = {d["doc_id"]: dict(d) for d in nx_docs}
        before_name, before_kind = nx_name, "NEXT"
    # No previous AND no next issue -> one empty block, so Excel doesn't show "FAILED"
    if not blocks:
        blocks.append({"title": f"CURRENT {cur_name}  -  no next issue published yet",
                       "diff": changes, "show_expired": True})
    # Expired SUPs that the NEXT issues still list -> add a note on the EXPIRED row
    # (shown once in the current block, not repeated in the next blocks)
    noted = []
    for d in changes["expired"]:
        still_in = [dname(nx["date"]) for nx, nx_docs in next_lists
                    if any(x["doc_id"] == d["doc_id"] for x in nx_docs)]
        noted.append(dict(d, note="Still listed in NEXT " + ", ".join(still_in)) if still_in else d)
    changes["expired"] = noted

    # Combined counts for the Summary sheet + email (each title tagged with its comparison)
    combined = empty_changes(len(cur_docs))
    combined["ending"] = []   # "still listed but ends before next issue" (early warning)
    for b in blocks:
        tag = f"[{b['title'].replace('  ', ' ')}]"
        for kind in ("added", "deleted"):
            combined[kind] += [dict(d, title=f"{tag} {d['title']}") for d in b["diff"][kind]]
        tagged = [dict(d, title=f"{tag} {d['title']}") for d in b["diff"]["expired"]]
        if b.get("expired_title"):
            combined["ending"] += tagged     # next blocks -> Ending soon
        else:
            combined["expired"] += tagged    # current block -> really expired
        combined["updated"] += [{"old": u["old"],
                                 "new": dict(u["new"], title=f"{tag} {u['new']['title']}")}
                                for u in b["diff"]["updated"]]

    return [{
        "source_id":   src["id"],
        "source_name": src["name"],
        "source_url":  src["url"],
        "country":     src["country"],
        "region":      src["region"],
        "diff":        combined,
        "blocks":      blocks,
        "run_note":    run_note,
    }], True

def check_snapshot_country(src):
    # For sites with only ONE link (no current/previous/next issues), e.g. Singapore:
    #   1. Open the main page and find the link to the LATEST eAIP package
    #   2. Open it, click the SUP tab, read the SUP table
    #   3. Compare with the list saved on the LAST RUN -> added / deleted / updated
    #   4. EXPIRED = still listed but end date has passed (each SUP reported once)
    from playwright.sync_api import sync_playwright
    code = CODES.get(src["id"], src["id"][:2].upper())

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage"])
        page = browser.new_page(user_agent=HEADERS["User-Agent"])
        try:
            page.goto(src["url"], timeout=90000, wait_until="domcontentloaded")
            page.wait_for_timeout(4000)

            # Find the "latest AIP" package link (it changes every publication)
            link = None
            for a in BeautifulSoup(page.content(), "html.parser").find_all("a", href=True):
                if re.search(r"/html/index-en-GB\.html$", a["href"], re.I):
                    link = full_url(page.url, a["href"])
                    break
            if not link:
                print("    Latest eAIP package link not found")
                return None, False

            # Publication date from the link, e.g. ".../16-NOV-2026/AIP/..." -> "16 NOV 2026"
            m = re.search(r"/(\d{2}-[A-Za-z]{3}-\d{4})/", link)
            pub = m.group(1).replace("-", " ").upper() if m else "unknown date"
            print(f"    Latest package (published {pub}): {link}")

            docs = fetch_issue_sups(page, link, code)
            print(f"    SUPs found: {len(docs)}")
        finally:
            browser.close()

    if not docs:
        print("    0 SUPs found -- treating as failed")
        return None, False

    # When was the last snapshot saved? (file time, for the block title)
    snap_path = resolve_storage_dir(aip_monitor.CFG.SNAPSHOT_DIR) / f"{src['id']}.json"
    last_date = (datetime.fromtimestamp(snap_path.stat().st_mtime).strftime("%d %b %Y %H:%M").upper()
                 if snap_path.exists() else None)

    last_run = load_snapshot(src["id"])
    already_reported = {doc_id for doc_id, d in last_run.items() if d.get("_expired_seen")}

    if last_run:
        changes = diff(last_run, docs, src["id"])
        title = f"LATEST (published {pub})  vs  LAST RUN ({last_date})"
        n_new = len(changes["added"]) + len(changes["deleted"]) + len(changes["updated"])
        run_note = (f"NEW CHANGES SINCE LAST RUN: +{len(changes['added'])} added, "
                    f"-{len(changes['deleted'])} deleted, ~{len(changes['updated'])} updated"
                    if n_new else "No changes since the last run")
    else:
        changes = empty_changes(len(docs))
        for d in docs:                        # stamp expiry marks so they're saved in the snapshot
            try:
                d["_expired_seen"] = bool(d.get("valid_to")) and date.fromisoformat(d["valid_to"]) < date.today()
            except Exception:
                d["_expired_seen"] = False
        title = f"LATEST (published {pub})  -  FIRST RUN (baseline saved)"
        run_note = "First run - baseline saved (changes will show from the next run)"

    # EXPIRED = still listed but end date already passed, each SUP reported only once
    expired = []
    for d in docs:
        if d["doc_id"] in already_reported or not d.get("valid_to"):
            continue
        try:
            if date.fromisoformat(d["valid_to"]) < date.today():
                expired.append(dict(d))
        except Exception:
            pass
    changes["expired"] = expired
    changes["total"] = len(docs)

    print(f"  [{src['country']}] {title}: +{len(changes['added'])} added  "
          f"-{len(changes['deleted'])} deleted  ~{len(changes['updated'])} updated  "
          f"!{len(changes['expired'])} expired")

    save_snapshot(src["id"], docs)

    block = {"title": title, "diff": changes, "show_expired": True}
    combined = empty_changes(len(docs))
    tag = f"[{title.replace('  ', ' ')}]"
    for kind in ("added", "deleted", "expired"):
        combined[kind] = [dict(d, title=f"{tag} {d['title']}") for d in changes[kind]]
    combined["updated"] = [{"old": u["old"], "new": dict(u["new"], title=f"{tag} {u['new']['title']}")}
                           for u in changes["updated"]]

    return [{
        "source_id":   src["id"],
        "source_name": src["name"],
        "source_url":  src["url"],
        "country":     src["country"],
        "region":      src["region"],
        "diff":        combined,
        "blocks":      [block],
        "run_note":    run_note,
    }], True

# =============================================================
#  JAPAN (JCAB SWIM)  --  login, then chain of issues inside the "AIP in force" package
# =============================================================

JP_LOGIN_URL = "https://top.swim.mlit.go.jp/swim/login"


def swim_login(page, src):
    # Logs in to SWIM. Username/password come from config_new.py (never hard-code them here)
    info = src.get("login", {})
    user, pw = info.get("username", "").strip(), info.get("password", "").strip()
    if not user or not pw:
        print("    Japan: login details missing in config_new.py")
        return False
    page.goto(JP_LOGIN_URL, timeout=90000, wait_until="domcontentloaded")
    page.wait_for_selector("#swm-login-email", timeout=30000)
    page.fill("#swm-login-email", user)
    page.fill("#swm-login-password", pw)
    page.click("button.login-button")
    try:
        # Logged in = we are no longer on the login page
        page.wait_for_url(lambda u: "/swim/login" not in u, timeout=30000)
    except Exception:
        err = page.locator(".swm-login-error").first
        msg = err.inner_text().strip() if err.count() > 0 else ""
        print(f"    Japan: login failed {msg}")
        return False
    print("    Japan: logged in")
    return True


def parse_japan_history(html, base_url):
    # Japan's History page = one table per "Publication date : 29 Oct 2026" heading.
    # Each row: effective date link like "20261029/eAIP/20261101/index.html"
    # The in-force row has a VISIBLE "AIP in force" span (the others are display:none).
    soup = BeautifulSoup(html, "html.parser")
    issues = []
    for h2 in soup.find_all("h2"):
        text = h2.get_text(" ")
        pub = parse_date(text)
        if not pub or "publication date" not in text.lower():
            continue
        table = h2.find_next("table")
        if not table:
            continue
        for tr in table.find_all("tr", id=re.compile(r"^tr-\d{8}$")):
            a = tr.find("a", href=True)
            if not a:
                continue
            flag = tr.find("span", id=re.compile(r"^efct-"))
            style = (flag.get("style") or "").replace(" ", "").lower() if flag else "display:none"
            issues.append({
                "date":     parse_date(a.get_text(" ")),
                "pub":      pub,
                "folder":   a["href"].split("/")[0],      # "20261029" = the publication package
                "eff_code": tr["id"][3:],                 # "20261101"
                "label":    f"Package published {dname(pub)}",
                "in_force": "display:none" not in style,
                "url":      full_url(base_url, a["href"]),
            })
    return issues


def pick_japan_issues(issues):
    # Japan: the SUP list belongs to the PACKAGE (publication date), not the effective date.
    # Every effective date inside one package shows the same SUP list.
    #   current = the "AIP in force" row (its package is the OLD side)
    #   nexts   = one issue from each NEWER package (the NEW side), oldest package first
    # Each one also gets "eff_dates" = all effective dates listed in its package.
    forced = [i for i in issues if i["in_force"] and i["date"]]
    if forced:
        current = forced[0]
    else:
        # Backup if the in-force marker can't be read: newest package, latest date up to today
        cands = [i for i in issues if i["date"] and i["date"] <= date.today()]
        if not cands:
            return None, []
        cands.sort(key=lambda i: (i["pub"], i["date"]), reverse=True)
        current = cands[0]

    def dates_of(folder):
        # All effective dates listed in one package, e.g. [26 NOV, 01 DEC, 24 DEC]
        return sorted({i["date"] for i in issues if i["folder"] == folder and i["date"]})

    newer = {}
    for i in issues:
        if i["date"] and i["pub"] and current["pub"] and i["pub"] > current["pub"]:
            # keep the earliest effective date of each newer package
            if i["folder"] not in newer or i["date"] < newer[i["folder"]]["date"]:
                newer[i["folder"]] = i

    nexts = [dict(i, eff_dates=dates_of(i["folder"]))
             for i in sorted(newer.values(), key=lambda i: i["pub"])]
    current = dict(current, eff_dates=dates_of(current["folder"]))
    return current, nexts


def fetch_japan_sups(page, base_url, issue, code):
    # Opens the issue's frame page (e.g. 20261029/frame/index-en-JP.html#efct=20261101),
    # clicks the "SUPs" tab and reads the SUP table.
    frame_url = urljoin(base_url, f"{issue['folder']}/frame/index-en-JP.html#efct={issue['eff_code']}")
    page.goto("about:blank")      # force a full reload (only the #efct part changes between dates)
    return fetch_issue_sups(page, frame_url, code)


def check_japan_country(src):
    # Japan: compare the NEWEST published package with the package that holds the AIP in force.
    # Effective dates are shown in the block title, and on each added / removed SUP row.
    from playwright.sync_api import sync_playwright
    code = CODES.get(src["id"], "JP")
    next_lists = []

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, args=["--no-sandbox", "--disable-dev-shm-usage"])
        page = browser.new_page(user_agent=HEADERS["User-Agent"])
        try:
            if not swim_login(page, src):
                return None, False

            page.goto(src["url"], timeout=90000, wait_until="domcontentloaded")
            page.wait_for_timeout(4000)
            html, hist_url = page.content(), page.url
            if "Publication date" not in html:
                print("    Japan: History page did not load (login/session problem)")
                return None, False

            current, nexts = pick_japan_issues(parse_japan_history(html, hist_url))
            if not current:
                print("    Japan: could not find the AIP in force")
                return None, False
            print(f"    In force: package pub {current['pub']}  (in force since {current['date']})")

            cur_docs = fetch_japan_sups(page, hist_url, current, code)
            print(f"    In-force package SUPs: {len(cur_docs)}")

            for nx in nexts:
                nx_docs = fetch_japan_sups(page, hist_url, nx, code)
                eff = ", ".join(str(d) for d in nx["eff_dates"])
                print(f"    Newer   : package pub {nx['pub']}  (effective dates: {eff})  -> SUPs: {len(nx_docs)}")
                next_lists.append((nx, nx_docs))
        finally:
            browser.close()

    if not cur_docs:
        print("    0 SUPs in the in-force package -- treating as failed")
        return None, False

    cur_label = (f"IN-FORCE PACKAGE pub {dname(current['pub'])} "
                 f"(in force since {dname(current['date'])})")

    # "Since last run" = has the in-force SUP list changed since the last run?
    last_run = load_snapshot(src["id"])
    if last_run:
        since = diff(last_run, [dict(d) for d in cur_docs], src["id"] + "_lastrun")
        n_new = len(since["added"]) + len(since["deleted"]) + len(since["updated"])
        print(f"    Since last run: +{len(since['added'])} added  "
              f"-{len(since['deleted'])} deleted  ~{len(since['updated'])} updated")
        run_note = (f"NEW CHANGES SINCE LAST RUN: +{len(since['added'])} added, "
                    f"-{len(since['deleted'])} deleted, ~{len(since['updated'])} updated"
                    if n_new else "No changes since the last run")
    else:
        print("    Since last run: first run (nothing to compare yet)")
        run_note = "First run (nothing to compare with yet)"
    save_snapshot(src["id"], cur_docs)

    # One block per newer package: NEW package vs the package before it
    blocks = []
    before_map, before_label = {d["doc_id"]: dict(d) for d in cur_docs}, cur_label
    for nx, nx_docs in next_lists:
        first_eff = dname(nx["eff_dates"][0]) if nx["eff_dates"] else dname(nx["date"])
        eff_list = " / ".join(dname(d) for d in nx["eff_dates"]) or first_eff
        nx_label = f"NEW PACKAGE pub {dname(nx['pub'])} (effective {eff_list})"
        title = f"{nx_label}  vs  {before_label}"

        if not nx_docs:
            print(f"  [{src['country']}] {title}: not checked (0 SUPs)")
            blocks.append({"title": title + "  (NOT CHECKED - could not read)",
                           "diff": empty_changes(), "show_expired": False})
            continue

        nchg = diff(before_map, [dict(d) for d in nx_docs], src["id"] + "_next")
        nchg["expired"] = []      # Japan's SUP list has no end dates
        # Show WHEN each change takes effect on every row
        nchg["added"]   = [dict(d, title=f"{d['title']}  [from {first_eff}]") for d in nchg["added"]]
        nchg["deleted"] = [dict(d, title=f"{d['title']}  [removed from {first_eff}]") for d in nchg["deleted"]]

        print(f"  [{src['country']}] {title}: +{len(nchg['added'])} added  "
              f"-{len(nchg['deleted'])} deleted  ~{len(nchg['updated'])} updated")
        blocks.append({"title": title, "diff": nchg, "show_expired": False})

        before_map, before_label = {d["doc_id"]: dict(d) for d in nx_docs}, f"PACKAGE pub {dname(nx['pub'])}"

    # No newer package published yet -> one empty block instead of "FAILED"
    if not blocks:
        print(f"  [{src['country']}] No newer package published yet")
        blocks.append({"title": f"{cur_label}  -  no newer package published yet",
                       "diff": empty_changes(), "show_expired": False})

    # Combined counts for the Summary sheet + email
    combined = empty_changes(len(cur_docs))
    combined["ending"] = []
    for b in blocks:
        tag = f"[{b['title'].replace('  ', ' ')}]"
        for kind in ("added", "deleted"):
            combined[kind] += [dict(d, title=f"{tag} {d['title']}") for d in b["diff"][kind]]
        combined["updated"] += [{"old": u["old"], "new": dict(u["new"], title=f"{tag} {u['new']['title']}")}
                                for u in b["diff"]["updated"]]

    return [{
        "source_id":   src["id"],
        "source_name": src["name"],
        "source_url":  src["url"],
        "country":     src["country"],
        "region":      src["region"],
        "diff":        combined,
        "blocks":      blocks,
        "run_note":    run_note,
    }], True

# =============================================================
#  FINLAND (Fintraffic)  --  one plain HTML table, no issues/history
#  Read with requests and compared with the last run's snapshot (like Singapore)
# =============================================================

def _fi_date(d, m, y):
    # 26, 11, 2026 -> date (None if not a real date)
    try:
        return date(int(y), int(m), int(d))
    except Exception:
        return None


def parse_finland(html, base_url):
    # Columns: NR/Year | Subject (PDF link) | Validity period
    # Reads EVERY row in the table, however many there are.
    # Validity examples: "1.12.2026 - 14.4.2027", "UFN", "FM 26.11.2026 UFN", "5.5. - 30.12.2026"
    soup = BeautifulSoup(html, "html.parser")
    docs, seen = [], set()
    for tr in soup.find_all("tr"):
        tds = tr.find_all("td")
        if len(tds) < 3:
            continue                                  # header row uses <th>
        num = clean(tds[0].get_text(" "))             # "164/2026"
        did = sup_id("FI", num)
        if not did or did in seen:
            continue
        seen.add(did)
        a = tds[1].find("a", href=True) or tds[0].find("a", href=True)
        title = clean(tds[1].get_text(" "))
        period = clean(tds[2].get_text(" ")).upper()

        vf = vt = None
        full = re.findall(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", period)
        short = re.match(r"(\d{1,2})\.(\d{1,2})\.\s*-\s*(\d{1,2})\.(\d{1,2})\.(\d{4})", period)
        if short:
            # "5.5. - 30.12.2026" -> start has no year, use the end year
            vf = _fi_date(short.group(1), short.group(2), short.group(5))
            vt = _fi_date(short.group(3), short.group(4), short.group(5))
        elif "UFN" in period:
            vf = _fi_date(*full[0]) if full else None   # "FM 26.11.2026 UFN" -> from date only
        elif len(full) >= 2:
            vf, vt = _fi_date(*full[0]), _fi_date(*full[1])
        elif len(full) == 1:
            vf = _fi_date(*full[0])

        docs.append({
            "doc_id":     did,
            "title":      f"{num} - {title}",
            "url":        full_url(base_url, a["href"]) if a else base_url,
            "valid_from": str(vf) if vf else "",
            "valid_to":   str(vt) if vt else "",          # blank = UFN
            "note":       "UFN" if "UFN" in period else "",
        })
    return docs

def parse_cocesna(html, base_url):
    # COCESNA "SUP Vigentes" page: ONE table for 6 Central American countries
    # Columns: No. Internacional | Descripcion (PDF link) | Estado (country) | No. Nacional | Año
    # No validity dates on this page -> only added / deleted / updated are reported
    soup = BeautifulSoup(html, "html.parser")
    docs, seen = [], set()
    for tr in soup.find_all("tr"):
        tds = tr.find_all("td")
        if len(tds) < 5:
            continue
        num = clean(tds[0].get_text(" "))
        # Only real SUP rows like "58/26" (skips the filter row with dropdowns)
        if not re.fullmatch(r"\d{1,3}/\d{2,4}", num):
            continue
        did = sup_id("CS", num)                     # 58/26 -> CS-SUP-58-2026
        if not did or did in seen:
            continue
        seen.add(did)
        a = tds[1].find("a", href=True)
        title = clean(tds[1].get_text(" "))
        country = clean(tds[2].get_text(" ")).upper().replace("BELICE", "BELIZE")
        national = clean(tds[3].get_text(" "))     # country's own number, e.g. 38/2026
        docs.append({
            "doc_id":     did,
            "title":      f"{num} [{country}] (national {national}) - {title}",
            "url":        full_url(base_url, a["href"]) if a else base_url,
            "valid_from": "",
            "valid_to":   "",
            "note":       country,
        })
    return docs

def parse_panama(html, base_url):
    # Panama (AAC) AIS page: plain lists of PDF links, "SUP A" and "SUP C" series
    # e.g. href="AIP PDF COMPLETO/3. SUPLEMENTOS A/SUP A 2026/SUP A 03-26 MPTO IAP suspendido.pdf"
    # Old SUPs are commented out in the page (<!-- -->), so they are skipped automatically.
    # The SUP number is read from the FILE NAME (the link text can be auto-translated by the browser).
    from urllib.parse import unquote
    soup = BeautifulSoup(html, "html.parser")
    docs, seen = [], set()
    for a in soup.find_all("a", href=True):
        fname = unquote(a["href"]).replace("\\", "/").split("/")[-1]
        # Allow a space, dot, "_" or "-" (or nothing) between SUP and the series letter:
        #   "SUP A 03-26", "SUP C03-26", "SUP.C 02-26"
        m = re.match(r"SUP[\s._-]*([AC])\s*(\d{1,3})-(\d{2})", fname, re.I)
        if not m:
            continue                                   # AMDT, AIC and other links
        series, num, yy = m.group(1).upper(), int(m.group(2)), m.group(3)
        did = f"PA-SUP{series}-{num:02d}-20{yy}"       # SUP A 03-26 -> PA-SUPA-03-2026
        if did in seen:
            continue
        seen.add(did)
        title = clean(a.get_text(" ")) or re.sub(r"\.pdf$", "", fname, flags=re.I)
        docs.append({
            "doc_id":     did,
            "title":      title,
            "url":        full_url(base_url, a["href"]),
            "valid_from": "",
            "valid_to":   "",                          # page has no dates
            "note":       f"Series {series}",
        })
    return docs

# Month names in English AND French (first 3-4 letters), ASECNA mixes both
_AS_MONTHS = {"JAN": 1, "FEB": 2, "FEV": 2, "FÉV": 2, "MAR": 3, "APR": 4, "AVR": 4,
              "MAY": 5, "MAI": 5, "JUN": 6, "JUIN": 6, "JUL": 7, "JUIL": 7, "AUG": 8, "AOU": 8, "AOÛ": 8,
              "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12, "DÉC": 12}

# 2-letter ICAO prefix -> country (to tag each SUP; ASECNA lists 17 countries together)
_AS_COUNTRY = {"DB": "BENIN", "DF": "BURKINA FASO", "FK": "CAMEROUN", "FE": "CENTRAFRIQUE",
               "FC": "CONGO", "DI": "COTE D'IVOIRE", "FO": "GABON", "FG": "GUINEE EQUATORIALE",
               "FM": "MADAGASCAR/COMORES", "GA": "MALI", "GQ": "MAURITANIE", "DR": "NIGER",
               "GO": "SENEGAL", "FT": "TCHAD", "DX": "TOGO", "GG": "GUINEE BISSAU"}


def _as_dates(text):
    # Finds dates like "December 09, 2026", "April 05th 2027", "Octobre 02, 2025", "Mars 31, 2028"
    out = []
    for m in re.finditer(r"([A-Za-zÀ-ÿ]{3,})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})", text):
        name = m.group(1).upper()
        mon = _AS_MONTHS.get(name[:4]) or _AS_MONTHS.get(name[:3])
        if mon:
            try:
                out.append(date(int(m.group(3)), mon, int(m.group(2))))
            except ValueError:
                pass
    return out


def _as_country(text):
    # Country from the ICAO code in the subject, e.g. "(DFFD)", "DFED -", "BENIN (DB)"
    for code in re.findall(r"\b(D[BFIRX]|F[CEGKMOT]|G[AGOQ])[A-Z]{0,2}\b", text):
        if code in _AS_COUNTRY:
            return _AS_COUNTRY[code]
    return ""


def parse_asecna(html, base_url):
    # ASECNA SUP page: one list for 17 countries (all NOFs: GO = Dakar, FE, ...)
    # Row 1: number link "145/A/26GO" + period (sometimes with the subject in the same cell)
    # Row 2 (some SUPs): subject row
    # Uses the ENGLISH text (<span class="foreign">), which is what the site shows.
    soup = BeautifulSoup(html, "html.parser")
    docs, seen, pending = [], set(), None

    def english(td):
        sp = td.find("span", class_="foreign") or td.find("span", class_="national") or td
        return clean(sp.get_text(" "))

    for tr in soup.find_all("tr"):
        nr = tr.find("td", class_="SupTable-NRYear-td")
        if nr:
            pending = None
            a = nr.find("a", href=True)
            label = clean(nr.get_text(" "))
            # "145/A/26GO", "AIRAC 97/A/25GO"  (NOTAM CHECKLIST rows are skipped)
            m = re.search(r"(\d{1,3})\s*/\s*([A-Z])\s*/\s*(\d{2})\s*([A-Z]{2})", label)
            if not m or "NOTAM" in label.upper():
                continue
            num, series, yy, nof = int(m.group(1)), m.group(2), m.group(3), m.group(4)
            did = f"AS-{nof}-{series}-{num:03d}-20{yy}"      # e.g. AS-GO-A-145-2026
            if did in seen:
                continue
            seen.add(did)
            per_td = tr.find("td", class_="SupTable-Period-td")
            text = english(per_td) if per_td else ""
            parts = [p.strip() for p in re.split(r"\s+--?\s+", text)]
            dates = _as_dates(" ".join(parts[:2]))
            subject = " - ".join(parts[2:]) if len(parts) > 2 else ""
            perm = "PERM" in " ".join(parts[:2]).upper()
            vf = dates[0] if dates else None
            vt = dates[1] if len(dates) > 1 and not perm else None
            pending = {
                "doc_id":     did,
                "title":      f"{label}" + (f" - {subject}" if subject else ""),
                "url":        full_url(base_url, a["href"]) if a else base_url,
                "valid_from": str(vf) if vf else "",
                "valid_to":   str(vt) if vt else "",
                "note":       "PERM" if perm else "",
                "_subject":   subject,
            }
            docs.append(pending)
            if subject:
                pending = None          # subject already in the same row
            continue
        # Subject row that belongs to the SUP row just above (only the first one is used)
        td = tr.find("td")
        if pending is not None and td and td.find("span", class_="foreign"):
            subj = english(td)
            if subj:
                pending["title"] += f" - {subj}"
                pending["_subject"] = subj
            pending = None

    # Add the country at the start of each title so you can filter in Excel
    for d in docs:
        c = _as_country(d.pop("_subject"))
        if c:
            d["title"] = f"[{c}] {d['title']}"
    return docs

STATIC_PARSERS = {"finland_fintraffic": parse_finland,
                  "cocesna": parse_cocesna,
                  "panama_aac": parse_panama,"asecna": parse_asecna}           # more one-page countries can go here


def check_static_country(src):
    # Opens ONE page with requests, reads the SUP table, compares with the last run
    import requests
    try:
        resp = requests.get(src["url"], headers=HEADERS, timeout=60)
        resp.raise_for_status()
        resp.encoding = resp.apparent_encoding     # Finnish letters (ä, ö) read correctly
    except Exception as e:
        print(f"    Could not open page ({e})")
        return None, False

    # Pick this country's reader (e.g. parse_finland) and read the page with it
    docs = STATIC_PARSERS[src["id"]](resp.text, resp.url)
    print(f"    SUPs found: {len(docs)}")
    if not docs:
        print("    0 SUPs found -- treating as failed")
        return None, False

    last_run = load_snapshot(src["id"])
    already_reported = {i for i, d in last_run.items() if d.get("_expired_seen")}

    if last_run:
        changes = diff(last_run, docs, src["id"])
        title = "LATEST  vs  LAST RUN"
        n_new = len(changes["added"]) + len(changes["deleted"]) + len(changes["updated"])
        run_note = (f"NEW CHANGES SINCE LAST RUN: +{len(changes['added'])} added, "
                    f"-{len(changes['deleted'])} deleted, ~{len(changes['updated'])} updated"
                    if n_new else "No changes since the last run")
    else:
        changes = empty_changes(len(docs))
        for d in docs:                     # stamp expiry marks so they're saved in the snapshot
            try:
                d["_expired_seen"] = bool(d.get("valid_to")) and date.fromisoformat(d["valid_to"]) < date.today()
            except Exception:
                d["_expired_seen"] = False
        title = "LATEST  -  FIRST RUN (baseline saved)"
        run_note = "First run - baseline saved (changes will show from the next run)"

    # EXPIRED = still listed but end date passed, each SUP reported only once
    changes["expired"] = []
    for d in docs:
        if d["doc_id"] in already_reported or not d.get("valid_to"):
            continue
        try:
            if date.fromisoformat(d["valid_to"]) < date.today():
                changes["expired"].append(dict(d))
        except Exception:
            pass
    changes["total"] = len(docs)

    print(f"  [{src['country']}] {title}: +{len(changes['added'])} added  "
          f"-{len(changes['deleted'])} deleted  ~{len(changes['updated'])} updated  "
          f"!{len(changes['expired'])} expired")
    save_snapshot(src["id"], docs)

    block = {"title": title, "diff": changes, "show_expired": True}
    tag = f"[{title.replace('  ', ' ')}]"
    combined = empty_changes(len(docs))
    for kind in ("added", "deleted", "expired"):
        combined[kind] = [dict(d, title=f"{tag} {d['title']}") for d in changes[kind]]
    combined["updated"] = [{"old": u["old"], "new": dict(u["new"], title=f"{tag} {u['new']['title']}")}
                           for u in changes["updated"]]

    return [{
        "source_id": src["id"], "source_name": src["name"], "source_url": src["url"],
        "country": src["country"], "region": src["region"],
        "diff": combined, "blocks": [block], "run_note": run_note,
    }], True

def safe_check(src):
    # Never let one country crash the whole run
    try:
        return check_country(src)
    except Exception as e:
        print(f"  ERROR: {e}")
        return None, False

# =============================================================
#  EXCEL REPORT  --  one sheet per country, one table block per comparison
# =============================================================

def block_bar(ws, row, text, ncols=6):
    # Dark bar that starts each comparison block, e.g. "CURRENT 29 OCT 2026 vs PREVIOUS 01 OCT 2026"
    c = ws.cell(row=row, column=1, value=sanitize(text))
    c.font = Font(name="Arial", bold=True, size=12, color=COLORS["white"])
    c.fill = fill(COLORS["navy"])
    c.alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    ws.row_dimensions[row].height = 24
    return row + 2


def generate_excel_new(all_results, run_time):
    output_dir = resolve_storage_dir(aip_monitor.CFG.OUTPUT_DIR)
    output_dir.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # ---------------- Summary sheet ----------------
    ws = wb.active
    ws.title = "Summary"
    ws.merge_cells("A1:J1")
    ws["A1"].value = "AIP Supplement Monitor (New Countries)  -  Change Report"
    ws["A1"].font = Font(name="Arial", bold=True, size=15, color=COLORS["white"])
    ws["A1"].fill = fill(COLORS["navy"])
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34
    ws.merge_cells("A2:J2")
    ws["A2"].value = f"Generated: {run_time}"
    ws["A2"].font = Font(name="Arial", italic=True, size=9, color="444444")
    ws["A2"].alignment = Alignment(horizontal="center")

    hdrs = ["Region", "Country", "Total SUPs", "Added", "Deleted", "Updated", "Expired",
            "Ending soon", "Comparisons", "Since last run"]

    for c, h in enumerate(hdrs, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font = Font(name="Arial", bold=True, size=10, color=COLORS["white"])
        cell.fill = fill(COLORS["navy"])
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = border()
    change_fills = {4: COLORS["added"], 5: COLORS["deleted"], 6: COLORS["updated"],
                    7: COLORS["expired"], 8: COLORS["updated"]}
    for r, res in enumerate(all_results, 5):
        d = res["diff"]
        comps = "\n".join(b["title"] for b in res.get("blocks", [])) or "FAILED - not scraped"
        vals = [res["region"], res["country"], d["total"], len(d["added"]), len(d["deleted"]),
                len(d["updated"]), len(d["expired"]), len(d.get("ending", [])),
                comps, res.get("run_note", "")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=sanitize(v) if isinstance(v, str) else v)
            cell.font = Font(name="Arial", size=10)
            cell.border = border()
            cell.alignment = Alignment(horizontal="center" if 3 <= c <= 8 else "left",
                                       vertical="center", wrap_text=True)
            if c in change_fills and isinstance(v, int) and v > 0:
                cell.fill = fill(change_fills[c])
        ws.row_dimensions[r].height = 18 * max(1, comps.count("\n") + 1)
    for col, w in zip("ABCDEFGHIJ", [16, 16, 11, 9, 9, 9, 9, 11, 48, 48]):
        ws.column_dimensions[col].width = w

    # ---------------- One sheet per country ----------------
    std_headers = ["Doc ID", "Document Title", "Valid From", "Valid To", "URL"]
    upd_headers = ["Doc ID", "Old Title", "New Title", "Old Valid To", "New Valid To", "URL"]

    def std_row(x):
        return [x["doc_id"], x["title"], x.get("valid_from", ""), x.get("valid_to", ""), x.get("url", "")]

    for res in all_results:
        ws2 = wb.create_sheet(title=res["country"][:28])
        for col, w in zip("ABCDEF", [24, 70, 13, 13, 45, 45]):
            ws2.column_dimensions[col].width = w

        ws2.merge_cells("A1:F1")
        ws2["A1"].value = sanitize(f"{res['source_name']}  -  {date.today()}")
        ws2["A1"].font = Font(name="Arial", bold=True, size=13, color=COLORS["white"])
        ws2["A1"].fill = fill(COLORS["navy"])
        ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws2.row_dimensions[1].height = 28
        ws2.merge_cells("A2:F2")
        ws2["A2"].value = sanitize(f"Source: {res['source_url']}")
        ws2["A2"].font = Font(name="Arial", size=8, color="0563C1", italic=True)
        ws2.merge_cells("A3:F3")
        ws2["A3"].value = sanitize(res.get("run_note", ""))      # "No changes since the last run" etc.
        ws2["A3"].font = Font(name="Arial", bold=True, size=10,
                              color="9C0006" if "NEW CHANGES" in res.get("run_note", "") else "006100")
        row = 5

        if not res.get("blocks"):
            ws2.cell(row=row, column=1, value="FAILED - this country could not be scraped on this run.")
            continue

        for b in res["blocks"]:
            d = b["diff"]
            row = block_bar(ws2, row, b["title"])
            row = write_section(ws2, row, f"NEWLY ADDED  ({len(d['added'])})",
                                [std_row(x) for x in d["added"]], std_headers, COLORS["added"])
            row = write_section(ws2, row, f"DELETED / REMOVED  ({len(d['deleted'])})",
                                [std_row(x) for x in d["deleted"]], std_headers, COLORS["deleted"])
            row = write_section(ws2, row, f"UPDATED  ({len(d['updated'])})",
                                [[u["new"]["doc_id"], u["old"]["title"], u["new"]["title"],
                                  u["old"].get("valid_to", ""), u["new"].get("valid_to", ""),
                                  u["new"].get("url", "")] for u in d["updated"]],
                                upd_headers, COLORS["updated"])
            if b.get("show_expired"):
                # Current block: "EXPIRED"; next blocks: "EXPIRING BEFORE 25 NOV 2026"
                exp_label = b.get("expired_title", "EXPIRED")
                row = write_section(ws2, row, f"{exp_label}  ({len(d['expired'])})",
                                    [std_row(x) + [x.get("note", "")] for x in d["expired"]],
                                    ["Doc ID", "Document Title", "Valid From", "Valid To", "URL", "Note"],
                                    COLORS["expired"])

            row += 1   # gap before the next comparison block

    filepath = output_dir / REPORT_NAME
    try:
        wb.save(filepath)
    except PermissionError:
        filepath = output_dir / f"AIP_Monitor_New_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        wb.save(filepath)
        print(f"\n  NOTE: {REPORT_NAME} was open in Excel, saved as {filepath.name} instead.")
    try:
        shutil.copy(filepath, output_dir / f"AIP_Monitor_New_{date.today():%Y%m%d}.xlsx")
    except Exception:
        pass
    print(f"\n  Excel saved: {filepath}")
    return str(filepath)

# =============================================================
#  FAILED LIST
# =============================================================

def load_failed():
    if not FAILED_FILE.exists():
        return []
    try:
        return json.loads(FAILED_FILE.read_text(encoding="utf-8"))
    except Exception:
        return []


def save_failed(ids):
    if ids:
        FAILED_FILE.write_text(json.dumps(sorted(ids), indent=2), encoding="utf-8")
        print(f"\n  Still failing: {', '.join(sorted(ids))}")
        print("  Run:  python aip_monitor_new.py --retry-failed")
    elif FAILED_FILE.exists():
        FAILED_FILE.unlink()
        print("\n  All sources OK -- cleared failed_sources_new.json")


# =============================================================
#  EMAIL  --  uses config_new.py EMAIL/TEAM if present, else main config.py
# =============================================================

def send_report(all_results, excel_path, run_time):
    if hasattr(NCFG, "EMAIL") or hasattr(NCFG, "TEAM"):
        main_cfg = aip_monitor.CFG
        class _MailCfg:   # small stand-in holding only the email settings
            EMAIL = getattr(NCFG, "EMAIL", getattr(main_cfg, "EMAIL", {}))
            TEAM  = getattr(NCFG, "TEAM",  getattr(main_cfg, "TEAM", []))
        aip_monitor.CFG = _MailCfg    # swapped in memory only -- config.py is never changed
        try:
            send_email(all_results, excel_path, run_time)
        finally:
            aip_monitor.CFG = main_cfg
    else:
        send_email(all_results, excel_path, run_time)


# =============================================================
#  MAIN RUN
# =============================================================

def run(only_ids=None):
    run_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    sources = NCFG.SOURCES
    if only_ids is not None:
        sources = [s for s in sources if s["id"] in only_ids]

    print(f"\n{'='*60}\n  AIP Monitor (NEW)  --  {run_time}")
    print(f"  Playwright: {playwright_available()}")
    print(f"  Checking {len(sources)} source(s)" + ("  [RETRY FAILED ONLY]" if only_ids else ""))
    print(f"{'='*60}")
    if not playwright_available():
        print("  Playwright is required for these sites.")
        return

    # Scrape each country once
    results, ok_map = {}, {}
    for src in sources:
        print(f"\n[{src['region']}] {src['country']}  --  {src['name']}")
        res, ok = safe_check(src)
        ok_map[src["id"]] = ok
        if ok:
            results[src["id"]] = res

    # Retry only failed ones
    rounds = getattr(NCFG, "RETRY_ROUNDS", 2)
    wait = getattr(NCFG, "RETRY_WAIT_SECONDS", 20)
    for rnd in range(1, rounds + 1):
        failed = [s for s in sources if not ok_map[s["id"]]]
        if not failed:
            break
        print(f"\n{'-'*60}\n  Retry round {rnd}/{rounds}: {', '.join(s['id'] for s in failed)}")
        print(f"  Waiting {wait}s...\n{'-'*60}")
        time.sleep(wait)
        for src in failed:
            print(f"\n[RETRY] {src['country']}")
            res, ok = safe_check(src)
            ok_map[src["id"]] = ok
            if ok:
                results[src["id"]] = res

    # Build report rows in config order; failed ones get a FAILED row (no fake changes)
    all_results = []
    for src in sources:
        if src["id"] in results:
            all_results.extend(results[src["id"]])
        else:
            print(f"  [{src['country']}] FAILED -- no changes recorded")
            all_results.append({
                "source_id": src["id"], "source_name": f"{src['name']}  (FAILED - not scraped)",
                "source_url": src["url"], "country": src["country"], "region": src["region"],
                "diff": empty_changes(), "blocks": [], "run_note": "FAILED - not scraped",
            })

    # Remember failures
    still = {sid for sid, ok in ok_map.items() if not ok}
    if only_ids is None:
        save_failed(still)
    else:
        save_failed((set(load_failed()) - set(only_ids)) | still)

    # Excel (own file name, so the main report is never overwritten) + dated copy + email
    excel_path = generate_excel_new(all_results, run_time)   # also saves the dated copy
    send_report(all_results, excel_path, run_time)
    print(f"\n{'='*60}\n")


if __name__ == "__main__":
    # Run only some countries, e.g.:  python aip_monitor_new.py --only japan_swim
    #                                 python aip_monitor_new.py --only japan_swim,korea_koca
    if "--only" in sys.argv:
        i = sys.argv.index("--only")
        ids = sys.argv[i + 1].split(",") if i + 1 < len(sys.argv) else []
        run(only_ids=set(ids))
    elif "--retry-failed" in sys.argv:
        ids = load_failed()
        if not ids:
            print("No failed sources saved -- nothing to retry.")
        else:
            run(only_ids=set(ids))
    else:
        run()
