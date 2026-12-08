# =============================================================
#  run_regions.py  --  run ONE region, several countries at the same time,
#                      and send ONE email for that region only
#
#  aip_monitor.py, aip_monitor_new.py, config.py and config_new.py are NOT changed.
#  This file only BORROWS their functions:
#    main tool : fetch_source (scrape), build_results (compare + snapshot), generate_excel
#    new tool  : safe_check (scrape + compare + snapshot), generate_excel_new
#
#  Countries per region and region owners are in regions_config.py
#
#  Run:
#    python run_regions.py --region "Asia Pacific"
#    python run_regions.py --region Europe --retry-failed   -> only this region's failed ones
#    python run_regions.py --check                          -> shows countries missing from regions
# =============================================================

import json
import re
import sys
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment

import config as CFG
import config_new as NCFG
import regions_config as RCFG
import aip_monitor
import aip_monitor_new
from aip_monitor import fill, border, COLORS   # same colours/borders as the main report

BASE_DIR = Path(__file__).resolve().parent


# =============================================================
#  SMALL HELPERS
# =============================================================

def key(name):
    # "Asia Pacific", "asia_pacific", "ASIAPACIFIC" -> "asiapacific" (so typing is forgiving)
    return re.sub(r"[^a-z0-9]", "", (name or "").lower())


def find_region(name):
    # Finds the region in regions_config.py that matches what was typed
    for r in RCFG.REGIONS:
        if key(r) == key(name):
            return r
    return None


def all_sources():
    # Every country from BOTH configs:  id -> ("main" or "new", its settings)
    out = {}
    for s in CFG.get_all_sources():
        out[s["id"]] = ("main", s)
    for s in NCFG.SOURCES:
        out[s["id"]] = ("new", s)
    return out


def file_tag(region):
    # "Asia Pacific" -> "Asia_Pacific" (for file names)
    return re.sub(r"[^A-Za-z0-9]+", "_", region).strip("_")


# =============================================================
#  FAILED LIST  --  one file per region, e.g. failed_Asia_Pacific.json
# =============================================================

def failed_file(region):
    return BASE_DIR / f"failed_{file_tag(region)}.json"


def load_failed(region):
    f = failed_file(region)
    if not f.exists():
        return []
    try:
        return json.loads(f.read_text(encoding="utf-8"))
    except Exception:
        return []


def save_failed(region, ids):
    f = failed_file(region)
    if ids:
        f.write_text(json.dumps(sorted(ids), indent=2), encoding="utf-8")
        print(f"\n  Still failing: {', '.join(sorted(ids))}")
        print(f'  Run:  python run_regions.py --region "{region}" --retry-failed')
    elif f.exists():
        f.unlink()
        print(f"\n  All sources OK -- cleared {f.name}")


# =============================================================
#  PARALLEL SCRAPING
# =============================================================

def scrape_one(kind, src):
    # Runs inside its OWN process (one per country), so countries don't block each other.
    #   main tool -> only scrapes; comparing is done later in the main process
    #   new tool  -> scrapes AND compares (that's how safe_check works)
    # Each country uses its own snapshot file, so running together is safe.
    try:
        if kind == "main":
            data, ok = aip_monitor.fetch_source(src)
        else:
            data, ok = aip_monitor_new.safe_check(src)
    except Exception as e:
        print(f"  ERROR [{src['id']}]: {e}")
        data, ok = None, False
    return data, ok


def scrape_many(jobs, workers):
    # jobs = [(kind, src), ...]   ->   returns {source id: (kind, data, ok)}
    out = {}
    with ProcessPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(scrape_one, kind, src): (kind, src) for kind, src in jobs}
        print(f"  Started {len(jobs)} source(s), {workers} at a time "
              f"(logs from different countries will be mixed)")
        for fut in as_completed(futures):
            kind, src = futures[fut]
            try:
                data, ok = fut.result()
            except Exception as e:          # the whole worker process crashed
                print(f"  ERROR [{src['id']}]: worker crashed ({e})")
                data, ok = None, False
            out[src["id"]] = (kind, data, ok)
            print(f"  >>> [{src['country']}] {'OK' if ok else 'FAILED'}")
    return out


# =============================================================
#  ONE COMBINED EXCEL  --  main + new countries in one file
# =============================================================

def add_new_rows_to_summary(ws, new_results):
    # Adds the new-countries rows UNDER the main tool's rows in the same "Summary" sheet.
    # Main summary columns:  A Region | B Country | C Source | D Total | E Added | F Deleted | G Updated | H Expired
    # 2 extra columns, filled only for the new countries:  I Ending soon | J Since last run
    for col, text, w in (("I", "Ending soon", 11), ("J", "Since last run", 48)):
        cell = ws[f"{col}4"]                  # row 4 = header row of the main summary
        cell.value = text
        cell.font = Font(name="Arial", bold=True, size=10, color=COLORS["white"])
        cell.fill = fill(COLORS["navy"])
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = border()
        ws.column_dimensions[col].width = w

    # Same colours as the main summary when a number is more than 0
    change_fills = {5: COLORS["added"], 6: COLORS["deleted"], 7: COLORS["updated"],
                    8: COLORS["expired"], 9: COLORS["updated"]}
    row = ws.max_row + 1                      # first empty row after the main countries
    for res in new_results:
        d = res["diff"]
        vals = [res["region"], res["country"], res["source_name"], d["total"],
                len(d["added"]), len(d["deleted"]), len(d["updated"]), len(d["expired"]),
                len(d.get("ending", [])), res.get("run_note", "")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=row, column=c, value=v)
            cell.font = Font(name="Arial", size=10)
            cell.border = border()
            cell.alignment = Alignment(horizontal="center" if 4 <= c <= 9 else "left",
                                       vertical="center", wrap_text=(c == 10))
            if c in change_fills and isinstance(v, int) and v > 0:
                cell.fill = fill(change_fills[c])
        ws.row_dimensions[row].height = 18
        row += 1


def merge_excels(main_path, new_path, new_results, out_name):
    # Makes ONE Excel file in the reports folder, e.g. AIP_Monitor_Asia_Pacific_Combined.xlsx
    #   "Summary" = main countries + new countries in one table
    #   then every country sheet from both reports
    # The 2 separate files are not changed (they stay in reports/ as a backup).
    wb = load_workbook(main_path)                  # start from the main report
    add_new_rows_to_summary(wb["Summary"], new_results)

    src_wb = load_workbook(new_path)
    for src in src_wb.worksheets:
        if src.title == "Summary":
            continue                               # its rows are already in the main Summary
        name = src.title
        if name in wb.sheetnames:                  # same sheet name in both files -> add " (2)"
            name = f"{name[:26]} (2)"
        dst = wb.create_sheet(title=name)

        # Copy every cell: value + look (font, colour, border, alignment)
        for row in src.iter_rows():
            for c in row:
                n = dst.cell(row=c.row, column=c.column, value=c.value)
                if c.has_style:
                    # styles must be copied one by one (each file keeps its own style list)
                    n.font, n.fill, n.border = copy(c.font), copy(c.fill), copy(c.border)
                    n.alignment, n.number_format = copy(c.alignment), c.number_format

        # Copy merged cells, column widths and row heights
        for rng in src.merged_cells.ranges:
            dst.merge_cells(str(rng))
        for col, dim in src.column_dimensions.items():
            dst.column_dimensions[col].width = dim.width
        for r, dim in src.row_dimensions.items():
            dst.row_dimensions[r].height = dim.height

    out = Path(main_path).parent / out_name
    try:
        wb.save(out)
    except PermissionError:
        # File is open in Excel -> save with the time in the name instead
        out = out.with_name(f"{out.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        wb.save(out)
        print(f"  {out_name} was open in Excel, saved as {out.name} instead")
    print(f"  Combined Excel saved: {out}")
    return str(out.resolve())

# =============================================================
#  REGION EMAIL  --  goes to the region's team (or config.py TEAM if empty)
# =============================================================

def send_region_email(region, rows, attachments, run_time):
    cfg = getattr(CFG, "EMAIL", {})
    if not cfg.get("enabled"):
        print("[Email] Disabled in config.py")
        return

    team = RCFG.REGIONS[region].get("team") or []
    if not team:
        # No region owner yet -> send to the normal TEAM in config.py
        team = getattr(CFG, "TEAM", [])
        print(f"[Email] No owner set for {region} -- sending to config.py TEAM")
    recipients = [m["email"] for m in team if m.get("email")]
    if not recipients:
        print("[Email] No recipients")
        return

    def n(r, k):
        return len(r["diff"].get(k, []))

    has_changes = any(n(r, "added") + n(r, "deleted") + n(r, "updated") + n(r, "expired") > 0 for r in rows)
    status = "Changes Detected" if has_changes else "No Changes"
    banner = "#92400e" if has_changes else "#14532d"

    def td(v, bg=None, left=False):
        s = "padding:6px 10px;border:1px solid #ddd;" + ("text-align:left" if left else "text-align:center")
        if bg and isinstance(v, int) and v > 0:
            s += f";background:{bg}"
        return f"<td style='{s}'>{v}</td>"

    table = ""
    for r in rows:
        failed = "FAILED" in r.get("source_name", "")
        country = r["country"] + (" <b style='color:#b91c1c'>(FAILED)</b>" if failed else "")
        table += ("<tr>" + td(country, left=True) + td(r["diff"].get("total", 0))
                  + td(n(r, "added"), "#bbf7d0") + td(n(r, "deleted"), "#fecaca")
                  + td(n(r, "updated"), "#fef08a") + td(n(r, "expired"), "#fed7aa")
                  + td(r.get("run_note", "") or "-", left=True) + "</tr>")

    html = f"""<html><body style="font-family:Arial,sans-serif;font-size:13px;color:#222;max-width:1000px;margin:auto">
  <div style="background:#1e3a5f;color:white;padding:14px 20px;border-radius:8px 8px 0 0">
    <h2 style="margin:0">AIP Supplement Monitor - {region}</h2>
    <p style="margin:4px 0 0;font-size:12px;opacity:.8">{run_time}</p></div>
  <div style="background:{banner};color:white;padding:8px 20px;font-weight:bold">{status}</div>
  <div style="padding:18px 20px;border:1px solid #ddd;border-top:none">
    <table style="border-collapse:collapse;width:100%;font-size:12px">
      <tr style="background:#1e3a5f;color:white">
        <th style="padding:7px">Country</th><th style="padding:7px">Total</th>
        <th style="padding:7px">Added</th><th style="padding:7px">Deleted</th><th style="padding:7px">Updated</th>
        <th style="padding:7px">Expired</th><th style="padding:7px">Since last run</th></tr>
      {table}
    </table>
    <p style="margin-top:16px">Full details are in the attached Excel report(s).
      Each country sheet lists the exact SUPs added, deleted, updated and expired.</p>
    <p style="color:#999;font-size:11px;border-top:1px solid #eee;padding-top:10px">Generated by AIP Monitor (run_regions.py).</p>
  </div></body></html>"""

    try:
        import win32com.client as win32
        outlook = win32.Dispatch("outlook.application")
        msg = outlook.CreateItem(0)
        msg.To = "; ".join(recipients)
        msg.Subject = f"{cfg.get('subject_prefix', '[AIP Monitor]')} {region} - {status}"
        msg.HTMLBody = html
        if cfg.get("from_address", "").strip():
            try:
                msg.SentOnBehalfOfName = cfg["from_address"].strip()
            except Exception:
                pass
        for a in attachments:
            msg.Attachments.Add(str(Path(a).resolve()))
        msg.Send()
        print(f"[Email] {region} email sent to {len(recipients)} recipient(s) "
              f"with {len(attachments)} attachment(s)")
    except Exception as e:
        print(f"[Email] Failed: {e}")


# =============================================================
#  MAIN RUN FOR ONE REGION
# =============================================================

def run(region, retry_only=False):
    run_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    srcs = all_sources()

    # 1) The countries of this region (in the order written in regions_config.py)
    jobs = []
    for sid in RCFG.REGIONS[region]["sources"]:
        if sid not in srcs:
            print(f"  WARNING: '{sid}' is in regions_config.py but not in config.py / config_new.py -- skipped")
            continue
        jobs.append(srcs[sid])

    if retry_only:
        failed_ids = set(load_failed(region))
        jobs = [(k, s) for k, s in jobs if s["id"] in failed_ids]
        if not jobs:
            print(f"No failed sources saved for {region} -- nothing to retry.")
            return

    print(f"\n{'='*60}\n  AIP Monitor  --  REGION: {region}  --  {run_time}")
    print(f"  Sources: {', '.join(s['id'] for _, s in jobs)}" + ("  [RETRY FAILED ONLY]" if retry_only else ""))
    print(f"{'='*60}")
    if not jobs:
        print("  No sources in this region yet.")
        return
    if not aip_monitor.playwright_available():
        print("  Playwright is required.")
        return

    workers = getattr(RCFG, "MAX_PARALLEL", 3)

    # 2) Scrape all countries, several at the same time
    fetched = scrape_many(jobs, workers)

    # 3) Retry ONLY the failed ones (also in parallel)
    rounds = getattr(RCFG, "RETRY_ROUNDS", 2)
    wait = getattr(RCFG, "RETRY_WAIT_SECONDS", 20)
    for rnd in range(1, rounds + 1):
        failed_jobs = [(k, s) for k, s in jobs if not fetched[s["id"]][2]]
        if not failed_jobs:
            break
        print(f"\n{'-'*60}\n  Retry round {rnd}/{rounds}: {', '.join(s['id'] for _, s in failed_jobs)}")
        print(f"  Waiting {wait}s...\n{'-'*60}")
        time.sleep(wait)
        fetched.update(scrape_many(failed_jobs, workers))

    # 4) Build the report rows (same steps as the normal tools, in region order)
    print(f"\n{'='*60}\n  Results\n{'='*60}")
    main_results, new_results = [], []
    for kind, src in jobs:
        _, data, ok = fetched[src["id"]]
        if kind == "main":
            # compare with snapshot + save snapshot (exactly like aip_monitor.run)
            main_results.extend(aip_monitor.build_results(src, data, ok))
        elif ok:
            new_results.extend(data)            # already compared inside safe_check
        else:
            print(f"  [{src['country']}] FAILED -- no changes recorded")
            new_results.append({
                "source_id": src["id"], "source_name": f"{src['name']}  (FAILED - not scraped)",
                "source_url": src["url"], "country": src["country"], "region": region,
                "diff": aip_monitor_new.empty_changes(), "blocks": [], "run_note": "FAILED - not scraped",
            })

    # Show this region's name in the reports (e.g. Thailand "Asia" -> "Asia Pacific")
    for r in main_results + new_results:
        r["region"] = region

    # 5) Remember what still failed (this region only)
    save_failed(region, {sid for sid, (_, _, ok) in fetched.items() if not ok})

    # 6) Excel files with the region in the name, so other regions / run_all are never overwritten
    tag = file_tag(region)
    if retry_only:
        tag += f"_Retry_{datetime.now():%Y%m%d_%H%M%S}"
    attachments = []
    if main_results:
        attachments.append(aip_monitor.generate_excel(
            main_results, run_time, filename=f"AIP_Monitor_{tag}_Latest.xlsx", save_dated=False))
    if new_results:
        aip_monitor_new.REPORT_NAME = f"AIP_Monitor_New_{tag}_Latest.xlsx"   # in memory only
        attachments.append(aip_monitor_new.generate_excel_new(new_results, run_time))
        # Both reports made -> join them into ONE Excel file and attach only that
    if len(attachments) == 2:
        try:
            attachments = [merge_excels(attachments[0], attachments[1], new_results,
                                        f"AIP_Monitor_{tag}_Combined.xlsx")]
        except Exception as e:
            print(f"  Could not combine Excel files ({e}) -- attaching both instead")

    # 7) ONE email for this region
    send_region_email(region, main_results + new_results, attachments, run_time)
    print(f"\n{'='*60}\n")


# =============================================================
#  CHECK  --  finds countries not in any region / in two regions
# =============================================================

def check_regions():
    srcs = all_sources()
    where = {}
    for r, info in RCFG.REGIONS.items():
        for sid in info["sources"]:
            where.setdefault(sid, []).append(r)
    missing = [sid for sid in srcs if sid not in where]
    double = {sid: rs for sid, rs in where.items() if len(rs) > 1}
    unknown = [sid for sid in where if sid not in srcs]
    print("Not in any region :", ", ".join(missing) or "none")
    print("In 2+ regions     :", ", ".join(f"{s} ({'/'.join(r)})" for s, r in double.items()) or "none")
    print("Unknown ids       :", ", ".join(unknown) or "none")
    for r, info in RCFG.REGIONS.items():
        print(f"  {r}: {len(info['sources'])} source(s)")


# =============================================================
#  START  (the "if" below is REQUIRED on Windows for parallel runs)
# =============================================================

if __name__ == "__main__":
    args = sys.argv[1:]
    if "--check" in args:
        check_regions()
    elif "--region" in args and args.index("--region") + 1 < len(args):
        typed = args[args.index("--region") + 1]
        region = find_region(typed)
        if not region:
            print(f"Unknown region '{typed}'. Choose from: {', '.join(RCFG.REGIONS)}")
        else:
            run(region, retry_only="--retry-failed" in args)
    else:
        print('Usage:  python run_regions.py --region "Asia Pacific"  [--retry-failed]')
        print("        python run_regions.py --check")
        print(f"Regions: {', '.join(RCFG.REGIONS)}")
