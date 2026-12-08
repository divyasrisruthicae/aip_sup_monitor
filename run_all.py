# =============================================================
#  run_all.py  --  runs EVERYTHING in one go and sends ONE email
#
#    1. aip_monitor.py      -> main 17 sources   (its own Excel)
#    2. aip_monitor_new.py  -> Saudi, Korea, Malaysia, Taiwan, Singapore, Japan (its own Excel)
#    3. ONE email to the team: combined summary table + BOTH Excel files attached
#
#  aip_monitor.py and aip_monitor_new.py are NOT changed.
#  Their own emails are switched off (in memory only) while run_all.py runs,
#  so the team gets just this one combined email.
#
#  Run:
#    python run_all.py
# =============================================================

import traceback
from datetime import datetime
from pathlib import Path
from copy import copy
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from aip_monitor import fill, border, COLORS 

import config as CFG
import aip_monitor
import aip_monitor_new

# Collected from both tools: (results list, excel path)
collected = {"main": None, "new": None}


# ---------- catch each tool's results instead of letting it send its own email ----------

def _catch_main(all_results, excel_path, run_time):
    # Replaces aip_monitor.send_email for this run only
    collected["main"] = (all_results, excel_path)
    print("[run_all] Main tool finished -- email held for the combined email")

def _catch_new(all_results, excel_path, run_time):
    # Replaces aip_monitor_new.send_report for this run only
    collected["new"] = (all_results, excel_path)
    print("[run_all] New-countries tool finished -- email held for the combined email")


aip_monitor.send_email = _catch_main
aip_monitor_new.send_report = _catch_new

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


def merge_excels(main_path, new_path, new_results):
    # Makes ONE Excel file: reports/AIP_Monitor_All_Latest.xlsx
    #   "Summary" = main countries + new countries in one table
    #   then every country sheet from both reports
    # The 2 original files are not changed.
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

    out = Path(main_path).parent / "AIP_Monitor_All_Latest.xlsx"
    try:
        wb.save(out)
    except PermissionError:
        # File is open in Excel -> save with the time in the name instead
        out = Path(main_path).parent / f"AIP_Monitor_All_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        wb.save(out)
        print(f"[run_all] AIP_Monitor_All_Latest.xlsx was open, saved as {out.name}")
    print(f"[run_all] Combined Excel saved: {out}")
    return str(out.resolve())

# ---------- the ONE combined email ----------

def send_combined_email(run_time):
    cfg = getattr(CFG, "EMAIL", {})
    if not cfg.get("enabled"):
        print("[Email] Disabled in config.py")
        return
    team = getattr(CFG, "TEAM", [])
    recipients = [m["email"] for m in team]
    if not recipients:
        print("[Email] No recipients in TEAM list")
        return

    # Put both result lists together (main tool first, then new countries)
    rows, attachments = [], []
    for key, label in (("main", "Main monitor"), ("new", "New countries")):
        part = collected.get(key)
        if not part:
            rows.append({"region": "-", "country": f"{label}: DID NOT RUN (see log)",
                         "diff": {"total": 0, "added": [], "deleted": [], "updated": [], "expired": []}})
            continue
        results, path = part
        rows.extend(results)
        if path and Path(path).exists():
            attachments.append(str(Path(path).resolve()))

    # Both reports made -> join them into ONE Excel file and attach only that
    if len(attachments) == 2:
        try:
            attachments = [merge_excels(attachments[0], attachments[1], collected["new"][0])]
        except Exception as e:
            print(f"[run_all] Could not combine Excel files ({e}) -- attaching both instead")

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
        country = f"{r['country']}" + (" <b style='color:#b91c1c'>(FAILED)</b>" if "FAILED" in r.get("source_name", "") else "")
        table += ("<tr>" + td(r.get("region", ""), left=True) + td(country, left=True)
                  + td(r["diff"].get("total", 0))
                  + td(n(r, "added"), "#bbf7d0") + td(n(r, "deleted"), "#fecaca")
                  + td(n(r, "updated"), "#fef08a") + td(n(r, "expired"), "#fed7aa")
                  + td(r.get("run_note", "") or "-", left=True) + "</tr>")

    html = f"""<html><body style="font-family:Arial,sans-serif;font-size:13px;color:#222;max-width:1000px;margin:auto">
  <div style="background:#1e3a5f;color:white;padding:14px 20px;border-radius:8px 8px 0 0">
    <h2 style="margin:0">AIP Supplement Monitor - All Countries</h2>
    <p style="margin:4px 0 0;font-size:12px;opacity:.8">{run_time}</p></div>
  <div style="background:{banner};color:white;padding:8px 20px;font-weight:bold">{status}</div>
  <div style="padding:18px 20px;border:1px solid #ddd;border-top:none">
    <table style="border-collapse:collapse;width:100%;font-size:12px">
      <tr style="background:#1e3a5f;color:white">
        <th style="padding:7px">Region</th><th style="padding:7px">Country</th><th style="padding:7px">Total</th>
        <th style="padding:7px">Added</th><th style="padding:7px">Deleted</th><th style="padding:7px">Updated</th>
        <th style="padding:7px">Expired</th><th style="padding:7px">Since last run</th></tr>
      {table}
    </table>
    <p style="margin-top:16px">Full details are in the attached Excel report.
      (main monitor + new countries). Each country sheet lists the exact SUPs added, deleted, updated and expired.</p>
    <p style="color:#999;font-size:11px;border-top:1px solid #eee;padding-top:10px">Generated by AIP Monitor (run_all.py).</p>
  </div></body></html>"""

    try:
        import win32com.client as win32
        outlook = win32.Dispatch("outlook.application")
        msg = outlook.CreateItem(0)
        msg.To = "; ".join(recipients)
        msg.Subject = f"{cfg.get('subject_prefix', '[AIP Monitor]')} All countries - {status}"
        msg.HTMLBody = html
        if cfg.get("from_address", "").strip():
            try:
                msg.SentOnBehalfOfName = cfg["from_address"].strip()
            except Exception:
                pass
        for a in attachments:
            msg.Attachments.Add(a)
        msg.Send()
        print(f"[Email] Combined email sent to {len(recipients)} recipient(s) with {len(attachments)} attachment(s)")
    except Exception as e:
        print(f"[Email] Failed: {e}")


# ---------- main ----------

if __name__ == "__main__":
    run_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"\n{'#'*60}\n  RUN ALL  --  {run_time}\n{'#'*60}")

    # 1) Main 17 sources -- if it crashes, the new countries still run
    try:
        aip_monitor.run()
    except Exception:
        print("[run_all] Main monitor crashed:")
        traceback.print_exc()

    # 2) New countries
    try:
        aip_monitor_new.run()
    except Exception:
        print("[run_all] New-countries monitor crashed:")
        traceback.print_exc()

    # 3) One email with everything
    send_combined_email(run_time)
    print(f"\n{'#'*60}\n  RUN ALL finished\n{'#'*60}\n")