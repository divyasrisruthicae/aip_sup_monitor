# =============================================================
#  scheduler.py  --  runs aip_monitor.py on a schedule
#
#  Usage:
#    python scheduler.py          # runs on the schedule in config.py
#    python scheduler.py --now    # runs once immediately and exits
# =============================================================

import argparse
import time
import schedule
from aip_monitor import run
import config as CFG


def job():
    try:
        run()
    except Exception as e:
        print(f"[Scheduler] Error: {e}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--now", action="store_true", help="Run once immediately")
    args = parser.parse_args()

    if args.now:
        run()
    else:
        freq = CFG.SCHEDULE["frequency"]
        time_str = CFG.SCHEDULE["time"]
        day  = CFG.SCHEDULE.get("day", "monday")

        if freq == "weekly":
            getattr(schedule.every(), day).at(time_str).do(job)
            print(f"[Scheduler] Running every {day} at {time_str}")
        else:
            schedule.every().day.at(time_str).do(job)
            print(f"[Scheduler] Running daily at {time_str}")

        run()  # run once immediately on startup
        while True:
            schedule.run_pending()
            time.sleep(60)
