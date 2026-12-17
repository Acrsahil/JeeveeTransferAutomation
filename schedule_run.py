"""
schedule_example.py — example of calling StockShift from your OWN script on a schedule.

    python schedule_example.py            # keeps running; every job fires once a day at its time
    python schedule_example.py --once     # run every job once right now, then exit (good for testing)

For real use it is usually more robust to let cron / Windows Task Scheduler start a
script (one job per start) than to keep a Python process alive for weeks. Both ways
use the same functions below - copy this file and change JOBS to what you need.
"""

import argparse
import logging
import time
from datetime import datetime

from stockshift import StockShift

logging.basicConfig(
    filename="stockshift_jobs.log",
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
)
log = logging.getLogger("stockshift")

# One object for all jobs. log=log.info sends every progress line to the log file.
ss = StockShift(out_dir="output", send_slack=True, log=log.info)

TRANSFER_MONTHS = 4


# ── Jobs ───────────────────────────────────────────────────────────────────
def job_update_cache():
    ss.update_cache()  # all branches + online sales -> later jobs are fast


def job_transfers():
    for location in ss.locations():  # or a fixed list: ["Baneshwor", "Pokhara"]
        try:
            r = ss.make_transfer(location, months=TRANSFER_MONTHS)
            log.info("%s: %s items to transfer (%s) -> %s", r.location, r.to_transfer, r.slack, r.out_path)
        except Exception:  # one branch failing must not stop the others
            log.exception("transfer for %s failed", location)


def job_quickee():
    r = ss.make_quickee()
    log.info("quickee: %s items to transfer -> %s", r.to_transfer, r.out_path)


def job_stock_download():
    r = ss.download_stock(include_on_demand=False)
    log.info("stock: %s products -> %s", r.rows, r.out_path)


# (time "HH:MM", job). Jobs run one after another, never in parallel.
JOBS = [
    ("06:30", job_update_cache),
    ("07:00", job_transfers),
    ("07:30", job_quickee),
    ("08:00", job_stock_download),
]


# ── Tiny scheduler (standard library only) ─────────────────────────────────
def run_safely(job):
    try:
        log.info("START %s", job.__name__)
        job()
        log.info("DONE  %s", job.__name__)
    except Exception:
        log.exception("FAILED %s", job.__name__)  # log it and keep the scheduler alive


def run_forever():
    last_run = {}  # job name -> date it last ran
    log.info("scheduler started")
    while True:
        now = datetime.now()
        for at, job in JOBS:
            if now.strftime("%H:%M") == at and last_run.get(job.__name__) != now.date():
                last_run[job.__name__] = now.date()
                run_safely(job)
        time.sleep(20)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--once", action="store_true", help="run every job once now and exit")
    args = parser.parse_args()

    if args.once:
        for _, job in JOBS:
            run_safely(job)
    else:
        run_forever()
