import argparse
import logging
import time
from datetime import datetime, timedelta, timezone
from stockshift import StockShift
from datetime import datetime
from zoneinfo import ZoneInfo

nepal_time = datetime.now(ZoneInfo("Asia/Kathmandu"))
log = logging.getLogger("stockshift")
schedule = {
        "sunday": "Baneshwor",
        "monday": "Labim",
        "tuesday": "Chitwan",
        "wednesday": "Pokhara",
        "friday": "Quickee"
        }

def run_transfer(hour,minute,location):
    ss = StockShift(out_dir="output", send_slack=True)
    if hour == '17': #and minute > '25':
        try:
            ss.update_cache()
            if location == "Quickee":                      
                r = ss.make_quickee()
            else:
                r = ss.make_transfer(location, months=4)
            print(r.out_path, r.to_transfer, r.slack)
        except Exception:
            log.exception("transfer for %s failed", location)
    else:
        print(f"Not running: it is {hour}:{minute} in Nepal, the job runs only at hour 15")


def main():
    day = nepal_time.strftime("%A").lower()
    times = nepal_time.strftime("%H:%M:%S")
    hour = times.split(':')[0]
    minute = times.split(':')[1]


    while True:
        day = "monday"
        run_transfer(hour,minute,schedule[day])
        break


if __name__ == "__main__":
    main()
