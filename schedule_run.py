from datetime import datetime
from zoneinfo import ZoneInfo

nepal_time = datetime.now(ZoneInfo("Asia/Kathmandu"))

day = nepal_time.strftime("%A")
time = nepal_time.strftime("%H:%M:%S")
