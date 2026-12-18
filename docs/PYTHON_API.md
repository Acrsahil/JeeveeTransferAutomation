# Calling StockShift from your own Python code

`stockshift.py` is the one module meant to be imported. It gives you a small class, `StockShift`, and three one-line functions. Nothing opens a window, so tkinter is not needed – it is the same code that `--noui` uses.

```python
from stockshift import StockShift

ss = StockShift(out_dir="/data/transfers", send_slack=True)

result = ss.make_transfer("Baneshwor", months=4)
print(result.out_path, result.to_transfer, result.slack)
```

Put your script in the same folder as `main.py` (or add that folder to `PYTHONPATH`), together with your `.env`.

---

## The object

```python
StockShift(out_dir=None, send_slack=True, log=print)
```

| Argument | Meaning |
|---|---|
| `out_dir` | Default folder for result files (created if missing). Default: `output/` next to the program. |
| `send_slack` | Default for every call. A single call can override it with its own `send_slack=`. |
| `log` | Where progress lines go: `print` (default), any function that takes one text (e.g. `logging.getLogger("x").info`), or `None` for silent. |

### Methods

| Method | Returns | What it does |
|---|---|---|
| `locations()` | `list[str]` | Branch names, e.g. `['Baneshwor', 'Chitwan', 'Pokhara', 'Labim']` |
| `make_transfer(to, months=None, include_current_month=True, include_on_demand=True, prev_files=None, out_dir=None, send_slack=None)` | `TransferResult` | Transfer sheet Samakhosi → `to` (saved, coloured, sent to Slack) |
| `download_stock(output=None, include_on_demand=True, out_dir=None)` | `StockResult` | Samakhosi stock of **all** products to Excel |
| `get_stock_dataframe(include_on_demand=True)` | pandas `DataFrame` | The same stock, but in memory (no file) |
| `make_quickee(months=None, show_report=False, out_dir=None, send_slack=None)` | `QuickeeResult` | Quickee transfer (saved and sent to Slack) |
| `update_cache(months=None, include_current_month=True, locations=None)` | – | Fill the sales cache for all branches + online so later calls are fast |
| `clear_cache()` | – | Throw the sales cache away (rebuilt on the next run) |

Notes:
- `to` is not case sensitive (`"pokhara"` works).
- `months=None` means the normal default (transfer: 4, quickee: 3).
- `prev_files` is a list of earlier transfer files that reduce the Samakhosi stock – see [UI_GUIDE](UI_GUIDE.md) / the `--prev-file` option.
- `include_on_demand=False` = the on-demand switch **OFF** (see [HOW_IT_WORKS](HOW_IT_WORKS.md#on-demand-products)).

### One-liners

If you don't need to keep an object around:

```python
from stockshift import make_transfer, download_stock, make_quickee

make_transfer("Pokhara", months=6, prev_files=["output/old.xlsx"], send_slack=False)
download_stock(output="/data/sam_stock.xlsx", include_on_demand=False)
make_quickee(months=2, log=None)
```

They accept `out_dir=`, `send_slack=` and `log=` plus the same arguments as the methods.

---

## What you get back

**`TransferResult`**

| Field | Meaning |
|---|---|
| `location` | Branch name (as spelled by the system) |
| `out_path` | The saved Excel file |
| `total`, `to_transfer`, `skipped`, `online_based` | The same four counters as the window |
| `months` | Months of history used |
| `first_month`, `last_month` | First / last month of the period (`datetime.date`) |
| `warnings` | List of warning texts (e.g. POS pattern didn't match) |
| `previous_files` | Summary of the previous files (`None` if not used) |
| `slack` | `"sent"`, `"skipped"` or `"failed: <reason>"` |
| `seconds` | Total time taken |

**`StockResult`**: `out_path`, `rows`, `include_on_demand`, `seconds`.

**`QuickeeResult`**: `out_path`, `rows`, `to_transfer`, `months`, `slack`, `seconds`.

---

## Errors

Errors are raised as normal Python exceptions so your script decides what to do:

| Exception | When |
|---|---|
| `ValueError` | Unknown location; no sales found for the period; no quickee orders found |
| `FileNotFoundError` | A file in `prev_files` doesn't exist |
| database exceptions (`psycopg2…`) | Connection or query problems |

A **Slack failure is not raised** – the Excel file is already saved, so it shows up in `result.slack`.

```python
try:
    r = ss.make_transfer("Pokhara")
except ValueError as e:
    print("Nothing to do:", e)
```

---

## Examples

**A transfer for every branch, one failing doesn't stop the others**
```python
import logging
from stockshift import StockShift

log = logging.getLogger("stockshift")
ss = StockShift(out_dir="output", log=log.info)

for location in ss.locations():
    try:
        r = ss.make_transfer(location, months=4)
        print(location, r.to_transfer, "items ->", r.out_path)
    except Exception:
        log.exception("transfer for %s failed", location)
```

**Stock as a DataFrame (no file)**
```python
df = ss.get_stock_dataframe(include_on_demand=False)
low = df[df["free_to_use_quantity"] < 5]
```

**Different settings for one call**
```python
ss = StockShift(out_dir="output", send_slack=True)
ss.make_transfer("Chitwan", send_slack=False, out_dir="/tmp/test")   # this call only
```

**Same-day chain: update cache, then transfers**
```python
ss.update_cache()
ss.make_transfer("Baneshwor")
ss.make_quickee()
```

---

## Scheduling

`schedule_example.py` is a ready-to-copy script that calls these functions on a schedule:

```bash
python schedule_example.py --once     # run every job once now (test it first)
python schedule_example.py            # keep running; each job fires once a day at its time
```

Inside it, the jobs are plain functions and the times are one list:

```python
JOBS = [
    ("06:30", job_update_cache),
    ("07:00", job_transfers),
    ("07:30", job_quickee),
    ("08:00", job_stock_download),
]
```

A failing job is logged to `stockshift_jobs.log` and the scheduler keeps going.

For production it is usually sturdier to let **cron / Task Scheduler** start a short script (see [CLI_GUIDE](CLI_GUIDE.md#scheduling)). That script can be your own file that imports `stockshift`, or simply the `--noui` command – both do the same work.

> **Run jobs one after another, not in parallel.** They share one sales cache file (`sales_cache.db`).

---

## Which entry point should I use?

| You want… | Use |
|---|---|
| To click | `python main.py` |
| One command from a terminal / cron | `python main.py --noui --action …` |
| To call it from your own Python code, schedulers, other projects | `from stockshift import StockShift` |
