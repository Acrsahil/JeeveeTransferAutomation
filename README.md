# StockShift – Transfer Calculator

StockShift works out **how much stock to move from the main warehouse (Samakhosi) to each branch**, and also produces the **Quickee transfer** and a **Samakhosi stock download**. Everything is read straight from the Odoo database – no Excel uploads.

You can use it in three ways:

| Way | Start with | Good for |
|---|---|---|
| **Window (UI)** | `python main.py` | Doing it by hand |
| **No UI (terminal)** | `python main.py --noui --action ...` | Servers, scheduled jobs, scripts |
| **From your own Python code** | `from stockshift import StockShift` | Schedulers, other projects, custom jobs |

---

## What it can do

| Feature | What you get |
|---|---|
| **Transfer** (per branch) | An Excel sheet with sales history, stock and a *Transfer* quantity for every product that sold. Sent to Slack. |
| **Quickee transfer** | An Excel sheet for the Quickee stores (Q-KAP, Q-SAM, Q-BAF, Q-PUR) based on quickee orders. Sent to Slack. |
| **Samakhosi stock download** | An Excel file with `product_id`, `product_name`, `free_to_use_quantity` for **all** products. |
| **On-demand switch** | Include or leave out on-demand products (transfer and stock download). |
| **Previous transfer files** | Take earlier transfers off the Samakhosi stock before calculating, so the same stock isn't promised twice. |

---

## Project files

| File | Role |
|---|---|
| `main.py` | Starts the program. Window (UI), or hands over to `cli.py` when `--noui` is used. |
| `cli.py` | The no-UI mode: reads the terminal arguments and calls `stockshift.py`. |
| `stockshift.py` | **The module to import** in your own scripts: `StockShift` class with `make_transfer`, `download_stock`, `make_quickee`, … |
| `schedule_example.py` | Example script that runs the jobs on a schedule (copy and adapt). |
| `input.py` | Reads sales and stock from the database (with a daily sales cache). Also builds the Samakhosi stock download. |
| `logic.py` | The transfer calculation and the Excel formatting. |
| `quickee.py` | The Quickee transfer (query, calculation, Excel, Slack). |
| `db_config.py` | Database connection (read-only). |
| `slack.py` | Your Slack helper – must provide `SlackNotifier().send_file(file_path=..., initial_comment=...)`. |
| `edit_outputfile.py`, `filename.py` | Your helpers: `preview_output(path)` and `create_file_name(location)`. |
| `sales_cache.db` | Created automatically next to the scripts (sales cache). Safe to delete – it is rebuilt. |
| `output/` | Default folder for result files. Created automatically. |

> `slack.py`, `edit_outputfile.py` and `filename.py` are not part of this documentation set; they must sit in the same folder as `main.py`.

---

## Install

1. **Python 3.8 or newer.**
2. Install the packages:
   ```bash
   pip install customtkinter pandas openpyxl python-dateutil rich psycopg2-binary python-dotenv
   ```
   (or `pip install -r requirements.txt` if you keep that file up to date). `customtkinter` is only needed for the window – the no-UI mode works without it.
3. Create a `.env` file next to `main.py` with the database settings:
   ```env
   DB_HOST=your-db-host
   DB_PORT=5432
   DB_NAME=odoo
   DB_USER=your-user
   DB_PASSWORD=your-password
   ```
   If a value is missing, `db_config.py` falls back to `localhost`, `5432`, `odoo`, `odoo`, `odoo`.
4. The connection is **read-only**, so the tool can never change Odoo data.

---

## Quick start

**Window**
```bash
python main.py
```
Pick *To Location*, press **Run Transfer Calculation →**. See [docs/UI_GUIDE.md](docs/UI_GUIDE.md).

**No UI**
```bash
python main.py --noui --list-locations
python main.py --noui --action transfer --to Baneshwor
python main.py --noui --action stock
python main.py --noui --action quickee
```
See [docs/CLI_GUIDE.md](docs/CLI_GUIDE.md).

**From your own Python file**
```python
from stockshift import StockShift

ss = StockShift(out_dir="output")
result = ss.make_transfer("Baneshwor", months=4)
print(result.out_path, result.to_transfer)
```
See [docs/PYTHON_API.md](docs/PYTHON_API.md).

---

## More documentation

| Document | Read it to… |
|---|---|
| [docs/UI_GUIDE.md](docs/UI_GUIDE.md) | Use the window step by step |
| [docs/CLI_GUIDE.md](docs/CLI_GUIDE.md) | Run it from the terminal, cron or Task Scheduler |
| [docs/PYTHON_API.md](docs/PYTHON_API.md) | Call it from your own Python code and schedule it |
| [docs/HOW_IT_WORKS.md](docs/HOW_IT_WORKS.md) | Understand the numbers: data sources, calculation rules, on-demand rule, cache |
| [docs/CONFIGURATION.md](docs/CONFIGURATION.md) | Change locations, defaults and rules |
| [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) | Fix common problems |
