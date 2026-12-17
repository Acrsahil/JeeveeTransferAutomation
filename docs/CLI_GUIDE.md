# Using it from the terminal (no UI)

Add `--noui` and tell it what to do. No window opens, and tkinter / customtkinter are **not needed**, so it works on a server without a display.

```bash
python main.py                  # window (as always)
python main.py --noui ...       # no window
```

---

## The three actions

### `--action transfer` – transfer sheet for one branch
```bash
python main.py --noui --action transfer --to Baneshwor
```

### `--action stock` – download the Samakhosi stock
```bash
python main.py --noui --action stock
```

### `--action quickee` – Quickee transfer
```bash
python main.py --noui --action quickee
```

And a helper:
```bash
python main.py --noui --list-locations      # prints Baneshwor, Chitwan, Pokhara, Labim
```

---

## All options

| Option | Used by | Meaning |
|---|---|---|
| `--noui` | – | Run without the window |
| `--action {transfer,stock,quickee}` | – | What to do. **Required** with `--noui` |
| `--to LOCATION` | transfer | Destination branch (not case sensitive). **Required** for `transfer` |
| `--months N` | transfer, quickee | Months of history. Transfer default **4**, quickee default **3** |
| `--exclude-current-month` | transfer | Do not count the running month |
| `--exclude-on-demand` | transfer, stock | On-demand switch **OFF** (leave on-demand products out). Without it: ON |
| `--prev-file F1 F2 …` | transfer | Previous transfer file(s) that reduce the Samakhosi stock |
| `--out-dir DIR` | all | Output folder (default: `output` next to the program) |
| `--output FILE` | stock | Exact file to write (`.xlsx` is added if missing) |
| `--no-slack` | transfer, quickee | Do not send the file to Slack |
| `--show-report` | quickee | Also print the sheet as a table in the terminal |
| `--list-locations` | – | Print the locations and exit |

Each action refuses options it does not use, for example `--to` together with `--action stock` stops with a message instead of silently ignoring it.

Using any of these options **without** `--noui` is also an error (it will not open the window).

---

## Examples

```bash
# Transfer for Pokhara, 6 months, without the running month, without on-demand products
python main.py --noui --action transfer --to Pokhara --months 6 \
    --exclude-current-month --exclude-on-demand

# Transfer that first subtracts two earlier transfers, saved to /data/transfers, no Slack
python main.py --noui --action transfer --to Chitwan \
    --prev-file output/old1.xlsx output/old2.xlsx \
    --out-dir /data/transfers --no-slack

# Stock download to a chosen file, without on-demand products
python main.py --noui --action stock --exclude-on-demand --output /data/sam_stock.xlsx

# Quickee, last 2 months, show the table, do not send to Slack
python main.py --noui --action quickee --months 2 --show-report --no-slack
```

On Windows, put the whole command on one line (replace the `\` line breaks with spaces).

---

## What it prints

The terminal shows the same steps as the window's Activity Log, including timing lines:

```
[14:32:05] Making transfer (Pokhara) – START
[14:32:09] Making transfer (Pokhara) – DONE in 4.12 s (4825 products)
✓  Saved → output/….xlsx
```

## Exit codes

| Code | Meaning |
|---|---|
| `0` | Finished OK |
| `1` | Error while running (unknown location, previous file not found, database error, no data…). The message starts with `✗ ERROR:` and goes to the error output. |
| `2` | Wrong arguments (missing `--action`, missing `--to`, an option used with the wrong action…) |

A Slack problem does **not** change the exit code: the file is already saved, so a warning (`⚠ Slack failed (file is saved)`) is printed and the run still counts as OK.

---

## Scheduling

**Linux / macOS (cron)** – transfer for Baneshwor every day at 07:00:
```cron
0 7 * * * cd /path/to/stockshift && /usr/bin/python3 main.py --noui --action transfer --to Baneshwor >> run.log 2>&1
```

**Windows (Task Scheduler)** – *Program*: `python`, *Arguments*: `main.py --noui --action quickee`, *Start in*: the project folder.

Tips:
- Set the working folder to the project folder, so relative paths such as `--prev-file output/old1.xlsx` resolve as expected.
- Keep the **cache fresh** with `python input.py --update-cache` once a day – see [HOW_IT_WORKS](HOW_IT_WORKS.md#sales-cache).
