# Troubleshooting

## The program

| Problem | Cause / fix |
|---|---|
| `ModuleNotFoundError: customtkinter` | Only the window needs it: `pip install customtkinter`, or use `--noui`. |
| `No module named '_tkinter'` / no display (Linux server) | Use `--noui`. For the window, install tkinter (e.g. `sudo apt install python3-tk`). |
| `error: --to is not used by --action stock` (exit code 2) | An option was used with an action that does not understand it. See the table in [CLI_GUIDE](CLI_GUIDE.md#all-options). |
| `error: … can only be used together with --noui` | You used `--action`, `--to` … without `--noui`. Add `--noui`. |
| `--noui needs --action …` | Tell it what to do: `--action transfer`, `stock` or `quickee`. |
| `Unknown location 'X'. Choose one of: …` | Spelling of `--to`. Run `--list-locations`. |
| `Previous transfer file not found` | Check the path given to `--prev-file`. |

## Database

| Problem | Cause / fix |
|---|---|
| Connection refused / authentication failed | Check `.env` (`DB_HOST`, `DB_PORT`, `DB_NAME`, `DB_USER`, `DB_PASSWORD`). The `.env` file must sit next to `db_config.py`. |
| `relation "…" does not exist` | A query uses a table your Odoo version doesn't have. The message shows the line; look at that query in `input.py` / `quickee.py`. (Example from the past: a Make-To-Order route table was assumed for on-demand – the rule is now based on `sale_order.ondemand_ref`.) |
| `canceling statement due to …` | The database cancelled a long query (read replica). The tool retries automatically; if it keeps failing, run again later or run `--update-cache` first so less has to be read. |

## The numbers

| Problem | Cause / fix |
|---|---|
| "Only ~4,800 products loaded, but we have 40,000+" | A **transfer** only contains products that **sold** in the chosen months. That is intended. The **Samakhosi stock download** is the one that lists every product. |
| `No sales found for X in the last N month(s)` | No sales in that period for that branch. Try more months, tick *Include current month*, or check the branch's patterns in `LOCATIONS`. |
| `No POS sales matched ['%…%']` | The branch's `pos` pattern doesn't match any POS name. Fix `LOCATIONS` in `input.py`. |
| Everything has transfer 0 | Look at the `[diagnostic]` lines in the terminal: they show how many products sell, how many have Samakhosi stock, and how many ended above 0. Typical causes: Samakhosi stock is 0, or the branch already has enough. |
| The on-demand switch OFF removed nothing / too much | Check the rule in `ON_DEMAND_QUERY` – see [CONFIGURATION](CONFIGURATION.md#on-demand-rule). A product sold on both on-demand **and** regular orders is **not** treated as on-demand by default. |
| Numbers look old | Today is live, but earlier days come from the cache. Run `python input.py --rebuild-cache`. |
| First run is slow | The cache is being built. Run `python input.py --update-cache` once (and daily if you run it on a schedule). |
| Quickee says `No quickee orders found in the last N month(s)` | No order with `is_quickee_order = true` in that period. Try a larger `--months`. |

## Slack

| Problem | Cause / fix |
|---|---|
| `⚠ Slack failed (file is saved)` | Sending failed, but the Excel file is already saved in the output folder. Check your `slack.py` settings. Use `--no-slack` to skip it. |
| The window run doesn't send to Slack | The window always sends. The terminal sends unless `--no-slack` is given. |

---

## Notes for maintainers

- `logic.py` currently defines `run_transfer` **twice**; Python uses the **second** one. The first one contains an old "never overwrite an existing file" rule that is therefore not active. Remove the first copy to avoid confusion.
- `cli.py` repeats the steps of the window's transfer run (pull → previous files → calculate → format → Slack) instead of sharing code with `main.py`. If you change those steps in one place, change them in the other.
- `input.py` also has its own stand-alone command-line check (`python input.py --location …`, `--update-cache`, `--rebuild-cache`). That is separate from `main.py --noui`.
- `input.py` has the same name as Python's built-in `input()`. `main.py` imports it with `from input import …` and `cli.py` with `import input as inp`, so the built-in is never shadowed. Keep it that way in new code.
