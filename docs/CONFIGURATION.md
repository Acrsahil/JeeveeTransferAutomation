# Configuration – what you can change

Everything below is a plain setting or query near the top of a file. Change it, save, and start the program again.

---

## Database (`.env`)

| Variable | Default | Meaning |
|---|---|---|
| `DB_HOST` | `localhost` | Server |
| `DB_PORT` | `5432` | Port |
| `DB_NAME` | `odoo` | Database |
| `DB_USER` | `odoo` | User |
| `DB_PASSWORD` | `odoo` | Password |

The connection is opened **read-only** (`db_config.py`).

---

## `input.py` – data settings

| Setting | Default | Meaning |
|---|---|---|
| `TIMEZONE` | `Asia/Kathmandu` | Months and days are counted in this time zone |
| `DEFAULT_MONTHS` | `4` | Default months of history for a transfer |
| `SAM_STOCK_PATTERN` | `WH/Stock%` | Stock locations that count as the main warehouse |
| `ONLINE_EXCLUDE_QUICKEE` | `False` | `True` = leave Quickee orders out of the online sales columns |
| `INCLUDE_TODAY` | `True` | Read today's unfinished sales live |
| `NAME_REFRESH_DAYS` | `30` | Re-read a cached product name after this many days |
| `CACHE_PATH` | `sales_cache.db` next to the script | Where the sales cache lives |

### Locations (add or fix a branch)
```python
LOCATIONS = {
    "Baneshwor": {"pos": ["%Baneshwor%"], "stock": ["%JS-BR%"]},
    "Chitwan":   {"pos": ["%Chitwan%"],   "stock": ["%JS-CH%"]},
    "Pokhara":   {"pos": ["%Pokhara%"],   "stock": ["%JS-PK%"]},
    "Labim":     {"pos": ["%Labim%"],     "stock": ["%JS-LB%"]},
}
```
- `pos` = patterns for the **POS configuration name** (retail sales).
- `stock` = patterns for the branch's **stock location names**.
- Patterns are `ILIKE` patterns (`%` = anything).
- A new entry appears in the window dropdown, in `--list-locations` and in `--to` automatically.

If the log says `No POS sales matched [...]`, the `pos` pattern of that branch is wrong.

### On-demand rule
`ON_DEMAND_QUERY` returns the ids of on-demand products. Default: sold on on-demand orders (`ondemand_ref` set) **and** never on a regular order.

```sql
HAVING BOOL_OR(so.ondemand_ref IS NOT NULL)      -- sold on an on-demand order
   AND NOT BOOL_OR(so.ondemand_ref IS NULL);     -- and never on a regular order
```
- To treat a product as on-demand if it was **ever** sold on-demand, delete the second line (and the `;` moves to the first).
- If on-demand later becomes a flag on the product itself, replace the query with something that returns `product_id` for flagged products, for example:
  ```sql
  SELECT pp.id AS product_id
  FROM product_product pp
  JOIN product_template pt ON pt.id = pp.product_tmpl_id
  WHERE pp.id = ANY(%(ids)s) AND pt.is_on_demand = TRUE;
  ```
  (`%(ids)s` must stay – it is the list of product ids being checked.)

### Which products count as "all products"
`ALL_PRODUCTS_QUERY` (used only by the Samakhosi stock download) = active, stockable products. Change it if your count should include other product types.

---

## `logic.py` – transfer rules

| Setting | Default | Meaning |
|---|---|---|
| `days_want` | `25` | Days of sales to cover with stock at the branch |
| `LOW_THRESHOLD` | `0.50` | Top-up applies when *transfer + branch stock* is below this share of the best month |
| `TOPUP_SHARE` | `0.50` | Share of the shortfall that is added |
| `TOPUP_SAMAKHOSI_CAP` | `0.45` | *Transfer + branch stock* may never exceed this share of the Samakhosi stock (also caps the online rule) |
| `ONLINE_SHARE` | `0.30` | Share of the online median transferred for products with no retail sales |

Colours of the result file: `RETAIL_FILL`, `ONLINE_FILL`, `SAM_STOCK_FILL`, `BRANCH_STOCK_FILL`, `STOCK_LABEL_FILL` (hex codes).

The 45 % cap in the first (retail) step is written directly in the code of `run_transfer`; the named constants above control the top-up and online steps.

---

## `quickee.py` – Quickee rules

| Setting | Default | Meaning |
|---|---|---|
| `QUICKEE_MONTHS` | `3` | History used by the window button and as the `--months` default |
| `transfer_value(...)` | 40 % of warehouse stock, max 3 units | The per-store rule (edit the function to change it) |
| `STOCK_COLS` / the `stock_data` part of `QUERY` | `wh_sam`, `q_kap`, `q_baf`, `q_sam`, `q_pur` | The stores. Their location patterns (`Q-KAP`…) are in the query. |

---

## Output folder and files

- Default output folder: `output/` next to `main.py` (window: *Output Folder* box; terminal: `--out-dir`).
- Transfer file name: decided by `create_file_name()` in your `filename.py`.
- Stock download: `samakhosi_stock_<date_time>.xlsx` (or the file you choose / `--output`).
- Quickee: `QuikeeTransferOut_<date_time>.xlsx`.
