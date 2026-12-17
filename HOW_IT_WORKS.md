# How it works

This page explains where the numbers come from and which rules produce the transfer quantities.

```
 Database (Odoo, read-only)
        │
        ▼
   input.py  ──►  sales (daily, cached) + stock (live) + product names
        │
        ▼
   logic.py  ──►  transfer calculation ──► Excel file (+ colours) ──► Slack
```

Entry points: the window or `--noui` (`main.py` / `cli.py`) call `input.py` to load the data and `logic.py` to calculate. The Quickee transfer is self-contained in `quickee.py`.

---

## Data sources (transfer)

| Column | Where it comes from |
|---|---|
| **Retail sales** (per month) | POS order lines of the chosen branch: orders with state *paid / done / invoiced*, quantity above 0. The POS configuration is matched by name pattern (e.g. `%Baneshwor%`); the POS called *Jeevee Test* is ignored. |
| **Online sales** (per month) | Order lines of confirmed sale orders (state *sale / done*), quantity above 0. Quickee orders are **included** unless `ONLINE_EXCLUDE_QUICKEE = True` in `input.py`. |
| **Samakhosi stock** | Free stock in the main warehouse: *quantity − reserved quantity* of internal locations matching `WH/Stock%`. Always read live. |
| **Branch stock** | Free stock in the destination branch's locations (e.g. `%JS-BR%` for Baneshwor). Always read live. |
| **Product name** | The name Odoo shows: `[code] name (variant)`, cleaned (invisible characters removed, line breaks/tabs/non-breaking spaces become one space). |

Months are **calendar months in local time** (`Asia/Kathmandu`). *Months of history* = how many months are used; *Include current month* decides whether the month still running counts. Only products that had sales (retail or online) in the period are included in a transfer.

Only active, stockable products (`type = 'product'`) are used; archived and non-stock products are dropped.

---

## Transfer calculation (`logic.py`)

Calculated **per product**, for the chosen branch.

### Step 1 – Retail rule
1. Take the **median** of the monthly retail sales.
2. Daily rate = median ÷ 30. Target = daily rate × **25 days** (`days_want`).
3. The target can never be more than **45 %** of the Samakhosi stock.
4. Subtract what the branch already has. If the branch already has enough, the transfer is 0. (Negative branch stock counts as 0.)
5. If Samakhosi stock is smaller than the quantity to send → 0.
6. Tiny transfers are dropped: a transfer of 1, or a transfer of 2 or less to a branch that has **no** stock, becomes 0.

### Step 2 – Top-up for strong months
1. Find the **best retail month** (`max month qty`).
2. Position = transfer + branch stock.
3. If the position is **below 50 %** of the best month, find the shortfall (best month − position) and add **50 %** of it (rounded up).
4. The result is capped so that *transfer + branch stock* never goes above **45 %** of the Samakhosi stock.
5. The top-up can only **raise** a transfer, never lower it.

### Step 3 – Online products
A product that had **no retail sales in any month** but has online sales uses the online rule instead:
`target = ceil(30 % × online median)`, capped at 45 % of the Samakhosi stock, minus the branch stock (never below 0).
These rows get `basis = Online`; all others get `basis = Retail`. The *Online Based* counter shows how many.

### Step 4 – Final rules
- A transfer of exactly **1 unit** is always set to **0**.
- Rows whose name contains **FREEBIES** stay in the sheet but their transfer is forced to **0**.
- Rows are sorted by the transfer column, **highest first**.

### Previous transfer files
If you add earlier transfer files, their quantities are taken off the **Samakhosi stock** (never below 0) before step 1, so the same stock isn't promised twice. Products are matched by name. The log tells you how many products were reduced, how many hit 0 (the earlier transfer was larger than the stock shown) and how many products in the file were not in this run's data.

### Result file
Columns: `Product Name`, monthly retail columns, monthly online columns, `samakhosi stock`, `<branch> stock`, `<branch> Transfer`, `basis`. Afterwards `format_output` adds a label row (RETAIL SALES / ONLINE SALES / STOCK), colours the blocks (yellow retail, green online, blue Samakhosi stock, orange branch stock) and re-sorts by transfer.

---

## On-demand products

On-demand is marked **on the sale order** (`sale_order.ondemand_ref` is filled).

A product counts as an **on-demand product** when it was sold on on-demand orders (confirmed orders, state *sale / done*) **and never on a regular order**.

| Switch | Transfer | Samakhosi stock download |
|---|---|---|
| **ON** (default) | Nothing is removed | All products |
| **OFF** (`--exclude-on-demand`) | On-demand products are removed from the products that had sales | On-demand products are removed from the full list |

The rule lives in `ON_DEMAND_QUERY` in `input.py` – see [CONFIGURATION](CONFIGURATION.md#on-demand-rule).

---

## Samakhosi stock download

Unlike a transfer, the download is **not** limited to products that sold: it starts from **every active stockable product** (`ALL_PRODUCTS_QUERY`) and adds the free stock of the main warehouse; products with no stock row get **0**. Columns: `product_id`, `product_name`, `free_to_use_quantity` (sorted by name).

---

## Quickee transfer

Built from **quickee orders** (`is_quickee_order = true`) for the last **3 months** (default), using the **delivered** quantity.

1. Delivered quantity is summed per product per month; the sheet gets one column per month.
2. `mid_delivered` = median of those months.
3. Stock is read live for the warehouse (`wh_sam`, `WH/Stock`) and the four Quickee stores: `q_kap`, `q_sam`, `q_baf`, `q_pur` (locations containing `Q-KAP`, `Q-SAM`, `Q-BAF`, `Q-PUR`).
4. For **each store**: if the store's stock is below `mid_delivered`, the need is the difference (otherwise 0). The transfer is the smaller of *the need* and *40 % of the warehouse stock*, whole units, **at most 3 units per store**.
5. Result columns `T_kap`, `T_sam`, `T_baf`, `T_pur`; rows sorted by `mid_delivered`, highest first.
6. Saved as `QuikeeTransferOut_<date_time>.xlsx` in the output folder and sent to Slack.

---

## Sales cache

Reading months of sales from the database every time would be slow, so daily sales are cached in a small SQLite file, **`sales_cache.db`** (next to the scripts).

- Sales are cached **day by day** per source (each branch's retail sales, and online sales). Only the **missing days** are loaded.
- Only **finished days** (up to yesterday) are cached. **Today** is always read live.
- **Stock is always live.**
- Product names are cached and refreshed after 30 days.
- If a setting that changes the numbers is changed (for example `ONLINE_EXCLUDE_QUICKEE`), the affected cache is rebuilt automatically.
- Temporary database errors (for example a read replica cancelling a long query) are retried.

Cache commands (run in the project folder):

| Command | Does |
|---|---|
| `python input.py --update-cache` | Fills the cache for **all** branches and online sales |
| `python input.py --rebuild-cache` | Throws the cache away and loads again |
| `python input.py --location Baneshwor` | Stand-alone check: writes the loaded data to Excel so you can compare numbers |

The first run after a long break is slower because it has to load the missing days.
