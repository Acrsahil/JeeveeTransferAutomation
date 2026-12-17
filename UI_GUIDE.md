# Using the window (UI)

Start it with:

```bash
python main.py
```

The window has these parts, from top to bottom: **Transfer Setup → Run → Results → Activity Log**. The coloured dot at the top shows the status (Idle / working / Done ✓ / Error ✗).

---

## 1. Transfer Setup

| Setting | What it does |
|---|---|
| **From Location (Fixed)** | Always *Samakhosi* (the main warehouse). Cannot be changed. |
| **To Location** | The branch that receives the stock. Pick it from the dropdown (Baneshwor, Chitwan, Pokhara, Labim). Required for a transfer. |
| **Months of Sales History** | How many months of sales are used (1–12). Default **4**. |
| **Running Month → Include current month** | Tick to count the month that is still running. The current month is partial, so unticking gives steadier numbers early in the month. |
| **On-demand Products** switch | **ON** (default): nothing is removed. **OFF**: on-demand products are left out. Applies to the transfer **and** the stock download. See [HOW_IT_WORKS](HOW_IT_WORKS.md#on-demand-products). |
| **Previous Transfer File(s)** (optional) | Add earlier transfer files. Their quantities are taken off the Samakhosi stock *before* calculating. Use **Add file(s)…** to pick them and **Clear** to remove them. |
| **Output Folder** | Where result files are saved. Default: the `output` folder next to the program. Use **…** to change it. |

### Download Samakhosi Stock
Press **⬇ Download Samakhosi Stock**, choose where to save, done. The Excel file has three columns:

| `product_id` | `product_name` | `free_to_use_quantity` |
|---|---|---|

- It lists **every active stockable product** (about the full catalogue), not only products that sold.
- `free_to_use_quantity` = quantity − reserved quantity in the main warehouse (`WH/Stock…`). Products with no stock show **0**.
- It respects the **On-demand** switch.

### Make Quickee Transfer
Press **⚡ Make Quickee Transfer**. It uses quickee orders of the **last 3 months**, saves the file in the *Output Folder* and **sends it to Slack**. The On-demand switch does not affect it. Details: [HOW_IT_WORKS](HOW_IT_WORKS.md#quickee-transfer).

---

## 2. Run

Press **Run Transfer Calculation →**. The program:

1. Checks that a *To Location* is selected.
2. Pulls sales and stock from the database (only missing days are loaded – see [cache](HOW_IT_WORKS.md#sales-cache)).
3. If you added previous transfer files, reduces the Samakhosi stock.
4. Calculates the transfer, saves the Excel file, applies colours and sends it to Slack.
5. A message box confirms when it is done.

The Activity Log also shows `Transfer made in X s` and the terminal prints START / DONE lines with the time taken.

## 3. Results

Four counters appear after a run:

| Counter | Meaning |
|---|---|
| **Total Products** | Products in the sheet |
| **To Transfer** | Products with a transfer quantity above 0 |
| **Skipped** | Products with transfer 0 |
| **Online Based** | Products that had no retail sales, so the **online** sales were used instead |

## 4. Activity Log

A running text log of everything that happens: chosen settings, period, number of products, warnings, previous-file summary, saved path. Use **Clear** to empty it.

---

## The result file

Colours in the transfer Excel file:

| Colour | Columns |
|---|---|
| Yellow | Retail sales per month |
| Green | Online sales per month |
| Blue | Samakhosi stock |
| Orange | Branch stock |

Rows are sorted with the **highest transfer first**. A `basis` column shows `Retail` or `Online` – which sales were used for that product.
