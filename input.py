"""
input.py

Data source for the transfer tool. Pulls everything straight from the database
(no Excel uploads):

    Product Name | <4 months> retail sales | <4 months> online sales | Samakhosi | <Location>

  * retail sales  = POS sales of the chosen location (not Quickee)
  * online sales  = online (sale order) sales
  * Samakhosi     = free stock in the main warehouse (WH/Stock)
  * <Location>    = free stock at the chosen location (the transfer destination)
  * Product Name  = same name Odoo shows ("[code] name (variant)")
  * On-demand products are always excluded: flagged is_ondemand_product, or on any
    order with an ondemand_ref (nothing is transferred or listed for them).

Used by main.py / logic.py:
    from input import get_location_names, load_transfer_input

(Import it with "from input import ..." - not "import input" - so the Python
built-in input() is not shadowed.)

Stand-alone check (writes the data to Excel so you can compare numbers):
    python input.py                       # asks which location
    python input.py --location Baneshwor
    python input.py --location Pokhara --months 4 --exclude-current-month
"""

import argparse
import os
import sys
from dataclasses import dataclass, field
from datetime import date

import pandas as pd
from dateutil.relativedelta import relativedelta
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rich.console import Console

from db_config import db_connect

console = Console()

# ── Config ─────────────────────────────────────────────────────────────────
TIMEZONE = "Asia/Kathmandu"  # months are counted in local time
DEFAULT_MONTHS = 4

# Main warehouse (where transfers are sent from)
SAM_STOCK_PATTERN = "WH/Stock%"

# Set True to leave Quickee orders out of the online sales columns
ONLINE_EXCLUDE_QUICKEE = False

# location name -> POS config name patterns (retail sales)
#                  stock location patterns (stock)
# Patterns are ILIKE patterns. Add a new location here and it shows up
# in the menu automatically.
LOCATIONS = {
    "Baneshwor": {"pos": ["%Baneshwor%"], "stock": ["%JS-BR%"]},
    "Chitwan": {"pos": ["%Chitwan%"], "stock": ["%JS-CH%"]},
    "Pokhara": {"pos": ["%Pokhara%"], "stock": ["%JS-PK%"]},
    "Labim": {"pos": ["%Labim%"], "stock": ["%JS-LB%"]},
}

# Colours (same as the existing transfer sheet)
RETAIL_FILL = "FFFF00"
ONLINE_FILL = "92D050"
SAM_STOCK_FILL = "5B9BD5"
BRANCH_STOCK_FILL = "F4B183"
STOCK_LABEL_FILL = "D9D9D9"

# On-demand products - ALWAYS excluded everywhere (transfer data and Samakhosi stock).
# A product counts as on-demand if it is flagged is_ondemand_product, OR it appears
# on any order that has an ondemand_ref. Used here and in samakhosi_stock.py.
# Defines CTE  ondemand_products(product_id).  No trailing comma.
ONDEMAND_CTE = r"""
ondemand_products AS (
    SELECT pp.id AS product_id
    FROM product_product pp
    WHERE pp.is_ondemand_product
    UNION
    SELECT sol.product_id
    FROM sale_order_line sol
    JOIN sale_order so ON so.id = sol.order_id
    WHERE so.ondemand_ref IS NOT NULL
      AND sol.product_id IS NOT NULL
)
"""

# Shared Odoo-exact product-name SQL (used here and in samakhosi_stock.py).
# Needs a CTE called  scoped(product_id)  defined before it (the caller decides which
# products are in scope); produces
# product_name_parsed(product_id, full_product_name).  No trailing comma.
NAME_CTES = r"""
-- ===================== ODOO-EXACT PRODUCT NAME =====================
name_base AS (
    SELECT
        pp.id AS product_id,
        pp.default_code,
        COALESCE(pt.name::jsonb ->> 'en_US', pt.name::text) AS template_name
    FROM product_product pp
    JOIN scoped sc ON sc.product_id = pp.id
    JOIN product_template pt ON pt.id = pp.product_tmpl_id
),

-- ptavs of each product, minus no_variant attributes
-- Odoo: _without_no_variant_attributes()
name_combo AS (
    SELECT
        pvc.product_product_id AS product_id,
        ptav.id                AS ptav_id,
        ptav.ptav_active,
        ptav.attribute_line_id,
        pa.sequence            AS pa_seq,
        pa.id                  AS pa_id,
        ptal.id                AS ptal_id,
        pav.sequence           AS pav_seq,
        pav.id                 AS pav_id,
        COALESCE(pav.name::jsonb ->> 'en_US', pav.name::text) AS value_name
    FROM product_variant_combination pvc
    JOIN name_base nb
        ON nb.product_id = pvc.product_product_id
    JOIN product_template_attribute_value ptav
        ON ptav.id = pvc.product_template_attribute_value_id
    JOIN product_template_attribute_line ptal
        ON ptal.id = ptav.attribute_line_id
    JOIN product_attribute pa
        ON pa.id = ptal.attribute_id
    JOIN product_attribute_value pav
        ON pav.id = ptav.product_attribute_value_id
    WHERE pa.create_variant <> 'no_variant'
),

-- Odoo: _filter_single_value_lines()
name_combo_flagged AS (
    SELECT
        c.*,
        BOOL_AND(c.ptav_active) OVER (PARTITION BY c.product_id) AS only_active
    FROM name_combo c
),

-- Odoo: _get_combination_name()
-- order = product.template.attribute.value._order
variant_names AS (
    SELECT
        f.product_id,
        STRING_AGG(
            f.value_name, ', '
            ORDER BY f.pa_seq, f.pa_id, f.ptal_id, f.pav_seq, f.pav_id, f.ptav_id
        ) AS variant_name
    FROM name_combo_flagged f
    WHERE (
        SELECT COUNT(*)
        FROM product_template_attribute_value x
        WHERE x.attribute_line_id = f.attribute_line_id
          AND (x.ptav_active OR NOT f.only_active)
    ) > 1
    GROUP BY f.product_id
),

-- Odoo name_get(): "[code] name (variant)"
product_name_parsed AS (
    SELECT
        nb.product_id,
        CASE
            WHEN COALESCE(nb.default_code, '') <> ''
            THEN '[' || nb.default_code || '] '
            ELSE ''
        END
        || nb.template_name
        || CASE
            WHEN COALESCE(vn.variant_name, '') <> ''
            THEN ' (' || vn.variant_name || ')'
            ELSE ''
        END AS full_product_name
    FROM name_base nb
    LEFT JOIN variant_names vn
        ON vn.product_id = nb.product_id
)
"""

# NOTE: no literal % in this query on purpose (all LIKE patterns are passed
# as parameters), so it is safe with pd.read_sql(..., params=...).
QUERY = (
    r"""
WITH retail_sales AS (
    SELECT
        pol.product_id,
        'retail'::text AS source,
        DATE_TRUNC('month', (po.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s)::date AS month_start,
        SUM(pol.qty) AS qty
    FROM pos_order_line pol
    JOIN pos_order po   ON po.id = pol.order_id
    JOIN pos_session ps ON ps.id = po.session_id
    JOIN pos_config pc  ON pc.id = ps.config_id
    WHERE po.state IN ('paid', 'done', 'invoiced')
      AND pol.qty > 0
      AND pc.name ILIKE ANY (%(pos_patterns)s)
      AND pc.name IS DISTINCT FROM 'Jeevee Test'
      AND po.date_order >= %(start)s::timestamp - INTERVAL '1 day'
      AND po.date_order <  %(end)s::timestamp   + INTERVAL '1 day'
      AND (po.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s >= %(start)s
      AND (po.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s <  %(end)s
    GROUP BY 1, 3
),
online_sales AS (
    SELECT
        sol.product_id,
        'online'::text AS source,
        DATE_TRUNC('month', (so.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s)::date AS month_start,
        SUM(sol.product_uom_qty) AS qty
    FROM sale_order_line sol
    JOIN sale_order so ON so.id = sol.order_id
    WHERE so.state IN ('sale', 'done')
      AND sol.product_uom_qty > 0
      AND (NOT %(exclude_quickee)s OR COALESCE(so.is_quickee_order, FALSE) = FALSE)
      AND so.date_order >= %(start)s::timestamp - INTERVAL '1 day'
      AND so.date_order <  %(end)s::timestamp   + INTERVAL '1 day'
      AND (so.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s >= %(start)s
      AND (so.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s <  %(end)s
    GROUP BY 1, 3
),
sales AS (
    SELECT * FROM retail_sales
    UNION ALL
    SELECT * FROM online_sales
),
"""
    + ONDEMAND_CTE
    + r""",
-- On-demand products are always left out (no transfer rows, no stock)
scoped AS (
    SELECT DISTINCT s.product_id
    FROM sales s
    JOIN product_product pp  ON pp.id = s.product_id
    JOIN product_template pt ON pt.id = pp.product_tmpl_id
    WHERE pt.type = 'product'                       -- transfers are for storable products only
      AND NOT EXISTS (
        SELECT 1 FROM ondemand_products od WHERE od.product_id = s.product_id
    )
),
"""
    + NAME_CTES
    + r"""
,

-- free stock = quantity - reserved (same as "Free To Use Quantity")
stock AS (
    SELECT
        sq.product_id,
        SUM(CASE WHEN sl.complete_name LIKE %(sam_pattern)s
                 THEN sq.quantity - sq.reserved_quantity ELSE 0 END) AS sam_stock,
        SUM(CASE WHEN sl.complete_name ILIKE ANY (%(stock_patterns)s)
                 THEN sq.quantity - sq.reserved_quantity ELSE 0 END) AS branch_stock
    FROM stock_quant sq
    JOIN scoped sc ON sc.product_id = sq.product_id
    JOIN stock_location sl ON sl.id = sq.location_id AND sl.usage = 'internal'
    GROUP BY sq.product_id
)

SELECT
    s.product_id,
    pnp.full_product_name AS product_name,
    COALESCE(st.sam_stock, 0)    AS sam_stock,
    COALESCE(st.branch_stock, 0) AS branch_stock,
    s.source,
    s.month_start,
    s.qty
FROM sales s
JOIN product_name_parsed pnp ON pnp.product_id = s.product_id
LEFT JOIN stock st ON st.product_id = s.product_id
ORDER BY s.product_id, s.source, s.month_start;
"""
)


# ── Input ──────────────────────────────────────────────────────────────────
def choose_location(arg=None):
    """Return the canonical location name from --location or an interactive prompt."""
    lookup = {name.lower(): name for name in LOCATIONS}

    if arg:
        name = lookup.get(arg.strip().lower())
        if not name:
            sys.exit(f"Unknown location '{arg}'. Choose from: {', '.join(LOCATIONS)}")
        return name

    names = list(LOCATIONS)
    console.print("[bold]Transfer to which location?[/bold]")
    for i, name in enumerate(names, 1):
        console.print(f"  {i}. {name}")

    while True:
        answer = input("Enter number or name: ").strip()
        if answer.isdigit() and 1 <= int(answer) <= len(names):
            return names[int(answer) - 1]
        if answer.lower() in lookup:
            return lookup[answer.lower()]
        console.print("[red]Not a valid choice, try again.[/red]")


def get_month_starts(months=DEFAULT_MONTHS, include_current=True, today=None):
    """First day of each month in the window, oldest first."""
    today = today or date.today()
    last = today.replace(day=1)
    if not include_current:
        last = last - relativedelta(months=1)
    return [last - relativedelta(months=i) for i in reversed(range(months))]


# ── Data ───────────────────────────────────────────────────────────────────
def fetch_data(conn, location, month_starts):
    cfg = LOCATIONS[location]
    params = {
        "tz": TIMEZONE,
        "start": month_starts[0],
        "end": month_starts[-1] + relativedelta(months=1),  # exclusive
        "pos_patterns": cfg["pos"],
        "stock_patterns": cfg["stock"],
        "sam_pattern": SAM_STOCK_PATTERN,
        "exclude_quickee": ONLINE_EXCLUDE_QUICKEE,
    }
    df = pd.read_sql(QUERY, conn, params=params)
    for col in ("sam_stock", "branch_stock", "qty"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(float)
    return df


def build_wide(df, month_starts):
    """One row per product: retail months, online months, Samakhosi stock, location stock."""
    keys = [d.strftime("%Y-%m") for d in month_starts]
    cols = (
        ["product_name"]
        + [f"r_{k}" for k in keys]
        + [f"o_{k}" for k in keys]
        + ["sam_stock", "branch_stock"]
    )
    if df.empty:
        return pd.DataFrame(columns=cols)

    df = df.copy()
    df["month_key"] = pd.to_datetime(df["month_start"]).dt.strftime("%Y-%m")

    base = df.drop_duplicates("product_id").set_index("product_id")[
        ["product_name", "sam_stock", "branch_stock"]
    ]

    def pivot(source, prefix):
        sub = df[df["source"] == source]
        p = sub.pivot_table(
            index="product_id", columns="month_key", values="qty", aggfunc="sum"
        )
        p = p.reindex(columns=keys).fillna(0.0)
        p.columns = [f"{prefix}_{k}" for k in keys]
        return p

    wide = base.join(pivot("retail", "r")).join(pivot("online", "o")).fillna(0.0)

    r_cols = [f"r_{k}" for k in keys]
    o_cols = [f"o_{k}" for k in keys]
    wide["_r_total"] = wide[r_cols].sum(axis=1)
    wide["_o_total"] = wide[o_cols].sum(axis=1)
    wide = wide.sort_values(["_r_total", "_o_total"], ascending=False, kind="stable")

    return wide[cols].reset_index(drop=True)


# ── Excel ──────────────────────────────────────────────────────────────────
def _num(v):
    v = float(v)
    return int(v) if v.is_integer() else round(v, 2)


def _fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def write_excel(wide, month_starts, location, out_path):
    """
    Same layout as the transfer sheet:
      row 1  : RETAIL SALES | ONLINE SALES | STOCK   (merged, coloured)
      row 2  : Product Name | months | months | Samakhosi | <Location>
      row 3+ : data
    """
    n = len(month_starts)
    keys = [d.strftime("%Y-%m") for d in month_starts]
    labels = [d.strftime("%B %Y") for d in month_starts]

    r_first, r_last = 2, 1 + n
    o_first, o_last = 2 + n, 1 + 2 * n
    s_first, s_last = 2 + 2 * n, 3 + 2 * n  # Samakhosi, <Location>
    last_col = s_last

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    headers = ["Product Name"] + labels + labels + ["Samakhosi", location]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center" if c > 1 else "left")

    def label(first, last, text, color):
        if last > first:
            ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=last)
        cell = ws.cell(row=1, column=first, value=text)
        cell.font = Font(bold=True, size=12)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        for c in range(first, last + 1):
            ws.cell(row=1, column=c).fill = _fill(color)

    label(r_first, r_last, "RETAIL SALES", RETAIL_FILL)
    label(o_first, o_last, "ONLINE SALES", ONLINE_FILL)
    label(s_first, s_last, "STOCK", STOCK_LABEL_FILL)

    r_keys = [f"r_{k}" for k in keys]
    o_keys = [f"o_{k}" for k in keys]

    for r, rec in enumerate(wide.to_dict("records"), start=3):
        name = ILLEGAL_CHARACTERS_RE.sub("", str(rec["product_name"]))
        ws.cell(row=r, column=1, value=name)
        for i, k in enumerate(r_keys):
            ws.cell(row=r, column=r_first + i, value=_num(rec[k]))
        for i, k in enumerate(o_keys):
            ws.cell(row=r, column=o_first + i, value=_num(rec[k]))
        ws.cell(row=r, column=s_first, value=_num(rec["sam_stock"]))
        ws.cell(row=r, column=s_last, value=_num(rec["branch_stock"]))

    last_row = max(ws.max_row, 2)

    # colours + widths (same scheme as logic.format_output)
    for c in range(r_first, r_last + 1):
        for r in range(2, last_row + 1):
            ws.cell(row=r, column=c).fill = _fill(RETAIL_FILL)
    for c in range(o_first, o_last + 1):
        for r in range(2, last_row + 1):
            ws.cell(row=r, column=c).fill = _fill(ONLINE_FILL)
    for c, color in ((s_first, SAM_STOCK_FILL), (s_last, BRANCH_STOCK_FILL)):
        for r in range(2, last_row + 1):
            ws.cell(row=r, column=c).fill = _fill(color)

    ws.column_dimensions["A"].width = 60
    for c in range(2, last_col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 16
    ws.freeze_panes = "B3"

    wb.save(out_path)
    return out_path


# ── Public API (used by main.py) ───────────────────────────────────────────
def get_location_names():
    """Locations shown in the UI dropdown."""
    return list(LOCATIONS)


def pull_wide(location, months=DEFAULT_MONTHS, include_current=True):
    """Connect, run the query, return (wide_df, month_starts). Connection is always closed."""
    if location not in LOCATIONS:
        raise ValueError(
            f"Unknown location '{location}'. Choose from: {', '.join(LOCATIONS)}"
        )
    if months < 1:
        raise ValueError("Months must be at least 1.")

    month_starts = get_month_starts(months, include_current=include_current)

    conn = db_connect()
    try:
        df = fetch_data(conn, location, month_starts)
    finally:
        conn.close()

    return build_wide(df, month_starts), month_starts


def _whole_numbers_as_int(series):
    """Show 12.0 as 12 (keeps real decimals if there are any)."""
    series = pd.to_numeric(series, errors="coerce").fillna(0).round(2)
    return series.astype(int) if (series % 1 == 0).all() else series


@dataclass
class TransferInput:
    """Everything logic.run_transfer needs."""

    data: pd.DataFrame  # Product Name | retail cols | online cols | stock cols
    location: str  # destination, e.g. "Baneshwor"
    retail_cols: list  # e.g. ["August 2026 (retail)", ...]
    online_cols: list  # e.g. ["August 2026 (online)", ...]
    month_starts: list
    warnings: list = field(default_factory=list)


def to_transfer_frame(wide, month_starts, location):
    """Wide data -> the column names logic.py / format_output() work with."""
    keys = [d.strftime("%Y-%m") for d in month_starts]
    labels = [d.strftime("%B %Y") for d in month_starts]
    r_cols = [f"{lab} (retail)" for lab in labels]
    o_cols = [f"{lab} (online)" for lab in labels]

    data = pd.DataFrame({"Product Name": wide["product_name"].astype(str).values})
    for k, col in zip(keys, r_cols):
        data[col] = _whole_numbers_as_int(wide[f"r_{k}"]).values
    for k, col in zip(keys, o_cols):
        data[col] = _whole_numbers_as_int(wide[f"o_{k}"]).values
    data["samakhosi stock"] = _whole_numbers_as_int(wide["sam_stock"]).values
    data[f"{location} stock"] = _whole_numbers_as_int(wide["branch_stock"]).values
    return data, r_cols, o_cols


def load_transfer_input(location, months=DEFAULT_MONTHS, include_current=True):
    """
    Main entry point for the app: location in -> ready-to-calculate data out.
    Raises ValueError with a readable message when there is nothing to transfer.
    """
    wide, month_starts = pull_wide(location, months, include_current)
    if wide.empty:
        raise ValueError(
            f"No sales found for {location} in the last {months} month(s)."
        )

    data, r_cols, o_cols = to_transfer_frame(wide, month_starts, location)

    warnings = []
    if not (data[r_cols].sum(axis=1) > 0).any():
        warnings.append(
            f"No POS sales matched {LOCATIONS[location]['pos']} - "
            f"check the POS name pattern for {location} in LOCATIONS (input.py)."
        )

    return TransferInput(data, location, r_cols, o_cols, month_starts, warnings)


# ── Stand-alone check ──────────────────────────────────────────────────────
def parse_args():
    p = argparse.ArgumentParser(
        description="Pull sales + stock for a transfer location into Excel."
    )
    p.add_argument(
        "--location", help=f"One of: {', '.join(LOCATIONS)} (asked if omitted)"
    )
    p.add_argument(
        "--months",
        type=int,
        default=DEFAULT_MONTHS,
        help=f"How many months of sales history (default {DEFAULT_MONTHS})",
    )
    p.add_argument(
        "--exclude-current-month",
        action="store_true",
        help="Skip the running month (default: it is included)",
    )
    p.add_argument(
        "--out",
        help="Output .xlsx path (default: <Location>_SalesStock_<Month><Day>.xlsx)",
    )
    return p.parse_args()


def main():
    args = parse_args()
    location = choose_location(args.location)
    out_path = args.out or f"{location}_SalesStock_{date.today():%B%d}.xlsx"

    try:
        wide, month_starts = pull_wide(
            location, args.months, not args.exclude_current_month
        )
        console.print(
            f"Location: [bold]{location}[/bold] | "
            f"Months: {month_starts[0]:%B %Y} -> {month_starts[-1]:%B %Y}"
        )

        if wide.empty:
            console.print(
                "[yellow]No sales found for this location / period. Nothing written.[/yellow]"
            )
            return

        write_excel(wide, month_starts, location, out_path)

        r_cols = [c for c in wide.columns if c.startswith("r_")]
        o_cols = [c for c in wide.columns if c.startswith("o_")]
        retail_rows = int((wide[r_cols].sum(axis=1) > 0).sum())
        online_only = int(
            ((wide[r_cols].sum(axis=1) <= 0) & (wide[o_cols].sum(axis=1) > 0)).sum()
        )
        if retail_rows == 0:
            console.print(
                f"[yellow]Warning: no POS sales matched {LOCATIONS[location]['pos']} - "
                f"check the POS name pattern for {location} in LOCATIONS.[/yellow]"
            )

        console.print(f"Products             : {len(wide)}")
        console.print(f"With {location} retail sales : {retail_rows}")
        console.print(f"Online sales only    : {online_only}")
        console.print(f"[green]Saved -> {os.path.abspath(out_path)}[/green]")

    except Exception as e:
        console.print(f"[red]Error:[/red] {e}")
        raise


if __name__ == "__main__":
    main()
