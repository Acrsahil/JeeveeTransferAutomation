"""
samakhosi_stock.py

Download the current stock of the main warehouse (Samakhosi = WH/Stock) as Excel.
Lists ALL products that are not archived and not on-demand (every product type, also the ones
with 0 stock) unless "only items with stock" is chosen.

    Product Name | Product ID | Free To Use

  * Product Name = same name Odoo shows ("[code] name (variant)")
  * Product ID   = Odoo product.product id
  * Free To Use  = quantity in the warehouse (WH/Stock and its sub-locations)
                   minus reserved - the same stock the transfer tool uses
  * On-demand products are never listed (flagged is_ondemand_product, or on any order with an ondemand_ref).

Used by main.py:
    from samakhosi_stock import save_samakhosi_stock
    result = save_samakhosi_stock(out_dir="output")

Stand-alone:
    python samakhosi_stock.py
    python samakhosi_stock.py --out-dir output --only-in-stock --include-archived
"""

import argparse
import os
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rich.console import Console

from db_config import db_connect
from input import (
    NAME_CTES,
    ONDEMAND_CTE,
    SAM_STOCK_PATTERN,
)  # same name logic + same warehouse pattern

console = Console()

HEADER_FILL = "D9D9D9"
FREE_FILL = "5B9BD5"  # same blue as the Samakhosi column in the transfer sheet

# NOTE: no literal % in this query on purpose (the LIKE pattern is a parameter).
QUERY = (
    r"""
WITH sam_stock AS (
    SELECT
        sq.product_id,
        SUM(sq.quantity)          AS on_hand,
        SUM(sq.reserved_quantity) AS reserved
    FROM stock_quant sq
    JOIN stock_location sl ON sl.id = sq.location_id AND sl.usage = 'internal'
    WHERE sl.complete_name LIKE %(sam_pattern)s
    GROUP BY sq.product_id
),
"""
    + ONDEMAND_CTE
    + r""",
-- every product (any type) that is not archived and not on-demand;
-- products with NO stock are listed too, with 0
scoped AS (
    SELECT pp.id AS product_id
    FROM product_product pp
    JOIN product_template pt ON pt.id = pp.product_tmpl_id
    WHERE (%(include_archived)s OR (pp.active AND pt.active))
      AND (NOT %(only_in_stock)s OR EXISTS (
              SELECT 1 FROM sam_stock s WHERE s.product_id = pp.id AND s.on_hand <> 0))
      AND NOT EXISTS (SELECT 1 FROM ondemand_products od WHERE od.product_id = pp.id)   -- on-demand: never listed
),
"""
    + NAME_CTES
    + r"""
SELECT
    sc.product_id,
    pnp.full_product_name                    AS product_name,
    COALESCE(ss.on_hand - ss.reserved, 0)    AS free_qty
FROM scoped sc
JOIN product_name_parsed pnp ON pnp.product_id = sc.product_id
LEFT JOIN sam_stock ss       ON ss.product_id = sc.product_id
ORDER BY pnp.full_product_name;
"""
)


def _whole_numbers_as_int(series):
    """Show 12.0 as 12 (keeps real decimals if there are any)."""
    series = pd.to_numeric(series, errors="coerce").fillna(0).round(2)
    return series.astype(int) if (series % 1 == 0).all() else series


def fetch_samakhosi_stock(only_in_stock=False, include_archived=False):
    """
    Returns a DataFrame: Product Name | Product ID | Free To Use
    only_in_stock    : False (default) = list ALL products (any type), 0 stock included;
                       True = only products with stock in Samakhosi
    include_archived : also list archived products that still have stock
    """
    params = {
        "sam_pattern": SAM_STOCK_PATTERN,
        "only_in_stock": bool(only_in_stock),
        "include_archived": bool(include_archived),
    }

    conn = db_connect()
    try:
        raw = pd.read_sql(QUERY, conn, params=params)
    finally:
        conn.close()

    return pd.DataFrame(
        {
            "Product Name": raw["product_name"].astype(str),
            "Product ID": raw["product_id"].astype(int),
            "Free To Use": _whole_numbers_as_int(raw["free_qty"]),
        }
    )


def _fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def write_excel(df, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Samakhosi Stock"

    for c, h in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = Font(bold=True)
        cell.fill = _fill(FREE_FILL if h == "Free To Use" else HEADER_FILL)
        cell.alignment = Alignment(horizontal="left" if c == 1 else "center")

    for r, rec in enumerate(df.to_dict("records"), start=2):
        for c, h in enumerate(df.columns, start=1):
            v = rec[h]
            if isinstance(v, str):
                v = ILLEGAL_CHARACTERS_RE.sub(
                    "", v
                )  # Excel rejects some control characters
            ws.cell(row=r, column=c, value=v)

    ws.column_dimensions["A"].width = 70
    for c in range(2, len(df.columns) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 14
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    try:
        wb.save(out_path)
    except PermissionError:
        raise PermissionError(
            f"Cannot write {out_path} - close the file if it is open in Excel and try again."
        )
    return out_path


def save_samakhosi_stock(out_dir=None, only_in_stock=False, include_archived=False):
    """
    Pull the stock and save it as  SamakhosiStock_<Month><Day>.xlsx  in out_dir.
    Returns {'path', 'rows', 'with_stock', 'free'}.
    """
    df = fetch_samakhosi_stock(only_in_stock, include_archived)
    if df.empty:
        raise ValueError("No Samakhosi stock found.")

    out_dir = out_dir or os.getcwd()
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, f"SamakhosiStock_{date.today():%B%d}.xlsx")

    write_excel(df, out_path)

    return {
        "path": out_path,
        "rows": len(df),
        "with_stock": int((df["Free To Use"] > 0).sum()),
        "free": float(df["Free To Use"].sum()),
    }


def main():
    p = argparse.ArgumentParser(
        description="Download Samakhosi (main warehouse) stock as Excel."
    )
    p.add_argument(
        "--out-dir",
        default=".",
        help="Folder for the Excel file (default: current folder)",
    )
    p.add_argument(
        "--only-in-stock",
        action="store_true",
        help="Only products that have stock (default: all products)",
    )
    p.add_argument(
        "--include-archived", action="store_true", help="Also list archived products"
    )
    args = p.parse_args()

    try:
        r = save_samakhosi_stock(
            args.out_dir, args.only_in_stock, args.include_archived
        )
    except Exception as e:
        console.print(f"[red]Error:[/red] {e}")
        raise

    console.print(f"Products    : {r['rows']} ({r['with_stock']} with free stock)")
    console.print(f"Free to use : {r['free']:g}")
    console.print(f"[green]Saved -> {os.path.abspath(r['path'])}[/green]")


if __name__ == "__main__":
    main()
