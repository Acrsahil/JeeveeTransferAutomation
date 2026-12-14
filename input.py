"""
input.py

Data source for the transfer tool. Pulls everything straight from the database
(no Excel uploads):

    Product Name | <4 months> retail sales | <4 months> online sales | Samakhosi | <Location>

  * retail sales  = POS sales of the chosen location (not Quickee)
  * online sales  = online (sale order) sales
  * Samakhosi     = free stock in the main warehouse (WH/Stock)
  * <Location>    = free stock at the chosen location (the transfer destination)
  * Product Name  = same name Odoo shows ("[code] name (variant)"), cleaned: invisible
                    characters removed, line breaks / tabs / NBSP -> one space

Sales are cached DAY BY DAY in a local SQLite file (sales_cache.db, next to
this script):
  * the cache remembers which days it already has (per source: each location's
    retail sales + online sales) and only loads the missing days
  * only finished days (up to yesterday) are cached; today is read live
  * stock is always read live (it changes all the time)
  * python input.py --update-cache   fills the cache for ALL locations + online
  * python input.py --rebuild-cache  throws the cache away and loads again

On-demand products:
  * load_transfer_input(..., include_on_demand=False) leaves on-demand products out
  * "on-demand product" = sold on on-demand orders (sale_order.ondemand_ref) and on no
    regular order; defined by ON_DEMAND_QUERY below

Samakhosi stock download:
  * export_samakhosi_stock(path)  ->  product_id | product_name | free_to_use_quantity

Used by main.py / logic.py:
    from input import get_location_names, load_transfer_input, export_samakhosi_stock

(Import it with "from input import ..." - not "import input" - so the Python
built-in input() is not shadowed.)

Stand-alone check (writes the data to Excel so you can compare numbers):
    python input.py                       # asks which location
    python input.py --location Baneshwor
    python input.py --location Pokhara --months 4 --exclude-current-month
    python input.py --update-cache        # all locations + online
    python input.py --rebuild-cache --location Baneshwor
"""

import argparse
import os
import re
import sqlite3
import sys
import time
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

import pandas as pd
from dateutil.relativedelta import relativedelta
from openpyxl import Workbook, load_workbook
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

# On-demand = marked on the sale order (sale_order.ondemand_ref IS NOT NULL).
# A product counts as an ON-DEMAND PRODUCT when it was sold on on-demand orders and
# never on a regular order - see ON_DEMAND_QUERY below to change that rule.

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

# ── Cache settings ─────────────────────────────────────────────────────────
CACHE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sales_cache.db")
NAME_REFRESH_DAYS = 30  # a cached product name older than this is fetched again
INCLUDE_TODAY = True  # today's unfinished sales are read live (never cached)
NAME_CHUNK = 2000  # product ids per name query
STOCK_CHUNK = 5000  # product ids per stock query

# NOTE: no literal % in these queries on purpose (all LIKE patterns are passed
# as parameters), so they are safe with pd.read_sql(..., params=...).

# Daily sales: one row per product per LOCAL day. %(start)s inclusive, %(end)s exclusive.
RETAIL_DAILY_QUERY = r"""
SELECT
    pol.product_id,
    ((po.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s)::date AS day,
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
GROUP BY 1, 2;
"""

ONLINE_DAILY_QUERY = r"""
SELECT
    sol.product_id,
    ((so.date_order AT TIME ZONE 'UTC') AT TIME ZONE %(tz)s)::date AS day,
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
GROUP BY 1, 2;
"""

# Odoo-exact product name for a list of product ids (%(ids)s)
NAME_QUERY = r"""
WITH scoped AS (
    SELECT UNNEST(%(ids)s::int[]) AS product_id
),

-- ===================== ODOO-EXACT PRODUCT NAME =====================
name_base AS (
    SELECT
        pp.id AS product_id,
        pp.default_code,
        COALESCE(pt.name::jsonb ->> 'en_US', pt.name::text) AS template_name
    FROM product_product pp
    JOIN scoped sc ON sc.product_id = pp.id
    JOIN product_template pt ON pt.id = pp.product_tmpl_id
    WHERE pt.type = 'product'
      AND pp.active = TRUE      -- exclude archived variants
      AND pt.active = TRUE      -- exclude archived products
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
),

-- Clean the name so no invisible characters reach the Excel file:
--   zero-width + direction marks, soft hyphen, BOM          -> removed
--   newline, tab, CR, other control chars, NBSP, odd spaces -> single space
--   then repeated spaces are collapsed and the ends trimmed
product_name_clean AS (
    SELECT
        pnp.product_id,
        BTRIM(
            REGEXP_REPLACE(
                REGEXP_REPLACE(
                    pnp.full_product_name,
                    '[\xad\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff]', '', 'g'
                ),
                '[\x01-\x20\x7f-\x9f\xa0\u2000-\u200a\u2028\u2029\u202f\u205f\u3000]+', ' ', 'g'
            )
        ) AS full_product_name
    FROM product_name_parsed pnp
)

SELECT product_id, full_product_name FROM product_name_clean;
"""

# free stock = quantity - reserved (same as "Free To Use Quantity"); always live
STOCK_QUERY = r"""
SELECT
    sq.product_id,
    SUM(CASE WHEN sl.complete_name LIKE %(sam_pattern)s
             THEN sq.quantity - sq.reserved_quantity ELSE 0 END) AS sam_stock,
    SUM(CASE WHEN sl.complete_name ILIKE ANY (%(stock_patterns)s)
             THEN sq.quantity - sq.reserved_quantity ELSE 0 END) AS branch_stock
FROM stock_quant sq
JOIN stock_location sl ON sl.id = sq.location_id AND sl.usage = 'internal'
WHERE sq.product_id = ANY(%(ids)s)
GROUP BY sq.product_id;
"""


# product ids (of %(ids)s) that are ON-DEMAND products: they appear on on-demand
# orders (ondemand_ref set) and on no regular order. Change the HAVING lines if
# your rule is different (e.g. drop the second line = "ever sold on-demand").
ON_DEMAND_QUERY = r"""
SELECT sol.product_id
FROM sale_order_line sol
JOIN sale_order so ON so.id = sol.order_id
WHERE so.state IN ('sale', 'done')
  AND sol.product_id = ANY(%(ids)s)
GROUP BY sol.product_id
HAVING BOOL_OR(so.ondemand_ref IS NOT NULL)
   AND NOT BOOL_OR(so.ondemand_ref IS NULL);
"""

# Every active stockable product - used ONLY by the Samakhosi stock download
ALL_PRODUCTS_QUERY = r"""
SELECT pp.id AS product_id
FROM product_product pp
JOIN product_template pt ON pt.id = pp.product_tmpl_id
WHERE pt.type = 'product'
  AND pp.active = TRUE
  AND pt.active = TRUE;
"""

# Free-to-use quantity of EVERY product in the main warehouse (quantity - reserved)
SAM_STOCK_ALL_QUERY = r"""
SELECT
    sq.product_id,
    SUM(sq.quantity - sq.reserved_quantity) AS free_qty
FROM stock_quant sq
JOIN stock_location sl ON sl.id = sq.location_id AND sl.usage = 'internal'
WHERE sl.complete_name LIKE %(sam_pattern)s
GROUP BY sq.product_id;
"""


def local_today():
    """Today's date in TIMEZONE (falls back to the computer's date)."""
    try:
        from zoneinfo import ZoneInfo

        return datetime.now(ZoneInfo(TIMEZONE)).date()
    except Exception:
        return date.today()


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
    today = today or local_today()
    last = today.replace(day=1)
    if not include_current:
        last = last - relativedelta(months=1)
    return [last - relativedelta(months=i) for i in reversed(range(months))]


def build_wide(df, month_starts):
    """One row per product: retail months, online months, Samakhosi stock, location stock."""
    keys = [d.strftime("%Y-%m") for d in month_starts]
    cols = (
        ["product_name"]
        + [f"o_{k}" for k in keys]
        + [f"r_{k}" for k in keys]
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
      row 1  : ONLINE SALES | RETAIL SALES | STOCK   (merged, coloured)
      row 2  : Product Name | online months | retail months | Samakhosi | <Location>
      row 3+ : data
    """
    n = len(month_starts)
    keys = [d.strftime("%Y-%m") for d in month_starts]
    labels = [d.strftime("%B %Y") for d in month_starts]

    o_first, o_last = 2, 1 + n  # online on the left
    r_first, r_last = 2 + n, 1 + 2 * n  # retail on the right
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

    label(o_first, o_last, "ONLINE SALES", ONLINE_FILL)
    label(r_first, r_last, "RETAIL SALES", RETAIL_FILL)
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


# ── Retry on temporary database errors ────────────────────────────────────
# A read replica can cancel a running query ("canceling statement due to
# conflict with recovery"), or the connection can drop for a moment. These
# errors are temporary, so the query is simply run again on a fresh connection.
MAX_RETRIES = 5  # extra attempts after the first one
RETRY_WAIT = 3  # seconds; grows each time (3, 6, 9, ...)

# PostgreSQL error codes that are worth retrying
_RETRY_PGCODES = {
    "40001",  # serialization failure / conflict with recovery
    "40P01",  # deadlock detected
    "57014",  # query canceled
    "57P01",
    "57P02",
    "57P03",  # admin shutdown / crash / cannot connect now
    "08000",
    "08001",
    "08003",
    "08004",
    "08006",
    "08007",  # connection problems
}
_RETRY_TEXT = (
    "conflict with recovery",
    "recovery is in progress",
    "terminating connection",
    "server closed the connection",
    "connection already closed",
    "connection reset",
    "could not connect",
    "timeout expired",
    "canceling statement",
    "the database system is",
)


def _is_retryable(exc):
    """True if the error (or anything it was raised from) is a temporary DB error."""
    seen = set()
    while exc is not None and id(exc) not in seen:
        seen.add(id(exc))
        if getattr(exc, "pgcode", None) in _RETRY_PGCODES:
            return True
        if type(exc).__name__ in (
            "OperationalError",
            "InterfaceError",
            "SerializationFailure",
            "QueryCanceled",
        ):
            return True
        text = str(exc).lower()
        if any(t in text for t in _RETRY_TEXT):
            return True
        exc = exc.__cause__ or exc.__context__
    return False


def _query_df(sql, params):
    """One attempt: fresh connection -> run query -> close -> DataFrame."""
    conn = db_connect()
    try:
        # No long-lived transaction / snapshot: far fewer recovery conflicts
        # on a read replica. (Ignored if the driver does not support it.)
        try:
            conn.set_session(readonly=True, autocommit=True)
        except Exception:
            pass
        return pd.read_sql(sql, conn, params=params)
    finally:
        try:
            conn.close()
        except Exception:
            pass


def _run_with_retry(func):
    for attempt in range(MAX_RETRIES + 1):
        try:
            return func()
        except Exception as e:
            if attempt >= MAX_RETRIES or not _is_retryable(e):
                raise
            wait = RETRY_WAIT * (attempt + 1)
            console.print(
                f"[yellow]Temporary database error ({type(e).__name__}) - "
                f"retrying in {wait}s (attempt {attempt + 2} of {MAX_RETRIES + 1})...[/yellow]"
            )
            time.sleep(wait)


def _db(sql, params):
    """Run a query with automatic retry on temporary database errors."""
    return _run_with_retry(lambda: _query_df(sql, params))


# ── Cache: SQLite, day by day ──────────────────────────────────────────────
# daily_sales : one row per source / location / day / product (finished days only)
# coverage    : which days are already stored for each source / location, as ONE
#               continuous range (covered_from .. covered_to). A day with no sales
#               is still "covered", so it is never asked for again.
# products    : product names (name NULL = not shown in this report, e.g. archived)
def _cache_connect():
    cc = sqlite3.connect(CACHE_PATH)
    cc.executescript("""
        CREATE TABLE IF NOT EXISTS daily_sales (
            source TEXT NOT NULL, loc TEXT NOT NULL, day TEXT NOT NULL,
            product_id INTEGER NOT NULL, qty REAL NOT NULL,
            PRIMARY KEY (source, loc, day, product_id)
        ) WITHOUT ROWID;
        CREATE TABLE IF NOT EXISTS coverage (
            source TEXT NOT NULL, loc TEXT NOT NULL,
            covered_from TEXT NOT NULL, covered_to TEXT NOT NULL, sig TEXT NOT NULL,
            PRIMARY KEY (source, loc)
        );
        CREATE TABLE IF NOT EXISTS products (
            product_id INTEGER PRIMARY KEY, name TEXT, updated_at TEXT NOT NULL
        );
    """)
    return cc


def clear_cache():
    """Delete the cache file (the next run loads everything again)."""
    if os.path.exists(CACHE_PATH):
        os.remove(CACHE_PATH)
        console.print(f"[yellow]Cache cleared: {CACHE_PATH}[/yellow]")


def _source_spec(source, location):
    """-> (sql, extra params, cache 'loc' key, signature of the settings used)."""
    if source == "retail":
        pos = LOCATIONS[location]["pos"]
        return (
            RETAIL_DAILY_QUERY,
            {"pos_patterns": pos},
            location,
            f"{TIMEZONE}|{'|'.join(pos)}",
        )
    return (
        ONLINE_DAILY_QUERY,
        {"exclude_quickee": ONLINE_EXCLUDE_QUICKEE},
        "",
        f"{TIMEZONE}|quickee={ONLINE_EXCLUDE_QUICKEE}",
    )


def _fetch_days(sql, extra, start, end):
    """Daily sales from the database for start..end (both inclusive)."""
    params = {"tz": TIMEZONE, "start": start, "end": end + timedelta(days=1), **extra}
    df = _db(sql, params)
    df["qty"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0).astype(float)
    df["product_id"] = df["product_id"].astype(int)
    df["day"] = pd.to_datetime(df["day"]).dt.date
    return df


def _month_chunks(start, end):
    """Split start..end into pieces that do not cross a month end."""
    out, cur = [], start
    while cur <= end:
        nxt = cur.replace(day=1) + relativedelta(months=1)
        out.append((cur, min(end, nxt - timedelta(days=1))))
        cur = nxt
    return out


def _sync_source(cc, source, location, win_start, win_end):
    """
    Make sure win_start..win_end (finished days) are in the cache for one source.
    Looks at the dates already stored and loads ONLY the missing ones.
    """
    sql, extra, loc, sig = _source_spec(source, location)
    label = f"{source} ({location})" if source == "retail" else source

    def wipe():
        cc.execute("DELETE FROM daily_sales WHERE source=? AND loc=?", (source, loc))
        cc.execute("DELETE FROM coverage WHERE source=? AND loc=?", (source, loc))
        cc.commit()

    row = cc.execute(
        "SELECT covered_from, covered_to, sig FROM coverage WHERE source=? AND loc=?",
        (source, loc),
    ).fetchone()
    if row and row[2] != sig:
        console.print(
            f"[yellow]{label}: settings changed - cache for it rebuilt.[/yellow]"
        )
        wipe()
        row = None
    if row:
        cf, ct = date.fromisoformat(row[0]), date.fromisoformat(row[1])
        if ct < win_start - timedelta(days=1) or cf > win_end + timedelta(days=1):
            wipe()
            row = None  # stored days are far away: start over

    if row is None:
        tasks = _month_chunks(win_start, win_end)
    else:
        tasks = []
        if win_start < cf:  # older days missing
            tasks += list(reversed(_month_chunks(win_start, cf - timedelta(days=1))))
        if win_end > ct:  # newer days missing
            tasks += _month_chunks(ct + timedelta(days=1), win_end)

    if not tasks:
        console.print(
            f"[green]{label}: already cached up to {ct:%d %b %Y} - nothing to load.[/green]"
        )
        return

    for s, e in tasks:
        console.print(f"[cyan]{label}: loading {s:%d %b %Y} -> {e:%d %b %Y}...[/cyan]")
        df = _fetch_days(sql, extra, s, e)
        cc.execute(
            "DELETE FROM daily_sales WHERE source=? AND loc=? AND day BETWEEN ? AND ?",
            (source, loc, s.isoformat(), e.isoformat()),
        )
        cc.executemany(
            "INSERT OR REPLACE INTO daily_sales (source, loc, day, product_id, qty) VALUES (?,?,?,?,?)",
            [
                (source, loc, d.isoformat(), int(p), float(q))
                for p, d, q in zip(df["product_id"], df["day"], df["qty"])
            ],
        )
        cur = cc.execute(
            "SELECT covered_from, covered_to FROM coverage WHERE source=? AND loc=?",
            (source, loc),
        ).fetchone()
        if cur is None:
            cc.execute(
                "INSERT INTO coverage VALUES (?,?,?,?,?)",
                (source, loc, s.isoformat(), e.isoformat(), sig),
            )
        else:
            cc.execute(
                "UPDATE coverage SET covered_from=?, covered_to=? WHERE source=? AND loc=?",
                (min(cur[0], s.isoformat()), max(cur[1], e.isoformat()), source, loc),
            )
        cc.commit()  # progress is kept even if a later piece fails


def _read_window(cc, location, start, end):
    """Cached sales of the window, summed per product / source / month."""
    df = pd.read_sql_query(
        """
        SELECT product_id, source, substr(day, 1, 7) || '-01' AS month_start, SUM(qty) AS qty
        FROM daily_sales
        WHERE day BETWEEN ? AND ?
          AND ((source = 'retail' AND loc = ?) OR (source = 'online' AND loc = ''))
        GROUP BY product_id, source, month_start
        """,
        cc,
        params=(start.isoformat(), end.isoformat(), location),
    )
    df["month_start"] = pd.to_datetime(df["month_start"]).dt.date
    return df


def _load_today(location, today):
    """Today's (unfinished) sales, straight from the database. Not cached."""
    parts = []
    for source in ("retail", "online"):
        sql, extra, _, _ = _source_spec(source, location)
        d = _fetch_days(sql, extra, today, today)
        d["source"] = source
        parts.append(d)
    df = pd.concat(parts, ignore_index=True)
    df["month_start"] = today.replace(day=1)
    return df[["product_id", "source", "month_start", "qty"]]


def _get_names(cc, ids):
    """product_id -> name. Missing / old names are fetched, the rest come from the cache."""
    now = datetime.now()
    cutoff = (now - timedelta(days=NAME_REFRESH_DAYS)).isoformat()
    names = {
        pid: nm
        for pid, nm in cc.execute(
            "SELECT product_id, name FROM products WHERE updated_at >= ?", (cutoff,)
        )
    }
    missing = [i for i in ids if i not in names]
    if missing:
        console.print(
            f"[cyan]Product names: loading {len(missing)} new / old name(s)...[/cyan]"
        )
    for k in range(0, len(missing), NAME_CHUNK):
        chunk = missing[k : k + NAME_CHUNK]
        df = _db(NAME_QUERY, {"ids": chunk})
        found = dict(zip(df["product_id"].astype(int), df["full_product_name"]))
        stamp = now.isoformat()
        cc.executemany(
            "INSERT OR REPLACE INTO products (product_id, name, updated_at) VALUES (?,?,?)",
            [(i, found.get(i), stamp) for i in chunk],
        )
        cc.commit()
        for i in chunk:
            names[i] = found.get(i)
    return names


def _get_stock(location, ids):
    """Free stock (main warehouse + chosen location), always live."""
    cfg = LOCATIONS[location]
    parts = []
    for k in range(0, len(ids), STOCK_CHUNK):
        chunk = ids[k : k + STOCK_CHUNK]
        parts.append(
            _db(
                STOCK_QUERY,
                {
                    "ids": chunk,
                    "sam_pattern": SAM_STOCK_PATTERN,
                    "stock_patterns": cfg["stock"],
                },
            )
        )
    if not parts:
        return pd.DataFrame(columns=["product_id", "sam_stock", "branch_stock"])
    st = pd.concat(parts, ignore_index=True)
    st["product_id"] = st["product_id"].astype(int)
    for c in ("sam_stock", "branch_stock"):
        st[c] = pd.to_numeric(st[c], errors="coerce").fillna(0).astype(float)
    return st


def _window(month_starts, today):
    """-> (first day, last FINISHED day, whether today is inside the window)."""
    win_start = month_starts[0]
    win_end = month_starts[-1] + relativedelta(months=1) - timedelta(days=1)
    complete_end = min(win_end, today - timedelta(days=1))
    today_in = INCLUDE_TODAY and win_start <= today <= win_end
    return win_start, complete_end, today_in


def update_cache(months=DEFAULT_MONTHS, include_current=True, locations=None):
    """Fill / extend the cache for online sales + every location's retail sales."""
    month_starts = get_month_starts(months, include_current)
    win_start, complete_end, _ = _window(month_starts, local_today())
    if complete_end < win_start:
        console.print("Nothing to cache yet for this window.")
        return
    cc = _cache_connect()
    try:
        _sync_source(cc, "online", next(iter(LOCATIONS)), win_start, complete_end)
        for loc in locations or LOCATIONS:
            _sync_source(cc, "retail", loc, win_start, complete_end)
    finally:
        cc.close()


def _get_all_product_ids():
    """Ids of every active stockable product (also the ones with no sales / no stock)."""
    df = _db(ALL_PRODUCTS_QUERY, None)
    return sorted({int(i) for i in df["product_id"]})


def _get_on_demand_ids(ids):
    """Set of product ids (out of ids) that are on-demand products."""
    found = set()
    ids = [int(i) for i in ids]
    for k in range(0, len(ids), STOCK_CHUNK):
        df = _db(
            ON_DEMAND_QUERY,
            {"ids": ids[k : k + STOCK_CHUNK]},
        )
        found.update(int(i) for i in df["product_id"])
    return found


def pull_wide(location, months=DEFAULT_MONTHS, include_current=True, include_on_demand=True):
    """
    Cached daily sales + live stock -> (wide_df, month_starts).
    Only the days missing from the cache are loaded from the database.
    Only products with sales in the window are loaded.
    include_on_demand=False leaves on-demand products out.
    """
    if location not in LOCATIONS:
        raise ValueError(
            f"Unknown location '{location}'. Choose from: {', '.join(LOCATIONS)}"
        )
    if months < 1:
        raise ValueError("Months must be at least 1.")

    month_starts = get_month_starts(months, include_current=include_current)
    today = local_today()
    win_start, complete_end, today_in = _window(month_starts, today)

    cc = _cache_connect()
    try:
        if complete_end >= win_start:
            for source in ("online", "retail"):
                _sync_source(cc, source, location, win_start, complete_end)
            sales = _read_window(cc, location, win_start, complete_end)
        else:
            sales = pd.DataFrame(columns=["product_id", "source", "month_start", "qty"])

        if today_in:
            sales = pd.concat([sales, _load_today(location, today)], ignore_index=True)
            sales = sales.groupby(
                ["product_id", "source", "month_start"], as_index=False
            )["qty"].sum()

        # Transfer = only products that had sales in the window (not the whole catalogue)
        if sales.empty:
            return build_wide(pd.DataFrame(), month_starts), month_starts

        ids = sorted({int(i) for i in sales["product_id"]})
        names = _get_names(cc, ids)
    finally:
        cc.close()

    sales["product_name"] = sales["product_id"].map(names)
    sales = sales[sales["product_name"].notna()]  # archived / non-stock products
    if not sales.empty and not include_on_demand:
        on_demand = _get_on_demand_ids(sorted({int(i) for i in sales["product_id"]}))
        sales = sales[~sales["product_id"].isin(on_demand)]
    if sales.empty:
        return build_wide(pd.DataFrame(), month_starts), month_starts

    stock = _get_stock(location, sorted({int(i) for i in sales["product_id"]}))
    df = sales.merge(stock, on="product_id", how="left")
    df[["sam_stock", "branch_stock"]] = df[["sam_stock", "branch_stock"]].fillna(0.0)
    df["qty"] = df["qty"].astype(float)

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
    for k, col in zip(keys, o_cols):  # online first (left)
        data[col] = _whole_numbers_as_int(wide[f"o_{k}"]).values
    for k, col in zip(keys, r_cols):  # retail after it (right)
        data[col] = _whole_numbers_as_int(wide[f"r_{k}"]).values
    data["samakhosi stock"] = _whole_numbers_as_int(wide["sam_stock"]).values
    data[f"{location} stock"] = _whole_numbers_as_int(wide["branch_stock"]).values
    return data, r_cols, o_cols


# ── Previous transfers: reduce Samakhosi stock ─────────────────────────────
# Used when a second transfer is made right after a first one that has not been
# booked in Odoo yet. The quantities in the earlier transfer file(s) are taken
# off the Samakhosi stock before the new transfer is calculated.
_ESC_RE = re.compile(
    r"\\(?:x([0-9a-fA-F]{2})|u([0-9a-fA-F]{4})|U([0-9a-fA-F]{8})|([nrt]))"
)
_ESC_SIMPLE = {"n": "\n", "r": "\r", "t": "\t"}


def match_key(name):
    """Same key for the same product name, even if one copy has invisible
    characters / extra spaces / different case (or their escaped text)."""
    s = str(name)
    s = _ESC_RE.sub(
        lambda m: _ESC_SIMPLE[m.group(4)]
        if m.group(4)
        else chr(int(m.group(1) or m.group(2) or m.group(3), 16)),
        s,
    )
    s = unicodedata.normalize("NFKC", s)
    s = "".join(
        " "
        if unicodedata.category(c) == "Cc"
        else ""
        if unicodedata.category(c) == "Cf"
        else c
        for c in s
    )
    return re.sub(r"\s+", " ", s).strip().casefold()


def read_previous_transfer(path):
    """
    Read one earlier transfer file (the Excel this tool produced).
    Returns ({match_key: total transfer qty}, {match_key: product name}).
    Finds the 'Product Name' header row and the '<Location> Transfer' column by
    their titles, so it works with or without the coloured label row on top.
    """
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        rows = list(wb.active.iter_rows(values_only=True))
    finally:
        wb.close()

    header_row = name_col = t_col = None
    for i, row in enumerate(rows[:10]):
        cells = [str(c).strip().lower() if c is not None else "" for c in row]
        if "product name" in cells:
            tcols = [j for j, c in enumerate(cells) if c.endswith("transfer")]
            if tcols:
                header_row, name_col, t_col = i, cells.index("product name"), tcols[-1]
                break
    if header_row is None:
        raise ValueError(
            f"'{os.path.basename(path)}' does not look like a transfer file "
            f"(it needs a 'Product Name' column and a '<Location> Transfer' column)."
        )

    totals, names = {}, {}
    for row in rows[header_row + 1 :]:
        if name_col >= len(row) or t_col >= len(row) or row[name_col] is None:
            continue
        qty = pd.to_numeric(row[t_col], errors="coerce")
        if pd.isna(qty) or qty <= 0:
            continue
        key = match_key(row[name_col])
        totals[key] = totals.get(key, 0.0) + float(qty)
        names.setdefault(key, str(row[name_col]))
    return totals, names


def apply_previous_transfers(transfer_input, paths):
    """
    Take the transfer quantities of the given earlier transfer file(s) off the
    'samakhosi stock' column (never below 0). Changes transfer_input.data in place.
    Returns a summary dict for the log.
    """
    df = transfer_input.data
    sam = "samakhosi stock"

    totals, names, files = {}, {}, []
    for p in paths:
        t, n = read_previous_transfer(p)
        files.append((os.path.basename(p), len(t), sum(t.values())))
        for k, q in t.items():
            totals[k] = totals.get(k, 0.0) + q
        for k, nm in n.items():
            names.setdefault(k, nm)

    stock = pd.to_numeric(df[sam], errors="coerce").fillna(0).astype(float)
    new_stock = stock.copy()
    remaining = dict(totals)
    matched = clipped = 0
    units_reduced = 0.0
    for idx, name in df["Product Name"].items():
        q = remaining.pop(match_key(name), None)  # each product reduced once
        if q is None:
            continue
        matched += 1
        after = max(stock[idx] - q, 0.0)
        if stock[idx] - q < 0:
            clipped += 1
        units_reduced += stock[idx] - after
        new_stock[idx] = after
    df[sam] = _whole_numbers_as_int(new_stock).values

    return {
        "files": files,  # (file name, products, units)
        "units_in_files": sum(totals.values()),
        "matched": matched,
        "units_reduced": float(units_reduced),
        "clipped_to_zero": clipped,
        "not_found": [
            names[k] for k in remaining
        ],  # in the file, not in this run's data
    }


def load_transfer_input(
    location, months=DEFAULT_MONTHS, include_current=True, include_on_demand=True
):
    """
    Main entry point for the app: location in -> ready-to-calculate data out.
    include_on_demand=False leaves on-demand products out of the data.
    Raises ValueError with a readable message when there is nothing to transfer.
    """
    wide, month_starts = pull_wide(location, months, include_current, include_on_demand)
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


# ── Samakhosi stock download ───────────────────────────────────────────────
SAM_EXPORT_COLUMNS = ["product_id", "product_name", "free_to_use_quantity"]


def get_samakhosi_stock(include_on_demand=True):
    """
    Free-to-use quantity of ALL products in the main warehouse (live; 0 if none).
    Columns: product_id | product_name | free_to_use_quantity
    include_on_demand=False leaves on-demand products out.
    """
    st = _db(SAM_STOCK_ALL_QUERY, {"sam_pattern": SAM_STOCK_PATTERN})
    st["product_id"] = st["product_id"].astype(int)
    st["free_qty"] = pd.to_numeric(st["free_qty"], errors="coerce").fillna(0).astype(float)

    # ALL products; the ones with no stock row in Samakhosi get 0
    ids = sorted(set(st["product_id"]) | set(_get_all_product_ids()))
    if not ids:
        return pd.DataFrame(columns=SAM_EXPORT_COLUMNS)
    st = pd.DataFrame({"product_id": ids}).merge(
        st[["product_id", "free_qty"]], on="product_id", how="left"
    )
    st["free_qty"] = st["free_qty"].fillna(0.0)

    cc = _cache_connect()
    try:
        names = _get_names(cc, ids)
    finally:
        cc.close()

    st["product_name"] = st["product_id"].map(names)
    st = st[st["product_name"].notna()]  # archived / non-stock products

    if not st.empty and not include_on_demand:
        on_demand = _get_on_demand_ids(st["product_id"].tolist())
        st = st[~st["product_id"].isin(on_demand)]

    st = st.sort_values("product_name", key=lambda s: s.str.casefold(), kind="stable")
    return pd.DataFrame(
        {
            "product_id": st["product_id"].values,
            "product_name": st["product_name"].astype(str).values,
            "free_to_use_quantity": _whole_numbers_as_int(st["free_qty"]).values,
        }
    ).reset_index(drop=True)


def export_samakhosi_stock(path, include_on_demand=True):
    """Write the Samakhosi stock to an Excel file. Returns the number of products."""
    df = get_samakhosi_stock(include_on_demand)

    wb = Workbook()
    ws = wb.active
    ws.title = "Samakhosi Stock"
    ws.append(SAM_EXPORT_COLUMNS)
    for c in range(1, 4):
        ws.cell(row=1, column=c).font = Font(bold=True)

    for pid, name, qty in df.itertuples(index=False):
        ws.append([int(pid), ILLEGAL_CHARACTERS_RE.sub("", str(name)), _num(qty)])

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 24
    ws.freeze_panes = "A2"
    wb.save(path)
    return len(df)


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
        "--update-cache",
        action="store_true",
        help="Fill the cache for ALL locations + online sales, then stop",
    )
    p.add_argument(
        "--rebuild-cache",
        action="store_true",
        help="Delete the cache first, then load everything again",
    )
    p.add_argument(
        "--out",
        help="Output .xlsx path (default: <Location>_SalesStock_<Month><Day>.xlsx)",
    )
    return p.parse_args()


def main():
    args = parse_args()
    if args.rebuild_cache:
        clear_cache()
    if args.update_cache:
        update_cache(args.months, not args.exclude_current_month)
        return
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
