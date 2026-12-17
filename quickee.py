"""
quickee.py — Quickee transfer (orders with is_quickee_order = true).

The logic of the old stand-alone script, moved into this project so the UI
(main.py) and the no-UI mode (cli.py) can both use it:

    from quickee import run_quickee_transfer
    stats = run_quickee_transfer(months=3, out_dir="output")

It pulls the last N months of quickee sales + live stock, builds the wide
sales-vs-stock sheet, works out T_kap / T_sam / T_baf / T_pur (what to send to
each Quickee store) and saves it to Excel (+ sends it to Slack).
"""

import os
import time
from datetime import datetime

import pandas as pd
from dateutil.relativedelta import relativedelta

from db_config import db_connect

QUICKEE_MONTHS = 3  # same history as the old script (get_date_range(3))

MONTH_MAP = {
    1: "jan", 2: "feb", 3: "mar", 4: "apr", 5: "may", 6: "jun",
    7: "jul", 8: "aug", 9: "sep", 10: "oct", 11: "nov", 12: "dec",
}
MONTH_ORDER = ["jan", "feb", "mar", "apr", "may", "jun",
               "jul", "aug", "sep", "oct", "nov", "dec"]
STOCK_COLS = ["wh_sam", "q_kap", "q_baf", "q_sam", "q_pur"]

# NOTE: Raw string (r""") prevents Python 3.12+ SyntaxWarning on regular expressions
# NOTE: literal % must be written as %% because the query is run with params (%s)
QUERY = r"""
WITH sale_summary AS (
    SELECT
        sol.product_id,
        EXTRACT(MONTH FROM sol.create_date)::int AS month,
        SUM(sol.qty_delivered) AS qty_delivered
    FROM sale_order_line sol
    JOIN sale_order so ON sol.order_id = so.id
    WHERE sol.create_date >= %s
      AND sol.create_date < %s
      AND so.is_quickee_order = true
    GROUP BY sol.product_id, EXTRACT(MONTH FROM sol.create_date)
),
active_products AS (
    SELECT DISTINCT product_id FROM sale_summary
),

-- ===================== ODOO-EXACT PRODUCT NAME =====================
name_base AS (
    SELECT
        pp.id AS product_id,
        pp.default_code,
        COALESCE(pt.name::jsonb ->> 'en_US', pt.name::text) AS template_name
    FROM product_product pp
    JOIN active_products ap ON pp.id = ap.product_id
    JOIN product_template pt ON pt.id = pp.product_tmpl_id
    WHERE pt.type = 'product'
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
        COALESCE(NULLIF(nb.default_code, ''), 'N/A') AS reference_code,
        TRIM(
            SPLIT_PART(
                REGEXP_REPLACE(nb.template_name, '\[.*?\]', '', 'g'),
                ' - ', 1
            )
        ) AS clean_product_name,
        COALESCE(NULLIF(vn.variant_name, ''), 'Standard') AS variant_spec,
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
-- ===================================================================

stock_data AS (
    SELECT
        sq.product_id AS pid,
        SUM(CASE WHEN sl.complete_name LIKE '%%WH/Stock%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS wh_sam,
        SUM(CASE WHEN sl.complete_name LIKE '%%JS-BR%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS js_br,
        SUM(CASE WHEN sl.complete_name LIKE '%%JS-CH%%' OR sl.complete_name LIKE '%%JS-ch%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS js_ch,
        SUM(CASE WHEN sl.complete_name LIKE '%%JS-PK%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS js_pk,
        SUM(CASE WHEN sl.complete_name LIKE '%%Q-SAM%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS q_sam,
        SUM(CASE WHEN sl.complete_name LIKE '%%Q-BAF%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS q_baf,
        SUM(CASE WHEN sl.complete_name LIKE '%%Q-KAP%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS q_kap,
        SUM(CASE WHEN sl.complete_name LIKE '%%Q-PUR%%'
                 THEN (sq.quantity - sq.reserved_quantity)
                 ELSE 0 END) AS q_pur
    FROM stock_quant sq
    JOIN active_products ap ON sq.product_id = ap.product_id
    JOIN stock_location sl ON sq.location_id = sl.id AND sl.usage = 'internal'
    GROUP BY sq.product_id
)
SELECT
    pnp.product_id,
    pnp.full_product_name AS product_name,
    pnp.clean_product_name,
    pnp.variant_spec,
    pnp.reference_code,
    COALESCE(sd.wh_sam, 0) AS wh_sam,
    COALESCE(sd.q_kap, 0) AS q_kap,
    COALESCE(sd.q_baf, 0) AS q_baf,
    COALESCE(sd.q_sam, 0) AS q_sam,
    COALESCE(sd.q_pur, 0) AS q_pur,
    COALESCE(ss.qty_delivered, 0) AS qty_delivered,
    ss.month
FROM product_name_parsed pnp
LEFT JOIN stock_data sd ON pnp.product_id = sd.pid
LEFT JOIN sale_summary ss ON pnp.product_id = ss.product_id
ORDER BY pnp.product_id, ss.month;
"""


# ── Calculation (unchanged logic of the old script) ────────────────────────
def get_date_range(months=QUICKEE_MONTHS):
    end_date = datetime.now()
    start_date = end_date - relativedelta(months=months)
    return start_date, end_date


def fetch_dataframe(conn, query, params=()):
    df = pd.read_sql(query, conn, params=params)
    df[STOCK_COLS] = df[STOCK_COLS].astype(float)
    df["qty_delivered"] = df["qty_delivered"].astype(float)
    return df


def build_wide_report(df, top_n=10):
    df = df.copy()
    df["month"] = df["month"].map(MONTH_MAP)

    wide = df.pivot_table(
        index=["product_name"] + STOCK_COLS,
        columns="month",
        values="qty_delivered",
        aggfunc="median",
        fill_value=0,
    ).reset_index()

    existing_months = [m for m in MONTH_ORDER if m in wide.columns]

    wide = wide[["product_name"] + existing_months + STOCK_COLS]

    wide["mid_delivered"] = wide[existing_months].median(axis=1)
    wide = wide.sort_values("mid_delivered", ascending=False)

    return wide


def print_report(df):
    """Print the sheet as a table in the terminal (used by cli.py --show-report)."""
    from rich.console import Console
    from rich.table import Table

    table = Table(title="Sales vs Stock Report", show_lines=True)

    for col in df.columns:
        table.add_column(str(col), style="cyan", overflow="fold")

    for _, row in df.iterrows():
        table.add_row(*[str(v) if pd.notna(v) else "0" for v in row])

    Console().print(table)


def transfer_value(to, froms, ans):
    if to < ans:
        ans = ans - to
    else:
        ans = 0

    ans = min(int(min(froms * 0.40, ans)), 3)
    return ans


def make_transfer(df):
    t_baf = []
    t_sam = []
    t_kap = []
    t_pur = []

    for _, row in df.iterrows():
        ans = row["mid_delivered"]

        baf_ans = transfer_value(row["q_baf"], row["wh_sam"], ans)
        sam_ans = transfer_value(row["q_sam"], row["wh_sam"], ans)
        kap_ans = transfer_value(row["q_kap"], row["wh_sam"], ans)
        pur_ans = transfer_value(row["q_pur"], row["wh_sam"], ans)

        t_baf.append(baf_ans)
        t_sam.append(sam_ans)
        t_kap.append(kap_ans)
        t_pur.append(pur_ans)

    df["T_kap"] = t_kap
    df["T_sam"] = t_sam
    df["T_baf"] = t_baf
    df["T_pur"] = t_pur

    return df


# ── One call that does everything (used by the UI and by cli.py) ───────────
def run_quickee_transfer(
    months=QUICKEE_MONTHS, out_dir=None, send_slack=True, log=print, show_report=False
):
    """
    Pull data -> calculate -> save Excel -> (send to Slack).
    Returns {"out_path", "rows", "to_transfer", "months", "slack"}.
    log(text) receives progress lines. Raises on errors (nothing is swallowed
    except a Slack failure, because the file is already saved by then).
    """
    out_dir = out_dir or os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")
    conn = None
    try:
        conn = db_connect()
        log("  Database connected")

        start_date, end_date = get_date_range(months)
        log(f"  Start date    : {start_date:%Y-%m-%d %H:%M}")
        log(f"  End date      : {end_date:%Y-%m-%d %H:%M}")
        log("  Pulling quickee sales & stock from database…")

        t0 = time.perf_counter()
        df = fetch_dataframe(conn, QUERY, (start_date, end_date))
        log(f"  Rows pulled   : {len(df)}  ({time.perf_counter() - t0:.2f} s)")
    finally:
        if conn:
            conn.close()

    if df.empty:
        raise ValueError(f"No quickee orders found in the last {months} month(s).")

    log("  Running calculation…")
    t1 = time.perf_counter()
    wide = make_transfer(build_wide_report(df))
    log(f"  Calculated in {time.perf_counter() - t1:.2f} s")

    if show_report:
        print_report(wide)

    os.makedirs(out_dir, exist_ok=True)
    print(datetime.now().date)
    out_path = os.path.join(out_dir, f"QuikeeTransfer_{datetime.now():%Y%m%d_%H%M}.xlsx")
    wide.to_excel(out_path, index=False)

    t_cols = ["T_kap", "T_sam", "T_baf", "T_pur"]
    stats = {
        "out_path": out_path,
        "rows": len(wide),
        "to_transfer": int((wide[t_cols].sum(axis=1) > 0).sum()),
        "months": months,
        "slack": "skipped",
    }
    log(f"✓  Saved → {out_path}")

    if send_slack:
        try:
            import slack as sl

            sl.SlackNotifier().send_file(
                file_path=out_path,
                initial_comment="Here is the Transfer Excel report file for Quickee Order",
            )
            stats["slack"] = "sent"
            log("  Slack: file sent")
        except Exception as exc:  # file is already saved - do not fail the run
            stats["slack"] = f"failed: {exc}"
            log(f"  ⚠ Slack failed (file is saved): {exc}")
    else:
        log("  Slack: skipped")

    return stats
