"""


logic.py - transfer calculation.



logic.py - transfer calculation.





Data now comes from input.py (database) instead of uploaded Excel files:





    from input import load_transfer_input


    data = load_transfer_input("Baneshwor")


    stats = run_transfer(data, out_dir="output")


"""

import math
import os
import re
from copy import copy

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from filename import create_file_name

days_want = 25


# If (transfer + branch stock) is below this share of the max month qty,


# top up by TOPUP_SHARE of the shortfall.


LOW_THRESHOLD = 0.50


TOPUP_SHARE = 0.50


# Top-up can never push (transfer + branch stock) above this share of samakhosi stock


TOPUP_SAMAKHOSI_CAP = 0.45


# Share of the online median that gets transferred


# (only used for products with zero retail sales in the past months)


ONLINE_SHARE = 0.30


def normalize(s):
    """Lowercase, strip whitespace, collapse multiple internal spaces."""

    return re.sub(r"\s+", " ", str(s).strip().lower())


def strip_code(s):
    """Remove a leading [CODE] prefix like '[000GA0414X7] '."""

    return re.sub(r"^\[.*?\]\s*", "", str(s)).strip()


# ── Output colours (yellow = retail, green = online) ───────────────────────


RETAIL_FILL = "FFFF00"


ONLINE_FILL = "92D050"


SAM_STOCK_FILL = "5B9BD5"  # blue   → samakhosi stock


BRANCH_STOCK_FILL = "F4B183"  # orange → branch stock


STOCK_LABEL_FILL = "D9D9D9"  # grey   → the "STOCK" label cell


def format_output(out_path):
    """


    Pure formatting (no calculation changes). Call this AFTER anything that


    reads/re-saves the file with pandas (e.g. preview_output), because the


    extra label row on top would otherwise be read as the header


    ("Unnamed: 0", "Unnamed: 1", ...).





      - finds the '(retail)' / '(online)' month columns from the header row


      - inserts a new top row with merged + centered 'Retail' / 'Online'


      - strips the suffix from the month headers


      - colours retail columns yellow and online columns green


    """

    wb = load_workbook(out_path)

    ws = wb.active

    # Already formatted → do nothing

    if ws.merged_cells.ranges:
        wb.close()

        return

    retail_idx, online_idx = [], []

    for c in range(1, ws.max_column + 1):
        v = str(ws.cell(row=1, column=c).value or "")

        if re.search(r"\(retail\)\s*$", v, flags=re.I):
            retail_idx.append(c)

        elif re.search(r"\(online\)\s*$", v, flags=re.I):
            online_idx.append(c)

    # new row 1 → the real header moves to row 2

    ws.insert_rows(1)

    last_row = ws.max_row

    def fill(hex_color):
        return PatternFill(
            start_color=hex_color, end_color=hex_color, fill_type="solid"
        )

    for label, idx, color in (
        ("RETAIL SALES", retail_idx, RETAIL_FILL),
        ("ONLINE SALES", online_idx, ONLINE_FILL),
    ):
        if not idx:
            continue

        first, last = idx[0], idx[-1]

        ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=last)

        cell = ws.cell(row=1, column=first)

        cell.value = label

        cell.fill = fill(color)

        cell.font = Font(bold=True, size=12)

        cell.alignment = Alignment(horizontal="center", vertical="center")

        for col_idx in idx:
            ws.cell(row=1, column=col_idx).fill = fill(color)

            h = ws.cell(row=2, column=col_idx)

            h.value = re.sub(
                r"\s*\((retail|online)\)\s*$", "", str(h.value), flags=re.I
            )

            for r in range(2, last_row + 1):
                ws.cell(row=r, column=col_idx).fill = fill(color)

            ws.column_dimensions[get_column_letter(col_idx)].width = 15

    # ── Stock columns: samakhosi = blue, branch = orange ───────────────

    stock_idx = []

    for c in range(1, ws.max_column + 1):
        h = str(ws.cell(row=2, column=c).value or "").strip().lower()

        if not h.endswith(" stock"):
            continue

        stock_idx.append(c)

        # "STOCK" is already written above, so the header is just the name

        raw = str(ws.cell(row=2, column=c).value).strip()

        name = re.sub(r"\s+stock\s*$", "", raw, flags=re.I)

        ws.cell(row=2, column=c).value = name[:1].upper() + name[1:]

        color = SAM_STOCK_FILL if h.startswith("samakhosi") else BRANCH_STOCK_FILL

        for r in range(2, last_row + 1):
            ws.cell(row=r, column=c).fill = fill(color)

        ws.column_dimensions[get_column_letter(c)].width = 16

    # Merged, centered "STOCK" label above the stock columns

    if stock_idx:
        first, last = stock_idx[0], stock_idx[-1]

        if last > first:
            ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=last)

        cell = ws.cell(row=1, column=first)

        cell.value = "STOCK"

        cell.font = Font(bold=True, size=12)

        cell.alignment = Alignment(horizontal="center", vertical="center")

        for c in range(first, last + 1):
            ws.cell(row=1, column=c).fill = fill(STOCK_LABEL_FILL)

    # ── LAST STEP: sort rows by the transfer column, highest → lowest ───

    # Values AND cell styles move together, so every colour/highlight

    # (ours or anything added earlier) stays exactly as it is.

    t_col = None

    for c in range(1, ws.max_column + 1):
        if "transfer" in str(ws.cell(row=2, column=c).value or "").lower():
            t_col = c  # last matching column = "<location> Transfer"

    if t_col and last_row > 3:

        def _num(v):
            try:
                return float(v)

            except (TypeError, ValueError):
                return 0.0

        snap = []

        for r in range(3, last_row + 1):
            snap.append(
                [
                    (
                        ws.cell(row=r, column=c).value,
                        copy(ws.cell(row=r, column=c)._style),
                    )
                    for c in range(1, ws.max_column + 1)
                ]
            )

        snap.sort(key=lambda row: _num(row[t_col - 1][0]), reverse=True)  # stable

        for i, row in enumerate(snap, start=3):
            for c, (val, style) in enumerate(row, start=1):
                cell = ws.cell(row=i, column=c)

                cell.value = val

                cell._style = copy(style)

    wb.save(out_path)


def run_transfer(transfer_input, out_dir=None):
    """


    transfer_input : input.TransferInput (from input.load_transfer_input)


        .data         Product Name | retail cols | online cols | samakhosi stock | <loc> stock


        .location     destination name, e.g. "Baneshwor"


        .retail_cols  names of the retail month columns


        .online_cols  names of the online month columns


    out_dir        : folder for the output file (default: current folder)


    """

    source = transfer_input.data.copy()

    retail_cols = list(transfer_input.retail_cols)

    online_cols = list(transfer_input.online_cols)

    d2_name = transfer_input.location

    # ── Stock columns ───────────────────────────────────────────────────

    sam_col = "samakhosi stock"

    dest_col = f"{d2_name} stock"

    source[sam_col] = pd.to_numeric(source[sam_col], errors="coerce").fillna(0)

    # Negative stock at the destination is treated as 0

    source[dest_col] = (
        pd.to_numeric(source[dest_col], errors="coerce").fillna(0).clip(lower=0)
    )

    for c in retail_cols + online_cols:
        source[c] = pd.to_numeric(source[c], errors="coerce").fillna(0)

    # ── Flag freebies — kept in sheet but transfer qty forced to 0 later ─

    freebies_mask = (
        source["Product Name"]
        .astype(str)
        .str.contains("FREEBIES", case=False, na=False)
    )

    print(
        f"[freebies] {freebies_mask.sum()} freebie row(s) found — transfer will be set to 0."
    )

    # ── Medians ─────────────────────────────────────────────────────────

    source["retail median"] = source[retail_cols].median(axis=1)

    source["online median"] = source[online_cols].median(axis=1)

    # Max selling month qty (used only for the retail top-up step below)

    source["max month qty"] = source[retail_cols].max(axis=1).fillna(0)

    # Online is used ONLY when retail sold nothing in all past months

    retail_total = source[retail_cols].sum(axis=1)

    online_total = source[online_cols].sum(axis=1)

    use_online = (retail_total <= 0) & (online_total > 0)

    print(
        f"[online] {int(use_online.sum())} product(s) have no retail sales — using online sales."
    )

    below_median = int((source["samakhosi stock"] < source["retail median"]).sum())

    # ── RETAIL transfer calculation (original median logic, unchanged) ──

    result = []

    for _, row in source.iterrows():
        ans = row["retail median"] / 30

        ans = ans * days_want

        ans = int(min(ans, row["samakhosi stock"] * 0.45))

        if row[dest_col] < ans:
            ans -= row[dest_col]

        else:
            ans = 0

        if row["samakhosi stock"] < ans:
            result.append(0)

        else:
            if (ans <= 2 and row[dest_col] == 0) or (ans == 1):
                ans = 0

            result.append(ans)

    # ── Retail top-up step ──────────────────────────────────────────────

    # position = transfer + stock already at the branch

    # If position is below 50% of the max month qty, find the shortfall

    # (max month - position) and send an extra 50% of it,

    # but (transfer + branch stock) is always capped at 45% of samakhosi stock.

    result_topup = list(result)

    topped_up = 0

    for i, (_, row) in enumerate(source.iterrows()):
        max_qty = row["max month qty"]

        if max_qty <= 0:
            continue

        position = result_topup[i] + row[dest_col]

        if position < max_qty * LOW_THRESHOLD:
            diff = max_qty - position

            extra = math.ceil(diff * TOPUP_SHARE)

            # Cap applies to transfer + stock already at the branch

            sam_cap = int(row["samakhosi stock"] * TOPUP_SAMAKHOSI_CAP)

            room = max(sam_cap - row[dest_col], 0)

            new_qty = min(result_topup[i] + extra, room)

            # Subtract the stock already at the branch so the column shows

            # only the qty that actually needs to be sent.

            # (Never lower than the original transfer.)

            final_qty = max(new_qty - row[dest_col], result[i])

            if final_qty > result_topup[i]:
                result_topup[i] = final_qty

                topped_up += 1

    print(
        f"[top-up] {topped_up} product(s) were below 50% of max month and got a top-up."
    )

    # Never transfer just 1 unit in the top-up column

    result_topup = [0 if v == 1 else v for v in result_topup]

    # ── ONLINE transfer: 30% of the online median (capped at 45% of samakhosi stock) ──

    # Only for products with zero retail sales. Overrides the retail result.

    basis = []

    for i, (_, row) in enumerate(source.iterrows()):
        if use_online.iloc[i]:
            target = math.ceil(row["online median"] * ONLINE_SHARE)

            # same 45% Samakhosi cap as retail: target never above 45% of samakhosi stock

            target = int(min(target, row["samakhosi stock"] * TOPUP_SAMAKHOSI_CAP))

            qty = int(
                max(target - row[dest_col], 0)
            )  # subtract stock already at the branch

            result_topup[i] = qty

            basis.append("Online")

        else:
            basis.append("Retail")

    # ── Final rule: never transfer just 1 unit (retail or online) ───────

    result_topup = [0 if v == 1 else v for v in result_topup]

    # ── Write output ────────────────────────────────────────────────────

    # The top-up result is the final transfer quantity.

    transfer_col = f"{d2_name} Transfer"

    source[transfer_col] = result_topup

    source["basis"] = basis

    # Zero out freebies — they appear in the sheet with all stock numbers

    # intact but their transfer quantity is always forced to 0.

    source.loc[freebies_mask, transfer_col] = 0

    # ── Diagnostics (console only — helps find why transfers are 0) ─────

    _sam = pd.to_numeric(source["samakhosi stock"], errors="coerce").fillna(0)

    print("[diagnostic] total rows                         :", len(source))

    print(
        "[diagnostic] retail median > 0                  :",
        int((source["retail median"] > 0).sum()),
    )

    print("[diagnostic] samakhosi stock > 0                :", int((_sam > 0).sum()))

    print(
        "[diagnostic] sells (median > 0) but sam stock 0 :",
        int(((source["retail median"] > 0) & (_sam <= 0)).sum()),
    )

    print(
        "[diagnostic] final transfer > 0                 :",
        int((source[transfer_col] > 0).sum()),
    )

    # Output file name comes from filename.create_file_name, saved in out_dir.

    out_dir = out_dir or os.getcwd()

    os.makedirs(out_dir, exist_ok=True)

    out_path = os.path.join(out_dir, create_file_name(d2_name))

    # Never overwrite an existing file (e.g. the earlier transfer that was just

    # uploaded to reduce stock): add _2, _3, ... to the name instead.

    _base, _ext = os.path.splitext(out_path)

    _n = 2

    while os.path.exists(out_path):
        out_path = f"{_base}_{_n}{_ext}"

        _n += 1

    # 'max month qty' and the two median columns are only used internally,

    # so they are dropped from the file.

    out_df = source.drop(columns=["max month qty", "retail median", "online median"])

    # Sort by the transfer column, highest first (stable, so ties keep order)

    out_df[transfer_col] = (
        pd.to_numeric(out_df[transfer_col], errors="coerce").fillna(0).astype(int)
    )

    out_df = out_df.sort_values(
        transfer_col, ascending=False, kind="stable"
    ).reset_index(drop=True)

    out_df.to_excel(out_path, index=False)

    # NOTE: colours + the merged "Retail" / "Online" row are applied later by

    # format_output(out_path), called from main.py after preview_output.

    # ── Return stats for the UI ─────────────────────────────────────────

    non_zero = sum(1 for v in source[transfer_col] if v > 0)

    return {
        "total": len(source),
        "below_median": below_median,
        "to_transfer": non_zero,
        "skipped": len(source) - non_zero,
        "online_based": int(use_online.sum()),
        "out_path": out_path,
    }


def run_transfer(transfer_input, out_dir=None):
    """

    transfer_input : input.TransferInput (from input.load_transfer_input)

        .data         Product Name | retail cols | online cols | samakhosi stock | <loc> stock

        .location     destination name, e.g. "Baneshwor"

        .retail_cols  names of the retail month columns

        .online_cols  names of the online month columns

    out_dir        : folder for the output file (default: current folder)

    """

    source = transfer_input.data.copy()

    retail_cols = list(transfer_input.retail_cols)

    online_cols = list(transfer_input.online_cols)

    d2_name = transfer_input.location

    # ── Stock columns ───────────────────────────────────────────────────

    sam_col = "samakhosi stock"

    dest_col = f"{d2_name} stock"

    source[sam_col] = pd.to_numeric(source[sam_col], errors="coerce").fillna(0)

    # Negative stock at the destination is treated as 0

    source[dest_col] = (
        pd.to_numeric(source[dest_col], errors="coerce").fillna(0).clip(lower=0)
    )

    for c in retail_cols + online_cols:
        source[c] = pd.to_numeric(source[c], errors="coerce").fillna(0)

    # ── Flag freebies — kept in sheet but transfer qty forced to 0 later ─

    freebies_mask = (
        source["Product Name"]
        .astype(str)
        .str.contains("FREEBIES", case=False, na=False)
    )

    print(
        f"[freebies] {freebies_mask.sum()} freebie row(s) found — transfer will be set to 0."
    )

    # ── Medians ─────────────────────────────────────────────────────────

    source["retail median"] = source[retail_cols].median(axis=1)

    source["online median"] = source[online_cols].median(axis=1)

    # Max selling month qty (used only for the retail top-up step below)

    source["max month qty"] = source[retail_cols].max(axis=1).fillna(0)

    # Online is used ONLY when retail sold nothing in all past months

    retail_total = source[retail_cols].sum(axis=1)

    online_total = source[online_cols].sum(axis=1)

    use_online = (retail_total <= 0) & (online_total > 0)

    print(
        f"[online] {int(use_online.sum())} product(s) have no retail sales — using online sales."
    )

    below_median = int((source["samakhosi stock"] < source["retail median"]).sum())

    # ── RETAIL transfer calculation (original median logic, unchanged) ──

    result = []

    for _, row in source.iterrows():
        ans = row["retail median"] / 30

        ans = ans * days_want

        ans = int(min(ans, row["samakhosi stock"] * 0.45))

        if row[dest_col] < ans:
            ans -= row[dest_col]

        else:
            ans = 0

        if row["samakhosi stock"] < ans:
            result.append(0)

        else:
            if (ans <= 2 and row[dest_col] == 0) or (ans == 1):
                ans = 0

            result.append(ans)

    # ── Retail top-up step ──────────────────────────────────────────────

    # position = transfer + stock already at the branch

    # If position is below 50% of the max month qty, find the shortfall

    # (max month - position) and send an extra 50% of it,

    # but (transfer + branch stock) is always capped at 45% of samakhosi stock.

    result_topup = list(result)

    topped_up = 0

    for i, (_, row) in enumerate(source.iterrows()):
        max_qty = row["max month qty"]

        if max_qty <= 0:
            continue

        position = result_topup[i] + row[dest_col]

        if position < max_qty * LOW_THRESHOLD:
            diff = max_qty - position

            extra = math.ceil(diff * TOPUP_SHARE)

            # Cap applies to transfer + stock already at the branch

            sam_cap = int(row["samakhosi stock"] * TOPUP_SAMAKHOSI_CAP)

            room = max(sam_cap - row[dest_col], 0)

            new_qty = min(result_topup[i] + extra, room)

            # Subtract the stock already at the branch so the column shows

            # only the qty that actually needs to be sent.

            # (Never lower than the original transfer.)

            final_qty = max(new_qty - row[dest_col], result[i])

            if final_qty > result_topup[i]:
                result_topup[i] = final_qty

                topped_up += 1

    print(
        f"[top-up] {topped_up} product(s) were below 50% of max month and got a top-up."
    )

    # Never transfer just 1 unit in the top-up column

    result_topup = [0 if v == 1 else v for v in result_topup]

    # ── ONLINE transfer: 30% of the online median (capped at 45% of samakhosi stock) ──

    # Only for products with zero retail sales. Overrides the retail result.

    basis = []

    for i, (_, row) in enumerate(source.iterrows()):
        if use_online.iloc[i]:
            target = math.ceil(row["online median"] * ONLINE_SHARE)

            # same 45% Samakhosi cap as retail: target never above 45% of samakhosi stock

            target = int(min(target, row["samakhosi stock"] * TOPUP_SAMAKHOSI_CAP))

            qty = int(
                max(target - row[dest_col], 0)
            )  # subtract stock already at the branch

            result_topup[i] = qty

            basis.append("Online")

        else:
            basis.append("Retail")

    # ── Final rule: never transfer just 1 unit (retail or online) ───────

    result_topup = [0 if v == 1 else v for v in result_topup]

    # ── Write output ────────────────────────────────────────────────────

    # The top-up result is the final transfer quantity.

    transfer_col = f"{d2_name} Transfer"

    source[transfer_col] = result_topup

    source["basis"] = basis

    # Zero out freebies — they appear in the sheet with all stock numbers

    # intact but their transfer quantity is always forced to 0.

    source.loc[freebies_mask, transfer_col] = 0

    # ── Diagnostics (console only — helps find why transfers are 0) ─────

    _sam = pd.to_numeric(source["samakhosi stock"], errors="coerce").fillna(0)

    print("[diagnostic] total rows                         :", len(source))

    print(
        "[diagnostic] retail median > 0                  :",
        int((source["retail median"] > 0).sum()),
    )

    print("[diagnostic] samakhosi stock > 0                :", int((_sam > 0).sum()))

    print(
        "[diagnostic] sells (median > 0) but sam stock 0 :",
        int(((source["retail median"] > 0) & (_sam <= 0)).sum()),
    )

    print(
        "[diagnostic] final transfer > 0                 :",
        int((source[transfer_col] > 0).sum()),
    )

    # Output file name comes from filename.create_file_name, saved in out_dir.

    out_dir = out_dir or os.getcwd()

    os.makedirs(out_dir, exist_ok=True)

    out_path = os.path.join(out_dir, create_file_name(d2_name))

    # 'max month qty' and the two median columns are only used internally,

    # so they are dropped from the file.

    out_df = source.drop(columns=["max month qty", "retail median", "online median"])

    # Sort by the transfer column, highest first (stable, so ties keep order)

    out_df[transfer_col] = (
        pd.to_numeric(out_df[transfer_col], errors="coerce").fillna(0).astype(int)
    )

    out_df = out_df.sort_values(
        transfer_col, ascending=False, kind="stable"
    ).reset_index(drop=True)

    out_df.to_excel(out_path, index=False)

    # NOTE: colours + the merged "Retail" / "Online" row are applied later by

    # format_output(out_path), called from main.py after preview_output.

    # ── Return stats for the UI ─────────────────────────────────────────

    non_zero = sum(1 for v in source[transfer_col] if v > 0)

    return {
        "total": len(source),
        "below_median": below_median,
        "to_transfer": non_zero,
        "skipped": len(source) - non_zero,
        "online_based": int(use_online.sum()),
        "out_path": out_path,
    }
