"""
cli.py — headless (no UI) mode for the Stock Transfer Calculator.

Started through main.py (nothing here imports tkinter / customtkinter, so it
also runs on a server without a display):

    python main.py                                   -> UI (as before)

    python main.py --noui --list-locations           -> print the locations
    python main.py --noui --action transfer --to Baneshwor
    python main.py --noui --action transfer --to Pokhara --months 6 \
                   --exclude-current-month --exclude-on-demand \
                   --prev-file output/old1.xlsx output/old2.xlsx \
                   --out-dir /data/transfers --no-slack
    python main.py --noui --action stock                       -> Samakhosi stock
    python main.py --noui --action stock --output /data/sam.xlsx --exclude-on-demand

Exit code: 0 = OK, 1 = error, 2 = wrong arguments.
"""

import argparse
import os
import sys
import time
from datetime import datetime

DEFAULT_OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")

# options that only make sense together with --noui
_NOUI_ONLY = (
    "action",
    "to",
    "months",
    "exclude_current_month",
    "exclude_on_demand",
    "prev_file",
    "out_dir",
    "output",
    "no_slack",
    "list_locations",
)


# ── Arguments ──────────────────────────────────────────────────────────────
def build_parser():
    p = argparse.ArgumentParser(
        prog="main.py",
        description="Stock Transfer Calculator. Without --noui the window opens.",
    )
    p.add_argument(
        "--noui",
        action="store_true",
        help="run without the window; what to do is decided by the options below",
    )
    p.add_argument(
        "--action",
        choices=["transfer", "stock"],
        help="transfer = make the transfer sheet (needs --to) | "
        "stock = download the Samakhosi stock",
    )
    p.add_argument("--to", metavar="LOCATION", help="destination location (transfer)")
    p.add_argument(
        "--months",
        type=int,
        metavar="N",
        help="months of sales history (transfer; default = same as the UI)",
    )
    p.add_argument(
        "--exclude-current-month",
        action="store_true",
        help="do not count the running month in the history (transfer)",
    )
    p.add_argument(
        "--exclude-on-demand",
        action="store_true",
        help="leave on-demand products out (= the on-demand switch OFF; transfer + stock)",
    )
    p.add_argument(
        "--prev-file",
        nargs="+",
        action="extend",
        metavar="FILE",
        help="previous transfer file(s) that reduce the Samakhosi stock (transfer)",
    )
    p.add_argument(
        "--out-dir",
        metavar="DIR",
        help=f"output folder (default: {DEFAULT_OUT_DIR})",
    )
    p.add_argument(
        "--output",
        metavar="FILE",
        help="file to write the Samakhosi stock to (stock; default: <out-dir>/samakhosi_stock_<time>.xlsx)",
    )
    p.add_argument(
        "--no-slack",
        action="store_true",
        help="do not send the transfer file to Slack (transfer)",
    )
    p.add_argument(
        "--list-locations",
        action="store_true",
        help="print the available locations and exit",
    )
    return p


def parse_args(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)

    used = [
        "--" + k.replace("_", "-")
        for k in _NOUI_ONLY
        if getattr(args, k) not in (None, False)
    ]

    if not args.noui:
        if used:
            parser.error(f"{', '.join(used)} can only be used together with --noui")
        return args

    if args.list_locations:
        return args

    if not args.action:
        parser.error("--noui needs --action transfer|stock (or --list-locations)")

    if args.action == "transfer":
        if not args.to:
            parser.error("--action transfer needs --to LOCATION")
        if args.output:
            parser.error("--output is for --action stock (use --out-dir for transfer)")
    else:  # stock
        for flag in ("to", "months", "prev_file", "exclude_current_month", "no_slack"):
            if getattr(args, flag) not in (None, False):
                parser.error(
                    f"--{flag.replace('_', '-')} is for --action transfer, not stock"
                )

    if args.months is not None and args.months < 1:
        parser.error("--months must be 1 or more")

    return args


# ── Helpers ────────────────────────────────────────────────────────────────
def _say(msg=""):
    print(msg, flush=True)


def _stamp():
    return datetime.now().strftime("%H:%M:%S")


def _match_location(name, valid):
    """Case-insensitive match against the real location names."""
    for loc in valid:
        if loc.lower() == name.strip().lower():
            return loc
    raise ValueError(f"Unknown location '{name}'. Choose one of: {', '.join(valid)}")


# ── Actions ────────────────────────────────────────────────────────────────
def make_transfer(args):
    # imported here so nothing heavy loads for --help / bad arguments
    import input as inp
    from logic import format_output, run_transfer

    to_name = _match_location(args.to, inp.get_location_names())
    months = args.months if args.months is not None else inp.DEFAULT_MONTHS
    include_current = not args.exclude_current_month
    include_on_demand = not args.exclude_on_demand
    out_dir = args.out_dir or DEFAULT_OUT_DIR
    prev_files = list(args.prev_file or [])

    for f in prev_files:
        if not os.path.isfile(f):
            raise FileNotFoundError(f"Previous transfer file not found: {f}")

    _say("━" * 46)
    _say("  From Location : Samakhosi (fixed)")
    _say(f"  To Location   : {to_name}")
    _say(
        f"  History       : {months} month(s)"
        f"{' (incl. current month)' if include_current else ''}"
    )
    _say("  On-demand     : " + ("all products" if include_on_demand else "left out"))
    _say("  Pulling sales & stock from database…")

    t0 = time.perf_counter()
    data = inp.load_transfer_input(to_name, months, include_current, include_on_demand)
    first, last = data.month_starts[0], data.month_starts[-1]
    _say(f"  Period        : {first:%B %Y} → {last:%B %Y}")
    _say(f"  Products pulled: {len(data.data)}  ({time.perf_counter() - t0:.2f} s)")
    for w in data.warnings:
        _say(f"  ⚠ {w}")

    if prev_files:
        _say(f"  Previous transfer file(s): {len(prev_files)}")
        prev = inp.apply_previous_transfers(data, prev_files)
        for fname, n_prod, n_units in prev["files"]:
            _say(f"    • {fname}: {n_prod} product(s), {n_units:g} unit(s)")
        _say(
            f"  Samakhosi stock reduced for {prev['matched']} product(s) "
            f"(−{prev['units_reduced']:g} unit(s))"
        )
        if prev["clipped_to_zero"]:
            _say(
                f"  ⚠ {prev['clipped_to_zero']} product(s) went to 0 "
                f"(previous transfer was more than the stock shown)"
            )
        if prev["not_found"]:
            _say(
                f"  ⚠ {len(prev['not_found'])} product(s) in the previous file "
                f"are not in this run's data (not reduced)"
            )

    _say("  Running calculation…")
    t1 = time.perf_counter()
    _say(f"[{_stamp()}] Making transfer ({to_name}) – START")
    stats = run_transfer(data, out_dir=out_dir)
    _say(
        f"[{_stamp()}] Making transfer ({to_name}) – DONE "
        f"in {time.perf_counter() - t1:.2f} s ({stats['total']} products)"
    )

    # same order as the UI: preview first, then colours + label row
    from edit_outputfile import preview_output

    preview_output(stats["out_path"])
    format_output(stats["out_path"])

    _say(f"  Total products   : {stats['total']}")
    _say(f"  Items to transfer: {stats['to_transfer']}")
    _say(f"  Skipped          : {stats['skipped']}")
    _say(f"  Based on online  : {stats['online_based']}")
    _say(f"✓  Saved → {stats['out_path']}")

    if args.no_slack:
        _say("  Slack: skipped (--no-slack)")
    else:
        try:
            import slack as sl

            sl.SlackNotifier().send_file(
                file_path=stats["out_path"],
                initial_comment="Here is the Transfer Excel report file",
            )
            _say("  Slack: file sent")
        except Exception as exc:  # the file is already saved - do not fail the run
            _say(f"  ⚠ Slack failed (file is saved): {exc}")

    _say("━" * 46)
    return 0


def download_stock(args):
    import input as inp

    include_on_demand = not args.exclude_on_demand

    if args.output:
        path = args.output
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
    else:
        out_dir = args.out_dir or DEFAULT_OUT_DIR
        path = os.path.join(
            out_dir, f"samakhosi_stock_{datetime.now():%Y%m%d_%H%M}.xlsx"
        )
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)

    scope = "all products" if include_on_demand else "without on-demand products"
    _say("━" * 46)
    _say(f"  Downloading Samakhosi stock ({scope})…")

    t0 = time.perf_counter()
    rows = inp.export_samakhosi_stock(path, include_on_demand)

    _say(f"  Products         : {rows}  ({time.perf_counter() - t0:.2f} s)")
    _say(f"✓  Saved → {path}")
    _say("━" * 46)
    return 0


def run_cli(args):
    """Run what the arguments ask for. Returns the process exit code."""
    try:
        if args.list_locations:
            import input as inp

            for name in inp.get_location_names():
                _say(name)
            return 0

        if args.action == "transfer":
            return make_transfer(args)
        return download_stock(args)

    except Exception as exc:
        print(f"✗  ERROR: {exc}", file=sys.stderr, flush=True)
        return 1
