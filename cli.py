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
    python main.py --noui --action quickee                     -> Quickee transfer
    python main.py --noui --action quickee --months 2 --no-slack --show-report

Exit code: 0 = OK, 1 = error, 2 = wrong arguments.

The work itself is done by stockshift.py (StockShift class) - this file only
reads the arguments. To call StockShift from your own Python code, see
docs/PYTHON_API.md.
"""

import argparse
import os
import sys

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
    "show_report",
)

# which options each action understands (anything else is refused)
_ALLOWED = {
    "transfer": {
        "to", "months", "exclude_current_month", "exclude_on_demand",
        "prev_file", "out_dir", "no_slack",
    },
    "stock": {"exclude_on_demand", "out_dir", "output"},
    "quickee": {"months", "out_dir", "no_slack", "show_report"},
}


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
        choices=["transfer", "stock", "quickee"],
        help="transfer = make the transfer sheet (needs --to) | "
        "stock = download the Samakhosi stock | "
        "quickee = make the Quickee transfer",
    )
    p.add_argument("--to", metavar="LOCATION", help="destination location (transfer)")
    p.add_argument(
        "--months",
        type=int,
        metavar="N",
        help="months of sales history (transfer: default = same as the UI; quickee: default 3)",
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
        help="do not send the file to Slack (transfer, quickee)",
    )
    p.add_argument(
        "--show-report",
        action="store_true",
        help="print the Quickee sheet as a table in the terminal (quickee)",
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
        parser.error("--noui needs --action transfer|stock|quickee (or --list-locations)")

    if args.action == "transfer" and not args.to:
        parser.error("--action transfer needs --to LOCATION")

    for flag in _NOUI_ONLY:
        if flag in ("action", "list_locations") or getattr(args, flag) in (None, False):
            continue
        if flag not in _ALLOWED[args.action]:
            parser.error(
                f"--{flag.replace('_', '-')} is not used by --action {args.action}"
            )

    if args.months is not None and args.months < 1:
        parser.error("--months must be 1 or more")

    return args


# ── Run ────────────────────────────────────────────────────────────────────
def _say(msg=""):
    print(msg, flush=True)


def run_cli(args):
    """Run what the arguments ask for. Returns the process exit code."""
    try:
        # The real work lives in stockshift.py (the same code your own scripts can call)
        from stockshift import StockShift

        ss = StockShift(
            out_dir=args.out_dir or DEFAULT_OUT_DIR,
            send_slack=not args.no_slack,
            log=_say,
        )

        if args.list_locations:
            for name in ss.locations():
                _say(name)
        elif args.action == "transfer":
            ss.make_transfer(
                args.to,
                months=args.months,
                include_current_month=not args.exclude_current_month,
                include_on_demand=not args.exclude_on_demand,
                prev_files=args.prev_file,
            )
        elif args.action == "quickee":
            ss.make_quickee(months=args.months, show_report=args.show_report)
        else:  # stock
            ss.download_stock(
                output=args.output, include_on_demand=not args.exclude_on_demand
            )
        return 0

    except Exception as exc:
        print(f"✗  ERROR: {exc}", file=sys.stderr, flush=True)
        return 1
