"""
stockshift.py — call StockShift from your own Python code (modular API).

    from stockshift import StockShift

    ss = StockShift(out_dir="/data/transfers", send_slack=True)

    ss.locations()                                   # ['Baneshwor', 'Chitwan', ...]

    r = ss.make_transfer("Baneshwor", months=4)      # -> TransferResult
    print(r.out_path, r.to_transfer, r.slack)

    s = ss.download_stock(include_on_demand=False)   # -> StockResult
    q = ss.make_quickee()                            # -> QuickeeResult

One-liners (no object needed):

    from stockshift import make_transfer, download_stock, make_quickee
    make_transfer("Pokhara", months=6, prev_files=["output/old.xlsx"], send_slack=False)

Nothing here opens a window (no tkinter needed). Problems are raised as normal
exceptions (ValueError, FileNotFoundError, database errors) so your script can
catch them. A Slack failure is NOT raised: the file is already saved, so it is
reported in `result.slack` ("sent" / "skipped" / "failed: ...").

log: where progress lines go. print (default), any function taking one text
argument (e.g. logging.info), or None for silent.
"""

from __future__ import annotations

import os
import time
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Callable, List, Optional, Sequence

DEFAULT_OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")


# ── Results ────────────────────────────────────────────────────────────────
@dataclass
class TransferResult:
    location: str
    out_path: str
    total: int  # products in the sheet
    to_transfer: int  # products with a transfer above 0
    skipped: int  # products with transfer 0
    online_based: int  # products calculated from online sales
    months: int
    first_month: Optional[date] = None
    last_month: Optional[date] = None
    warnings: List[str] = field(default_factory=list)
    previous_files: Optional[dict] = None  # summary of --prev-file, if used
    slack: str = "skipped"  # "sent" | "skipped" | "failed: ..."
    seconds: float = 0.0  # total time (load + calculate + save)


@dataclass
class StockResult:
    out_path: str
    rows: int
    include_on_demand: bool
    seconds: float = 0.0


@dataclass
class QuickeeResult:
    out_path: str
    rows: int
    to_transfer: int
    months: int
    slack: str = "skipped"
    seconds: float = 0.0


# ── The object ─────────────────────────────────────────────────────────────
class StockShift:
    """
    out_dir     : default folder for result files (created if missing)
    send_slack  : default for every call; each call can override it
    log         : print (default) | function(text) | None (silent)
    """

    def __init__(
        self,
        out_dir: Optional[str] = None,
        send_slack: bool = True,
        log: Optional[Callable[[str], None]] = print,
    ):
        self.out_dir = out_dir or DEFAULT_OUT_DIR
        self.send_slack = send_slack
        self._log = log

    # ── small helpers ──────────────────────────────────────────────────────
    def _say(self, text: str = "") -> None:
        if self._log:
            self._log(text)

    @staticmethod
    def _stamp() -> str:
        return datetime.now().strftime("%H:%M:%S")

    def _slack_enabled(self, override: Optional[bool]) -> bool:
        return self.send_slack if override is None else bool(override)

    def _send_to_slack(self, path: str, comment: str) -> str:
        try:
            import slack as sl

            sl.SlackNotifier().send_file(file_path=path, initial_comment=comment)
            self._say("  Slack: file sent")
            return "sent"
        except Exception as exc:  # the file is already saved - do not fail the run
            self._say(f"  ⚠ Slack failed (file is saved): {exc}")
            return f"failed: {exc}"

    # ── locations ──────────────────────────────────────────────────────────
    def locations(self) -> List[str]:
        """Names of the branches you can transfer to."""
        import input as inp

        return list(inp.get_location_names())

    def _match_location(self, name: str) -> str:
        valid = self.locations()
        for loc in valid:
            if loc.lower() == str(name).strip().lower():
                return loc
        raise ValueError(f"Unknown location '{name}'. Choose one of: {', '.join(valid)}")

    # ── 1. transfer for one branch ─────────────────────────────────────────
    def make_transfer(
        self,
        to: str,
        months: Optional[int] = None,
        include_current_month: bool = True,
        include_on_demand: bool = True,
        prev_files: Optional[Sequence[str]] = None,
        out_dir: Optional[str] = None,
        send_slack: Optional[bool] = None,
    ) -> TransferResult:
        """
        Make the transfer sheet Samakhosi -> `to`.

        months                 : months of history (default = input.DEFAULT_MONTHS)
        include_current_month  : count the running month
        include_on_demand      : False = leave on-demand products out
        prev_files             : earlier transfer file(s) that reduce the Samakhosi stock
        out_dir / send_slack   : override the object's defaults for this call
        """
        import input as inp
        from edit_outputfile import preview_output
        from logic import format_output, run_transfer

        t_all = time.perf_counter()
        to_name = self._match_location(to)
        months = months if months is not None else inp.DEFAULT_MONTHS
        out_dir = out_dir or self.out_dir
        prev_files = list(prev_files or [])
        slack_on = self._slack_enabled(send_slack)

        for f in prev_files:
            if not os.path.isfile(f):
                raise FileNotFoundError(f"Previous transfer file not found: {f}")

        self._say("━" * 46)
        self._say("  From Location : Samakhosi (fixed)")
        self._say(f"  To Location   : {to_name}")
        self._say(
            f"  History       : {months} month(s)"
            f"{' (incl. current month)' if include_current_month else ''}"
        )
        self._say("  On-demand     : " + ("all products" if include_on_demand else "left out"))
        self._say("  Pulling sales & stock from database…")

        t0 = time.perf_counter()
        data = inp.load_transfer_input(
            to_name, months, include_current_month, include_on_demand
        )
        first, last = data.month_starts[0], data.month_starts[-1]
        self._say(f"  Period        : {first:%B %Y} → {last:%B %Y}")
        self._say(f"  Products pulled: {len(data.data)}  ({time.perf_counter() - t0:.2f} s)")
        for w in data.warnings:
            self._say(f"  ⚠ {w}")

        prev = None
        if prev_files:
            self._say(f"  Previous transfer file(s): {len(prev_files)}")
            prev = inp.apply_previous_transfers(data, prev_files)
            for fname, n_prod, n_units in prev["files"]:
                self._say(f"    • {fname}: {n_prod} product(s), {n_units:g} unit(s)")
            self._say(
                f"  Samakhosi stock reduced for {prev['matched']} product(s) "
                f"(−{prev['units_reduced']:g} unit(s))"
            )
            if prev["clipped_to_zero"]:
                self._say(
                    f"  ⚠ {prev['clipped_to_zero']} product(s) went to 0 "
                    f"(previous transfer was more than the stock shown)"
                )
            if prev["not_found"]:
                self._say(
                    f"  ⚠ {len(prev['not_found'])} product(s) in the previous file "
                    f"are not in this run's data (not reduced)"
                )

        self._say("  Running calculation…")
        t1 = time.perf_counter()
        self._say(f"[{self._stamp()}] Making transfer ({to_name}) – START")
        stats = run_transfer(data, out_dir=out_dir)
        self._say(
            f"[{self._stamp()}] Making transfer ({to_name}) – DONE "
            f"in {time.perf_counter() - t1:.2f} s ({stats['total']} products)"
        )

        # same order as the window: preview first, then colours + label row
        preview_output(stats["out_path"])
        format_output(stats["out_path"])

        self._say(f"  Total products   : {stats['total']}")
        self._say(f"  Items to transfer: {stats['to_transfer']}")
        self._say(f"  Skipped          : {stats['skipped']}")
        self._say(f"  Based on online  : {stats['online_based']}")
        self._say(f"✓  Saved → {stats['out_path']}")

        if slack_on:
            slack_status = self._send_to_slack(
                stats["out_path"], "Here is the Transfer Excel report file"
            )
        else:
            slack_status = "skipped"
            self._say("  Slack: skipped")
        self._say("━" * 46)

        return TransferResult(
            location=to_name,
            out_path=stats["out_path"],
            total=stats["total"],
            to_transfer=stats["to_transfer"],
            skipped=stats["skipped"],
            online_based=stats["online_based"],
            months=months,
            first_month=first,
            last_month=last,
            warnings=list(data.warnings),
            previous_files=prev,
            slack=slack_status,
            seconds=time.perf_counter() - t_all,
        )

    # ── 2. Samakhosi stock ─────────────────────────────────────────────────
    def get_stock_dataframe(self, include_on_demand: bool = True):
        """
        Samakhosi stock as a pandas DataFrame (no file written):
        product_id | product_name | free_to_use_quantity   (ALL active products)
        """
        import input as inp

        return inp.get_samakhosi_stock(include_on_demand)

    def download_stock(
        self,
        output: Optional[str] = None,
        include_on_demand: bool = True,
        out_dir: Optional[str] = None,
    ) -> StockResult:
        """
        Save the Samakhosi stock to Excel.
        output : exact file name; default <out_dir>/samakhosi_stock_<date_time>.xlsx
        """
        import input as inp

        t0 = time.perf_counter()
        if output:
            path = output if output.lower().endswith(".xlsx") else output + ".xlsx"
        else:
            path = os.path.join(
                out_dir or self.out_dir, f"samakhosi_stock_{datetime.now():%Y%m%d_%H%M}.xlsx"
            )
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)

        scope = "all products" if include_on_demand else "without on-demand products"
        self._say("━" * 46)
        self._say(f"  Downloading Samakhosi stock ({scope})…")

        rows = inp.export_samakhosi_stock(path, include_on_demand)

        self._say(f"  Products         : {rows}  ({time.perf_counter() - t0:.2f} s)")
        self._say(f"✓  Saved → {path}")
        self._say("━" * 46)
        return StockResult(path, rows, include_on_demand, time.perf_counter() - t0)

    # ── 3. Quickee transfer ────────────────────────────────────────────────
    def make_quickee(
        self,
        months: Optional[int] = None,
        show_report: bool = False,
        out_dir: Optional[str] = None,
        send_slack: Optional[bool] = None,
    ) -> QuickeeResult:
        """Make the Quickee transfer (default history: quickee.QUICKEE_MONTHS)."""
        from quickee import QUICKEE_MONTHS, run_quickee_transfer

        months = months if months is not None else QUICKEE_MONTHS

        self._say("━" * 46)
        self._say(f"  Quickee transfer · history {months} month(s)")
        t0 = time.perf_counter()
        self._say(f"[{self._stamp()}] Making quickee transfer – START")

        stats = run_quickee_transfer(
            months=months,
            out_dir=out_dir or self.out_dir,
            send_slack=self._slack_enabled(send_slack),
            log=self._say,
            show_report=show_report,
        )

        seconds = time.perf_counter() - t0
        self._say(
            f"[{self._stamp()}] Making quickee transfer – DONE "
            f"in {seconds:.2f} s ({stats['rows']} products)"
        )
        self._say(f"  Products         : {stats['rows']}")
        self._say(f"  Items to transfer: {stats['to_transfer']}")
        self._say("━" * 46)

        return QuickeeResult(
            out_path=stats["out_path"],
            rows=stats["rows"],
            to_transfer=stats["to_transfer"],
            months=months,
            slack=stats["slack"],
            seconds=seconds,
        )

    # ── 4. sales cache ─────────────────────────────────────────────────────
    def update_cache(
        self,
        months: Optional[int] = None,
        include_current_month: bool = True,
        locations: Optional[Sequence[str]] = None,
    ) -> None:
        """Fill / extend the sales cache (all branches + online) so later runs are fast."""
        import input as inp

        months = months if months is not None else inp.DEFAULT_MONTHS
        self._say("  Updating sales cache…")
        inp.update_cache(months, include_current_month, list(locations) if locations else None)
        self._say("  Sales cache is up to date")

    def clear_cache(self) -> None:
        """Throw the sales cache away (it is rebuilt on the next run)."""
        import input as inp

        inp.clear_cache()
        self._say("  Sales cache cleared")


# ── One-liners ─────────────────────────────────────────────────────────────
def _make(out_dir, send_slack, log) -> StockShift:
    return StockShift(out_dir=out_dir, send_slack=send_slack, log=log)


def make_transfer(to, *, out_dir=None, send_slack=True, log=print, **kwargs) -> TransferResult:
    """StockShift(...).make_transfer(to, **kwargs) in one call."""
    return _make(out_dir, send_slack, log).make_transfer(to, **kwargs)


def download_stock(*, out_dir=None, log=print, **kwargs) -> StockResult:
    """StockShift(...).download_stock(**kwargs) in one call."""
    return _make(out_dir, False, log).download_stock(**kwargs)


def make_quickee(*, out_dir=None, send_slack=True, log=print, **kwargs) -> QuickeeResult:
    """StockShift(...).make_quickee(**kwargs) in one call."""
    return _make(out_dir, send_slack, log).make_quickee(**kwargs)
