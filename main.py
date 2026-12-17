"""


main.py — UI for the Stock Transfer Calculator.





Files:


    main.py   this UI (pick the location, run, see results)


    input.py  pulls sales + stock from the database for that location


    logic.py  transfer calculation + output formatting





No Excel uploads: choose the destination location and press Run.





Run:  python main.py                       (opens the window)
      python main.py --noui --action ...   (no window, see cli.py / --help)


Deps: pip install -r requirements.txt


"""

import os
import sys
import threading
import time
from datetime import datetime

# ── Headless mode: decided BEFORE any GUI library is imported, so --noui also
# works on a machine without a display / tkinter. (Arguments are in cli.py)
if __name__ == "__main__":
    from cli import parse_args, run_cli

    _ARGS = parse_args()  # wrong arguments stop here with a message (exit code 2)
    if _ARGS.noui:
        sys.exit(run_cli(_ARGS))

from tkinter import filedialog, messagebox  # noqa: E402

import customtkinter as ctk

import slack as sl
from edit_outputfile import preview_output

# ── Import your logic / data source ────────────────────────────────────────
# (use "from input import ..." so the built-in input() is not shadowed)
from input import (
    apply_previous_transfers,
    export_samakhosi_stock,
    get_location_names,
    load_transfer_input,
)
from logic import format_output, run_transfer
from quickee import QUICKEE_MONTHS, run_quickee_transfer

ctk.set_appearance_mode("dark")


ctk.set_default_color_theme("blue")


# ── Palette ────────────────────────────────────────────────────────────────


C = {
    "bg": "#0b0e1a",
    "surface": "#12162a",
    "card": "#181d35",
    "card2": "#1e2440",
    "accent": "#3d7fff",
    "accent_h": "#2563eb",
    "green": "#10b981",
    "amber": "#f59e0b",
    "red": "#ef4444",
    "text": "#e2e8f0",
    "muted": "#64748b",
    "border": "#252d4a",
    "border2": "#2e3a5e",
    "white": "#ffffff",
}


FONT_MONO = "Courier New"


FONT_UI = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"


DEFAULT_OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")


LOCATION_PLACEHOLDER = "Select location…"


MONTH_CHOICES = [str(i) for i in range(1, 13)]


# ──────────────────────────────────────────────────────────────────────────


# Collapsible Section


# ──────────────────────────────────────────────────────────────────────────


class Section(ctk.CTkFrame):
    def __init__(self, master, title: str, icon: str = "●", **kw):
        super().__init__(
            master,
            fg_color=C["card"],
            corner_radius=14,
            border_color=C["border"],
            border_width=1,
            **kw,
        )

        self._expanded = True

        self.header = ctk.CTkFrame(self, fg_color="transparent", cursor="hand2")

        self.header.pack(fill="x")

        self.header.bind("<Button-1>", self._toggle)

        left = ctk.CTkFrame(self.header, fg_color="transparent")

        left.pack(side="left", padx=18, pady=14)

        left.bind("<Button-1>", self._toggle)

        self.icon_lbl = ctk.CTkLabel(
            left, text=icon, font=(FONT_MONO, 15), text_color=C["accent"], width=26
        )

        self.icon_lbl.pack(side="left", padx=(0, 8))

        self.icon_lbl.bind("<Button-1>", self._toggle)

        self.title_lbl = ctk.CTkLabel(
            left, text=title, font=(FONT_UI, 13, "bold"), text_color=C["text"]
        )

        self.title_lbl.pack(side="left")

        self.title_lbl.bind("<Button-1>", self._toggle)

        self.chevron = ctk.CTkLabel(
            self.header, text="▾", font=(FONT_MONO, 13), text_color=C["muted"]
        )

        self.chevron.pack(side="right", padx=18)

        self.chevron.bind("<Button-1>", self._toggle)

        self.divider = ctk.CTkFrame(self, height=1, fg_color=C["border"])

        self.divider.pack(fill="x")

        self.body = ctk.CTkFrame(self, fg_color="transparent")

        self.body.pack(fill="both", expand=True, padx=18, pady=16)

    def _toggle(self, _=None):
        self._expanded = not self._expanded

        if self._expanded:
            self.divider.pack(fill="x")

            self.body.pack(fill="both", expand=True, padx=18, pady=16)

            self.chevron.configure(text="▾")

        else:
            self.divider.pack_forget()

            self.body.pack_forget()

            self.chevron.configure(text="▸")


# ──────────────────────────────────────────────────────────────────────────


# Stat Card


# ──────────────────────────────────────────────────────────────────────────


class StatCard(ctk.CTkFrame):
    def __init__(self, master, label: str, **kw):
        super().__init__(
            master,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
            **kw,
        )

        self.val_lbl = ctk.CTkLabel(
            self, text="—", font=(FONT_MONO, 22, "bold"), text_color=C["accent"]
        )

        self.val_lbl.pack(pady=(14, 2))

        ctk.CTkLabel(self, text=label, font=(FONT_UI, 10), text_color=C["muted"]).pack(
            pady=(0, 14)
        )

    def set(self, val, color=None):
        self.val_lbl.configure(text=str(val), text_color=color or C["accent"])


# ──────────────────────────────────────────────────────────────────────────


# Main Application


# ──────────────────────────────────────────────────────────────────────────


class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("StockShift — Transfer Calculator")

        self.geometry("900x900")

        self.minsize(720, 600)

        self.configure(fg_color=C["bg"])

        self.prev_files = []  # earlier transfer files (reduce Samakhosi stock)

        self._build()

    def _build(self):
        self.grid_columnconfigure(1, weight=1)

        self.grid_rowconfigure(0, weight=1)

        self._sidebar()

        self._main()

    # ── Sidebar ───────────────────────────────────────────────────────────

    def _sidebar(self):
        sb = ctk.CTkFrame(self, fg_color=C["surface"], corner_radius=0, width=230)

        sb.grid(row=0, column=0, sticky="nsew")

        sb.grid_propagate(False)

        sb.grid_rowconfigure(9, weight=1)

        sb.grid_columnconfigure(0, weight=1)

        logo_frame = ctk.CTkFrame(sb, fg_color="transparent")

        logo_frame.grid(row=0, column=0, padx=20, pady=(28, 8), sticky="w")

        ctk.CTkLabel(
            logo_frame, text="⇄", font=(FONT_MONO, 30, "bold"), text_color=C["accent"]
        ).pack(side="left", padx=(0, 12))

        txt = ctk.CTkFrame(logo_frame, fg_color="transparent")

        txt.pack(side="left")

        ctk.CTkLabel(
            txt, text="StockShift", font=(FONT_UI, 16, "bold"), text_color=C["text"]
        ).pack(anchor="w")

        ctk.CTkLabel(
            txt, text="Transfer Calculator", font=(FONT_UI, 9), text_color=C["muted"]
        ).pack(anchor="w")

        ctk.CTkFrame(sb, height=1, fg_color=C["border"]).grid(
            row=1, column=0, padx=16, pady=12, sticky="ew"
        )

        nav = [
            ("📍  Transfer Setup", True),
            ("▶   Run", False),
            ("📊  Results", False),
            ("🗒   Activity Log", False),
        ]

        for i, (label, active) in enumerate(nav):
            ctk.CTkButton(
                sb,
                text=label,
                anchor="w",
                height=40,
                fg_color=C["accent"] if active else "transparent",
                hover_color=C["border"],
                corner_radius=8,
                font=(FONT_UI, 12),
                text_color=C["white"] if active else C["muted"],
            ).grid(row=i + 2, column=0, padx=12, pady=2, sticky="ew")

        ctk.CTkFrame(sb, height=1, fg_color=C["border"]).grid(
            row=9, column=0, padx=16, pady=8, sticky="ew"
        )

        self.status_lbl = ctk.CTkLabel(
            sb, text="● Idle", font=(FONT_MONO, 10), text_color=C["muted"]
        )

        self.status_lbl.grid(row=10, column=0, padx=20, pady=(0, 24), sticky="w")

    # ── Main scroll area ──────────────────────────────────────────────────

    def _main(self):
        scroll = ctk.CTkScrollableFrame(
            self,
            fg_color=C["bg"],
            scrollbar_button_color=C["border"],
            scrollbar_button_hover_color=C["border2"],
        )

        scroll.grid(row=0, column=1, sticky="nsew")

        scroll.grid_columnconfigure(0, weight=1)

        P = {"padx": 24, "pady": 8, "sticky": "ew"}

        # Page header

        hdr = ctk.CTkFrame(scroll, fg_color="transparent")

        hdr.grid(row=0, column=0, padx=24, pady=(24, 6), sticky="ew")

        ctk.CTkLabel(
            hdr,
            text="Transfer Calculator",
            font=(FONT_UI, 22, "bold"),
            text_color=C["text"],
        ).pack(side="left")

        ctk.CTkLabel(
            hdr,
            text=" v2.1 ",
            font=(FONT_MONO, 9),
            text_color=C["muted"],
            fg_color=C["border"],
            corner_radius=4,
        ).pack(side="left", padx=10, pady=6)

        # ── 1. Transfer Setup ──

        s1 = Section(scroll, "Transfer Setup", icon="📍")

        s1.grid(row=1, column=0, **P)

        note_frame = ctk.CTkFrame(s1.body, fg_color=C["bg"], corner_radius=8)

        note_frame.pack(fill="x", pady=(0, 12))

        ctk.CTkLabel(
            note_frame,
            text="ℹ️  Sales and stock come from the database. Optionally add the previous transfer file(s) to reduce Samakhosi stock.",
            font=(FONT_UI, 11),
            text_color=C["muted"],
            anchor="w",
        ).pack(padx=12, pady=8)

        cfg = ctk.CTkFrame(s1.body, fg_color="transparent")

        cfg.pack(fill="x")

        cfg.grid_columnconfigure((0, 1), weight=1)

        # From Location (fixed)

        from_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        from_frame.grid(row=0, column=0, padx=(0, 8), sticky="ew")

        ctk.CTkLabel(
            from_frame,
            text="From Location (Fixed)",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        ctk.CTkLabel(
            from_frame,
            text="Samakhosi (default)",
            font=(FONT_MONO, 13),
            text_color=C["text"],
            anchor="w",
        ).pack(fill="x", padx=14, pady=(0, 14))

        # To Location (dropdown)

        to_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        to_frame.grid(row=0, column=1, padx=(8, 0), sticky="ew")

        ctk.CTkLabel(
            to_frame,
            text="To Location",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        self.to_name_var = ctk.StringVar(value=LOCATION_PLACEHOLDER)

        ctk.CTkOptionMenu(
            to_frame,
            variable=self.to_name_var,
            values=get_location_names(),
            font=(FONT_MONO, 13),
            dropdown_font=(FONT_MONO, 12),
            fg_color=C["bg"],
            button_color=C["accent"],
            button_hover_color=C["accent_h"],
            text_color=C["text"],
            height=36,
        ).pack(fill="x", padx=14, pady=(0, 14))

        # Months of history

        months_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        months_frame.grid(row=1, column=0, padx=(0, 8), pady=(12, 0), sticky="ew")

        ctk.CTkLabel(
            months_frame,
            text="Months of Sales History",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        self.months_var = ctk.StringVar(value="4")

        ctk.CTkOptionMenu(
            months_frame,
            variable=self.months_var,
            values=MONTH_CHOICES,
            font=(FONT_MONO, 13),
            dropdown_font=(FONT_MONO, 12),
            fg_color=C["bg"],
            button_color=C["accent"],
            button_hover_color=C["accent_h"],
            text_color=C["text"],
            height=36,
        ).pack(fill="x", padx=14, pady=(0, 14))

        # Include running month

        cur_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        cur_frame.grid(row=1, column=1, padx=(8, 0), pady=(12, 0), sticky="ew")

        ctk.CTkLabel(
            cur_frame,
            text="Running Month",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        self.current_month_var = ctk.BooleanVar(value=True)

        ctk.CTkSwitch(
            cur_frame,
            text="Include current month",
            variable=self.current_month_var,
            font=(FONT_UI, 12),
            text_color=C["text"],
            progress_color=C["accent"],
        ).pack(anchor="w", padx=14, pady=(8, 20))

        # On-demand switch  +  Samakhosi stock download

        od_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        od_frame.grid(row=2, column=0, padx=(0, 8), pady=(12, 0), sticky="ew")

        ctk.CTkLabel(
            od_frame,
            text="On-demand Products",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        self.on_demand_var = ctk.BooleanVar(value=False)

        ctk.CTkSwitch(
            od_frame,
            text="On-demand",
            variable=self.on_demand_var,
            command=self._on_demand_changed,
            font=(FONT_UI, 12),
            text_color=C["text"],
            progress_color=C["accent"],
        ).pack(anchor="w", padx=14, pady=(8, 4))

        self.on_demand_hint = ctk.CTkLabel(
            od_frame,
            text="ON: all products are loaded",
            font=(FONT_UI, 10),
            text_color=C["muted"],
            anchor="w",
        )

        self.on_demand_hint.pack(anchor="w", padx=14, pady=(0, 12))

        dl_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        dl_frame.grid(row=2, column=1, padx=(8, 0), pady=(12, 0), sticky="ew")

        ctk.CTkLabel(
            dl_frame,
            text="Samakhosi Stock",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        self.dl_btn = ctk.CTkButton(
            dl_frame,
            text="  ⬇  Download Samakhosi Stock",
            height=36,
            font=(FONT_UI, 12, "bold"),
            fg_color=C["green"],
            hover_color="#059669",
            command=self._download_sam_stock,
        )

        self.dl_btn.pack(fill="x", padx=14, pady=(8, 4))

        ctk.CTkLabel(
            dl_frame,
            text="product_id · product_name · free to use quantity",
            font=(FONT_UI, 10),
            text_color=C["muted"],
            anchor="w",
        ).pack(anchor="w", padx=14, pady=(0, 12))

        # Quickee transfer

        qk_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        qk_frame.grid(row=3, column=0, columnspan=2, pady=(12, 0), sticky="ew")

        ctk.CTkLabel(
            qk_frame,
            text="Quickee Transfer",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        self.qk_btn = ctk.CTkButton(
            qk_frame,
            text="  ⚡  Make Quickee Transfer",
            height=36,
            font=(FONT_UI, 12, "bold"),
            fg_color=C["amber"],
            hover_color="#d97706",
            text_color="#1a1200",
            command=self._quickee_run,
        )

        self.qk_btn.pack(fill="x", padx=14, pady=(8, 4))

        ctk.CTkLabel(
            qk_frame,
            text=f"Quickee orders · last {QUICKEE_MONTHS} months · saved to the output folder and sent to Slack",
            font=(FONT_UI, 10),
            text_color=C["muted"],
            anchor="w",
        ).pack(anchor="w", padx=14, pady=(0, 12))

        # Previous transfer file(s) — reduce Samakhosi stock

        prev_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        prev_frame.grid(row=4, column=0, columnspan=2, pady=(12, 0), sticky="ew")

        ctk.CTkLabel(
            prev_frame,
            text="Previous Transfer File(s)  (optional)",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 2))

        ctk.CTkLabel(
            prev_frame,
            text="Their transfer quantities are taken off the Samakhosi stock before calculating.",
            font=(FONT_UI, 10),
            text_color=C["muted"],
            anchor="w",
        ).pack(fill="x", padx=14, pady=(0, 8))

        prev_row = ctk.CTkFrame(prev_frame, fg_color="transparent")

        prev_row.pack(fill="x", padx=14, pady=(0, 14))

        self.prev_lbl = ctk.CTkLabel(
            prev_row,
            text="No file selected",
            font=(FONT_MONO, 11),
            text_color=C["muted"],
            anchor="w",
            justify="left",
            wraplength=420,
        )

        self.prev_lbl.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(
            prev_row,
            text="Clear",
            width=60,
            height=36,
            fg_color="transparent",
            hover_color=C["border"],
            border_color=C["border"],
            border_width=1,
            font=(FONT_UI, 12),
            text_color=C["muted"],
            command=self._clear_prev,
        ).pack(side="right", padx=(8, 0))

        ctk.CTkButton(
            prev_row,
            text="Add file(s)…",
            width=110,
            height=36,
            fg_color=C["border"],
            hover_color=C["border2"],
            font=(FONT_UI, 12),
            command=self._choose_prev,
        ).pack(side="right")

        # Output folder

        out_frame = ctk.CTkFrame(
            cfg,
            fg_color=C["card2"],
            corner_radius=10,
            border_color=C["border2"],
            border_width=1,
        )

        out_frame.grid(row=5, column=0, columnspan=2, pady=(12, 0), sticky="ew")

        ctk.CTkLabel(
            out_frame,
            text="Output Folder",
            font=(FONT_UI, 10, "bold"),
            text_color=C["muted"],
        ).pack(anchor="w", padx=14, pady=(12, 4))

        out_row = ctk.CTkFrame(out_frame, fg_color="transparent")

        out_row.pack(fill="x", padx=14, pady=(0, 14))

        self.out_var = ctk.StringVar(value=DEFAULT_OUT_DIR)

        ctk.CTkEntry(
            out_row,
            textvariable=self.out_var,
            font=(FONT_MONO, 11),
            fg_color=C["bg"],
            border_color=C["border2"],
            text_color=C["text"],
            height=36,
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(
            out_row,
            text="…",
            width=36,
            height=36,
            fg_color=C["border"],
            hover_color=C["border2"],
            font=(FONT_MONO, 14),
            command=self._choose_out,
        ).pack(side="right")

        # ── 2. Run ──

        s3 = Section(scroll, "Run", icon="▶")

        s3.grid(row=2, column=0, **P)

        self.run_btn = ctk.CTkButton(
            s3.body,
            text="  Run Transfer Calculation  →",
            height=52,
            font=(FONT_UI, 14, "bold"),
            fg_color=C["accent"],
            hover_color=C["accent_h"],
            corner_radius=10,
            command=self._run_threaded,
        )

        self.run_btn.pack(fill="x")

        self.progress = ctk.CTkProgressBar(
            s3.body, height=4, fg_color=C["border"], progress_color=C["accent"]
        )

        self.progress.pack(fill="x", pady=(10, 0))

        self.progress.set(0)

        # ── 3. Results ──

        s4 = Section(scroll, "Results", icon="📊")

        s4.grid(row=3, column=0, **P)

        stat_row = ctk.CTkFrame(s4.body, fg_color="transparent")

        stat_row.pack(fill="x")

        stat_row.grid_columnconfigure((0, 1, 2, 3), weight=1)

        self.stat_total = StatCard(stat_row, "Total Products")

        self.stat_xfer = StatCard(stat_row, "To Transfer")

        self.stat_skip = StatCard(stat_row, "Skipped")

        self.stat_online = StatCard(stat_row, "Online Based")

        self.stat_total.grid(row=0, column=0, padx=(0, 5), sticky="ew")

        self.stat_xfer.grid(row=0, column=1, padx=5, sticky="ew")

        self.stat_skip.grid(row=0, column=2, padx=5, sticky="ew")

        self.stat_online.grid(row=0, column=3, padx=(5, 0), sticky="ew")

        # ── 4. Log ──

        s5 = Section(scroll, "Activity Log", icon="🗒")

        s5.grid(row=4, column=0, padx=24, pady=(8, 28), sticky="ew")

        toolbar = ctk.CTkFrame(s5.body, fg_color="transparent")

        toolbar.pack(fill="x", pady=(0, 8))

        ctk.CTkLabel(
            toolbar, text="Console Output", font=(FONT_UI, 10), text_color=C["muted"]
        ).pack(side="left")

        ctk.CTkButton(
            toolbar,
            text="Clear",
            width=54,
            height=24,
            fg_color="transparent",
            hover_color=C["border"],
            font=(FONT_MONO, 9),
            text_color=C["muted"],
            border_color=C["border"],
            border_width=1,
            command=self._clear_log,
        ).pack(side="right")

        self.log = ctk.CTkTextbox(
            s5.body,
            height=190,
            fg_color=C["bg"],
            text_color=C["text"],
            font=(FONT_MONO, 11),
            border_color=C["border"],
            border_width=1,
            corner_radius=8,
            wrap="word",
        )

        self.log.pack(fill="both", expand=True)

        self.log.configure(state="disabled")

    # ── Helpers ───────────────────────────────────────────────────────────

    def _choose_out(self):
        folder = filedialog.askdirectory()

        if folder:
            self.out_var.set(folder)

    def _choose_prev(self):
        files = filedialog.askopenfilenames(
            title="Select previous transfer file(s)",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )

        for f in files:
            if f not in self.prev_files:
                self.prev_files.append(f)

        self._refresh_prev()

    def _clear_prev(self):
        self.prev_files = []

        self._refresh_prev()

    def _refresh_prev(self):
        if not self.prev_files:
            self.prev_lbl.configure(text="No file selected", text_color=C["muted"])

        else:
            names = "\n".join("• " + os.path.basename(f) for f in self.prev_files)

            self.prev_lbl.configure(text=names, text_color=C["text"])

    def _log(self, msg: str):
        self.log.configure(state="normal")

        self.log.insert("end", msg + "\n")

        self.log.see("end")

        self.log.configure(state="disabled")

    def _clear_log(self):
        self.log.configure(state="normal")

        self.log.delete("1.0", "end")

        self.log.configure(state="disabled")

    def _set_status(self, text: str, color: str = C["muted"]):
        self.status_lbl.configure(text=f"● {text}", text_color=color)

    def _on_demand_changed(self):
        if self.on_demand_var.get():
            self.on_demand_hint.configure(text="ON: all products are loaded")
        else:
            self.on_demand_hint.configure(text="OFF: on-demand products are left out")

    # ── Samakhosi stock download ──────────────────────────────────────────

    def _download_sam_stock(self):
        out_dir = self.out_var.get().strip() or DEFAULT_OUT_DIR

        os.makedirs(out_dir, exist_ok=True)

        path = filedialog.asksaveasfilename(
            title="Save Samakhosi stock",
            initialdir=out_dir,
            initialfile=f"samakhosi_stock_{datetime.now():%Y%m%d_%H%M}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )

        if not path:
            return

        include_on_demand = bool(self.on_demand_var.get())

        self.dl_btn.configure(state="disabled", text="  Downloading…")

        self._set_status("Downloading stock…", C["amber"])

        threading.Thread(
            target=self._download_worker, args=(path, include_on_demand), daemon=True
        ).start()

    def _download_done(self, ok: bool):
        self.dl_btn.configure(state="normal", text="  ⬇  Download Samakhosi Stock")

        self._set_status("Done ✓" if ok else "Error ✗", C["green"] if ok else C["red"])

    def _download_worker(self, path: str, include_on_demand: bool):
        try:
            scope = "all products" if include_on_demand else "without on-demand products"

            self.after(0, self._log, "━" * 46)

            self.after(0, self._log, f"  Downloading Samakhosi stock ({scope})…")

            rows = export_samakhosi_stock(path, include_on_demand)

            self.after(0, self._log, f"  Products         : {rows}")

            self.after(0, self._log, f"✓  Saved → {path}")

            self.after(0, self._log, "━" * 46)

            self.after(0, self._download_done, True)

            self.after(
                0,
                messagebox.showinfo,
                "Done ✓",
                f"Samakhosi stock saved!\n\n{rows} product(s)\n{path}",
            )

        except Exception as exc:
            self.after(0, self._log, f"✗  ERROR: {exc}")

            self.after(0, self._download_done, False)

            self.after(0, messagebox.showerror, "Error", str(exc))

    # ── Quickee transfer ──────────────────────────────────────────────────

    def _quickee_run(self):
        self.qk_btn.configure(state="disabled", text="  Working…")

        self._set_status("Making quickee transfer…", C["amber"])

        out_dir = self.out_var.get().strip() or DEFAULT_OUT_DIR

        threading.Thread(target=self._quickee_worker, args=(out_dir,), daemon=True).start()

    def _quickee_done(self, ok: bool):
        self.qk_btn.configure(state="normal", text="  ⚡  Make Quickee Transfer")

        self._set_status("Done ✓" if ok else "Error ✗", C["green"] if ok else C["red"])

    def _quickee_worker(self, out_dir: str):
        try:
            self.after(0, self._log, "━" * 46)

            self.after(0, self._log, f"  Quickee transfer · history {QUICKEE_MONTHS} month(s)")

            t0 = time.perf_counter()

            stats = run_quickee_transfer(
                months=QUICKEE_MONTHS,
                out_dir=out_dir,
                send_slack=True,
                log=lambda text: self.after(0, self._log, text),
            )

            self.after(
                0,
                self._log,
                f"  Quickee transfer made in {time.perf_counter() - t0:.2f} s",
            )

            self.after(0, self._log, "━" * 46)

            self.after(0, self._quickee_done, True)

            self.after(
                0,
                messagebox.showinfo,
                "Done ✓",
                f"Quickee transfer saved!\n\n{stats['rows']} product(s), "
                f"{stats['to_transfer']} to transfer\n{stats['out_path']}",
            )

        except Exception as exc:
            self.after(0, self._log, f"✗  ERROR: {exc}")

            self.after(0, self._quickee_done, False)

            self.after(0, messagebox.showerror, "Error", str(exc))

    # ── Run ───────────────────────────────────────────────────────────────

    def _run_threaded(self):
        self.run_btn.configure(state="disabled", text="  Running…")

        self.progress.set(0)

        self._set_status("Running…", C["amber"])

        threading.Thread(target=self._process, daemon=True).start()

    def _finish(self, ok: bool):
        self.run_btn.configure(state="normal", text="  Run Transfer Calculation  →")

        self.progress.set(1 if ok else 0)

        self._set_status("Done ✓" if ok else "Error ✗", C["green"] if ok else C["red"])

    def _process(self):
        """Validate inputs, pull data (input.py), run logic.run_transfer(), update UI."""

        try:
            # ── Validate ────────────────────────────────────────────────

            to_name = self.to_name_var.get().strip()

            if to_name not in get_location_names():
                self.after(
                    0,
                    messagebox.showerror,
                    "Missing",
                    "Select a TO location from the dropdown.",
                )

                self.after(0, self._finish, False)

                return

            months = int(self.months_var.get())

            include_current = bool(self.current_month_var.get())

            out_dir = self.out_var.get().strip() or DEFAULT_OUT_DIR

            prev_files = list(self.prev_files)

            include_on_demand = bool(self.on_demand_var.get())

            # ── Log inputs ──────────────────────────────────────────────

            self.after(0, self._log, "━" * 46)

            self.after(0, self._log, "  From Location : Samakhosi (fixed)")

            self.after(0, self._log, f"  To Location   : {to_name}")

            self.after(
                0,
                self._log,
                f"  History       : {months} month(s)"
                f"{' (incl. current month)' if include_current else ''}",
            )

            self.after(
                0,
                self._log,
                "  On-demand     : "
                + ("all products" if include_on_demand else "left out"),
            )

            self.after(0, self._log, "  Pulling sales & stock from database…")

            self.after(0, self.progress.set, 0.2)

            # ── Pull data (input.py) ────────────────────────────────────

            data = load_transfer_input(to_name, months, include_current, include_on_demand)

            first, last = data.month_starts[0], data.month_starts[-1]

            self.after(0, self._log, f"  Period        : {first:%B %Y} → {last:%B %Y}")

            self.after(0, self._log, f"  Products pulled: {len(data.data)}")

            for w in data.warnings:
                self.after(0, self._log, f"  ⚠ {w}")

            # ── Reduce Samakhosi stock by the previous transfer(s) ──────

            if prev_files:
                self.after(
                    0, self._log, f"  Previous transfer file(s): {len(prev_files)}"
                )

                prev = apply_previous_transfers(data, prev_files)

                for fname, n_prod, n_units in prev["files"]:
                    self.after(
                        0,
                        self._log,
                        f"    • {fname}: {n_prod} product(s), {n_units:g} unit(s)",
                    )

                self.after(
                    0,
                    self._log,
                    f"  Samakhosi stock reduced for {prev['matched']} product(s) "
                    f"(−{prev['units_reduced']:g} unit(s))",
                )

                if prev["clipped_to_zero"]:
                    self.after(
                        0,
                        self._log,
                        f"  ⚠ {prev['clipped_to_zero']} product(s) went to 0 "
                        f"(previous transfer was more than the stock shown)",
                    )

                if prev["not_found"]:
                    self.after(
                        0,
                        self._log,
                        f"  ⚠ {len(prev['not_found'])} product(s) in the previous file "
                        f"are not in this run's data (not reduced)",
                    )

            self.after(0, self._log, "  Running calculation…")

            self.after(0, self.progress.set, 0.5)

            # ── Call logic ──────────────────────────────────────────────

            t_start = time.perf_counter()

            print(f"[{datetime.now():%H:%M:%S}] Making transfer ({to_name}) – START", flush=True)

            stats = run_transfer(data, out_dir=out_dir)

            t_calc = time.perf_counter() - t_start

            print(
                f"[{datetime.now():%H:%M:%S}] Making transfer ({to_name}) – DONE "
                f"in {t_calc:.2f} s ({stats['total']} products)",
                flush=True,
            )

            self.after(0, self._log, f"  Transfer made in {t_calc:.2f} s")

            preview_output(stats["out_path"])

            # Colours + merged Retail/Online label row (after preview_output,

            # so pandas never sees the extra top row as the header)

            format_output(stats["out_path"])

            notifier = sl.SlackNotifier()

            notifier.send_file(
                file_path=stats["out_path"],
                initial_comment="Here is the Transfer Excel report file",
            )

            # ── Update UI with returned stats ───────────────────────────

            self.after(0, self.progress.set, 0.9)

            self.after(0, self.stat_total.set, stats["total"], C["accent"])

            self.after(0, self.stat_xfer.set, stats["to_transfer"], C["green"])

            self.after(0, self.stat_skip.set, stats["skipped"], C["muted"])

            self.after(0, self.stat_online.set, stats["online_based"], C["amber"])

            self.after(0, self._log, f"  Total products   : {stats['total']}")

            self.after(0, self._log, f"  Items to transfer: {stats['to_transfer']}")

            self.after(0, self._log, f"  Skipped          : {stats['skipped']}")

            self.after(0, self._log, f"  Based on online  : {stats['online_based']}")

            self.after(0, self._log, f"✓  Saved → {stats['out_path']}")

            self.after(0, self._log, "━" * 46)

            self.after(0, self.progress.set, 1.0)

            self.after(0, self._finish, True)

            self.after(
                0,
                messagebox.showinfo,
                "Done ✓",
                f"Transfer sheet saved!\n\n{stats['out_path']}",
            )

        except Exception as exc:
            self.after(0, self._log, f"✗  ERROR: {exc}")

            self.after(0, self._finish, False)

            self.after(0, messagebox.showerror, "Error", str(exc))


# ── Entry point ────────────────────────────────────────────────────────────


if __name__ == "__main__":
    try:
        import customtkinter  # noqa: F401

    except ImportError:
        import subprocess

        subprocess.check_call([sys.executable, "-m", "pip", "install", "customtkinter"])

    App().mainloop()
