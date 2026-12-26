"""Desktop window for the accounts team.

Flow:  pick Excel  ->  (optional) pick output folder  ->  Generate JSON
The heavy work runs in a background thread so the window never freezes; the thread
talks to the window through a queue that the UI polls every 40 ms.
"""
from __future__ import annotations

import csv
import json
import os
import queue
import subprocess
import sys
import threading
import time
import webbrowser
from decimal import Decimal
from tkinter import filedialog, ttk
import tkinter as tk

import customtkinter as ctk

from . import APP_NAME, __version__
from . import constants as C
from .engine import generate
from .masters import DOC_TYPE_LABELS, DOC_TYPE_ORDER
from .portal_login import sign_in
from .secure_store import CredentialStore
from .paths import resource_path
from .theme import (BG, BRAND, BRAND_HOVER, CARD, ERR_BG, ERR_FG, FONT, INFO_BG, INFO_FG, LINE, MUTED,
                    NOTE_BG, NOTE_FG, NOTE_LINE, OK_BG, OK_FG, TEXT, WARN_BG, WARN_FG)
from .guide_window import GuideWindow
from .widgets import PasswordField
from .models import ERROR, RunResult

# ---- look & feel ------------------------------------------------------------------

MAX_ISSUES_SHOWN = 2000


def fmt_inr(d: Decimal) -> str:
    """Indian digit grouping: 3440504.00 -> '₹ 34,40,504.00'."""
    sign = "-" if d < 0 else ""
    whole, frac = f"{abs(d):.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        groups = []
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        if head:
            groups.insert(0, head)
        whole = ",".join(groups + [tail])
    return f"{sign}₹ {whole}.{frac}"


def settings_path() -> str:
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    folder = os.path.join(base, "TravelogyEInvoice")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "settings.json")


def load_settings() -> dict:
    try:
        with open(settings_path(), encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {}


def save_settings(data: dict) -> None:
    try:
        with open(settings_path(), "w", encoding="utf-8") as fh:
            json.dump(data, fh, indent=2)
    except Exception:
        pass


def open_in_explorer(path: str) -> None:
    """Open the folder (and select the file on Windows)."""
    try:
        if sys.platform.startswith("win"):
            if os.path.isfile(path):
                subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
            else:
                os.startfile(path)                              # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", path] if os.path.isfile(path) else ["open", path])
        else:
            subprocess.Popen(["xdg-open", path if os.path.isdir(path) else os.path.dirname(path)])
    except Exception:
        pass


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("light")
        self.title(f"{APP_NAME}  v{__version__}")
        self.geometry(f"1020x{min(990, max(700, self.winfo_screenheight() - 90))}")
        self.minsize(940, 680)
        self.configure(fg_color=BG)

        self.settings = load_settings()
        self.input_path = ""
        self.output_dir = ""
        self.result: RunResult | None = None
        self.queue: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.running = False
        self.t_start = 0.0
        self._last_progress = (0.0, "")
        self.store = CredentialStore()
        self.login_queue: queue.Queue = queue.Queue()
        self.login_busy = False

        self._set_window_icon()
        self._build_header()
        self._build_body()
        self._restore_options()
        self._load_saved_login()

    def _set_window_icon(self, win=None):
        """Title-bar / taskbar icon (Windows).  Silently skipped if the file is missing."""
        win = win or self
        ico = resource_path("assets", "app_icon.ico")
        if not (sys.platform.startswith("win") and os.path.exists(ico)):
            return
        if win is self:
            try:                               # own taskbar identity, so Windows shows OUR icon
                import ctypes
                ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Travelogy.EInvoiceGenerator")
            except Exception:
                pass
        apply = lambda: win.iconbitmap(ico)
        try:
            apply()
        except Exception:
            pass
        win.after(300, lambda: self._safe(apply))    # customtkinter resets the icon at ~200 ms

    @staticmethod
    def _safe(fn):
        try:
            fn()
        except Exception:
            pass

    # ================================================================== layout
    def _build_header(self):
        bar = ctk.CTkFrame(self, fg_color=BRAND, corner_radius=0)
        bar.pack(fill="x")

        # ---- top row: title (left) - Open IRN Portal + version (right) -------------------
        top = ctk.CTkFrame(bar, fg_color="transparent")
        top.pack(fill="x", padx=28, pady=(10, 0))
        left = ctk.CTkFrame(top, fg_color="transparent")
        left.pack(side="left")
        ctk.CTkLabel(left, text="E-Invoice JSON Generator", text_color="white",
                     font=ctk.CTkFont(FONT, 22, "bold")).pack(anchor="w")
        ctk.CTkLabel(left, text="Travelogy Online Private Limited  ·  Excel → GST e-Invoice JSON",
                     text_color="#CCFBF1", font=ctk.CTkFont(FONT, 12)).pack(anchor="w")
        ctk.CTkLabel(top, text=f"v{__version__}", text_color="#99F6E4",
                     font=ctk.CTkFont(FONT, 12)).pack(side="right", padx=(10, 0))
        self.portal_btn = ctk.CTkButton(
            top, text="🌐  Open IRN Portal", width=140, height=30, corner_radius=15, fg_color="transparent",
            border_width=1, border_color="#CCFBF1", hover_color=BRAND_HOVER, text_color="white", cursor="hand2",
            font=ctk.CTkFont(FONT, 12, "bold"), command=self._open_portal)
        self.portal_btn.pack(side="right")

        # ---- sign-in row: user name · password · eye · Save · Login ----------------------
        form = ctk.CTkFrame(bar, fg_color="transparent")
        form.pack(fill="x", padx=28, pady=(8, 0))
        form.grid_columnconfigure(0, weight=1, uniform="cred")
        form.grid_columnconfigure(1, weight=1, uniform="cred")
        lbl = dict(text_color="#CCFBF1", font=ctk.CTkFont(FONT, 11), anchor="w")
        ctk.CTkLabel(form, text="User name", **lbl).grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(form, text="Password", **lbl).grid(row=0, column=1, sticky="w", padx=(10, 0))

        field = dict(height=36, font=ctk.CTkFont(FONT, 13), border_color="#99F6E4", fg_color="#FFFFFF",
                     text_color=TEXT)
        self.user_entry = ctk.CTkEntry(form, **field)
        self.user_entry.grid(row=1, column=0, sticky="ew")
        self.pass_field = PasswordField(form, command=self._login_click, eye_fg="#0B5E57", eye_hover="#094A45",
                                        eye_text="white", **field)
        self.pass_field.grid(row=1, column=1, sticky="ew", padx=(10, 0))
        self.user_entry.bind("<Return>", lambda e: self.pass_field.focus_entry())

        self.save_btn = ctk.CTkButton(form, text="💾  Save", width=92, height=36, fg_color="#0B5E57",
                                      hover_color="#094A45", text_color="white", font=ctk.CTkFont(FONT, 13),
                                      command=self._save_login)
        self.save_btn.grid(row=1, column=2, padx=(10, 0))
        self.login_btn = ctk.CTkButton(form, text="🔐  Login to IRN Portal", width=200, height=36,
                                       fg_color="#FFFFFF", hover_color="#CCFBF1", text_color=BRAND_HOVER,
                                       font=ctk.CTkFont(FONT, 13, "bold"), command=self._login_click)
        self.login_btn.grid(row=1, column=3, padx=(10, 0))

        # ---- status line + highlighted "Forget saved login" ----------------------------------
        foot = ctk.CTkFrame(bar, fg_color="transparent")
        foot.pack(fill="x", padx=28, pady=(5, 9))
        self.forget_btn = ctk.CTkButton(foot, text="🗑  Forget saved login", width=150, height=24, corner_radius=12,
                                        fg_color="#FBBF24", hover_color="#F59E0B", text_color="#422006",
                                        font=ctk.CTkFont(FONT, 11, "bold"), command=self._forget_login)
        self.forget_btn.pack(side="right", padx=(10, 0))
        self.login_status = ctk.CTkLabel(foot, text="", text_color="#CCFBF1", anchor="w", justify="left",
                                         wraplength=720, font=ctk.CTkFont(FONT, 11))
        self.login_status.pack(side="left", fill="x", expand=True)

    def _card(self, parent, title: str, step: str | None = None):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14, border_width=1, border_color=LINE)
        card.pack(fill="x", pady=(0, 8))
        head = ctk.CTkFrame(card, fg_color="transparent")
        head.pack(fill="x", padx=18, pady=(9, 4))
        if step:
            ctk.CTkLabel(head, text=step, width=26, height=26, corner_radius=13, fg_color=BRAND,
                         text_color="white", font=ctk.CTkFont(FONT, 12, "bold")).pack(side="left")
        ctk.CTkLabel(head, text=title, text_color=TEXT,
                     font=ctk.CTkFont(FONT, 15, "bold")).pack(side="left", padx=(8 if step else 0, 0))
        body = ctk.CTkFrame(card, fg_color="transparent")
        body.pack(fill="x", padx=18, pady=(0, 10))
        return body

    def _build_body(self):
        # footer first (packed at the bottom), so it always stays visible under the scrolling area
        footer = ctk.CTkFrame(self, fg_color=BG, height=28, corner_radius=0)
        footer.pack(side="bottom", fill="x")
        footer.pack_propagate(False)
        ctk.CTkLabel(footer, text="@SG", text_color="#5B8F8A", fg_color="transparent",
                     font=ctk.CTkFont(FONT, 15, "bold", "italic")).pack(side="right", padx=26)

        # everything below the green header scrolls when the window is not tall enough
        self.body_scroll = ctk.CTkScrollableFrame(self, fg_color="transparent", corner_radius=0)
        self.body_scroll.pack(fill="both", expand=True, padx=(18, 8), pady=(6, 0))
        wrap = ctk.CTkFrame(self.body_scroll, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=(10, 6), pady=(6, 0))

        # ---- 1. Excel file -------------------------------------------------------
        b = self._card(wrap, "Choose the Excel sheet", "1")
        row = ctk.CTkFrame(b, fg_color="transparent")
        row.pack(fill="x")
        self.in_entry = ctk.CTkEntry(row, height=38, state="readonly", placeholder_text="No file selected yet",
                                     font=ctk.CTkFont(FONT, 13), border_color=LINE, fg_color="#F8FAFC")
        self.in_entry.pack(side="left", fill="x", expand=True)
        self.browse_btn = ctk.CTkButton(row, text="Browse…", width=120, height=38, fg_color=BRAND,
                                        hover_color=BRAND_HOVER, font=ctk.CTkFont(FONT, 13, "bold"),
                                        command=self._browse_input)
        self.browse_btn.pack(side="left", padx=(10, 0))
        info_row = ctk.CTkFrame(b, fg_color="transparent")
        info_row.pack(fill="x", pady=(6, 0))
        self.file_info = ctk.CTkLabel(info_row, text="Accepts .xlsx and .xlsm - one row per invoice line.",
                                      text_color=MUTED, font=ctk.CTkFont(FONT, 12), anchor="w")
        self.file_info.pack(side="left")
        self.guide_btn = ctk.CTkButton(info_row, text="📘  Before proceeding: View Sample sheet & Important notes",
                                       height=36, corner_radius=18, fg_color="#FBBF24", hover_color="#F59E0B",
                                       border_width=2, border_color="#D97706", text_color="#422006",
                                       font=ctk.CTkFont(FONT, 13, "bold"), cursor="hand2",
                                       command=self._open_guide)
        self.guide_btn.pack(side="right")

        # ---- 2. Output + options ---------------------------------------------------
        b = self._card(wrap, "Where to save the JSON", "2")
        row = ctk.CTkFrame(b, fg_color="transparent")
        row.pack(fill="x")
        self.out_entry = ctk.CTkEntry(row, height=38, state="readonly",
                                      placeholder_text="Same folder as the Excel file",
                                      font=ctk.CTkFont(FONT, 13), border_color=LINE, fg_color="#F8FAFC")
        self.out_entry.pack(side="left", fill="x", expand=True)
        self.out_btn = ctk.CTkButton(row, text="Change…", width=120, height=38, fg_color="#E2E8F0",
                                     hover_color="#CBD5E1", text_color=TEXT, font=ctk.CTkFont(FONT, 13),
                                     command=self._browse_output)
        self.out_btn.pack(side="left", padx=(10, 0))

        opts = ctk.CTkFrame(b, fg_color="transparent")
        opts.pack(fill="x", pady=(10, 0))
        self.var_sort = ctk.BooleanVar(value=True)
        self.var_skip = ctk.BooleanVar(value=False)
        self.var_split = ctk.BooleanVar(value=True)
        self.var_sep = ctk.BooleanVar(value=True)
        self.var_mb = ctk.StringVar(value=str(C.DEFAULT_MAX_FILE_MB))
        cb = dict(font=ctk.CTkFont(FONT, 12), text_color=TEXT, fg_color=BRAND, hover_color=BRAND_HOVER,
                  checkbox_width=20, checkbox_height=20)
        ctk.CTkCheckBox(opts, text="Sort invoices by Document Number", variable=self.var_sort, **cb
                        ).pack(side="left", padx=(0, 22))
        ctk.CTkCheckBox(opts, text="Skip invoices that have errors (write the rest)", variable=self.var_skip, **cb
                        ).pack(side="left", padx=(0, 22))
        ctk.CTkCheckBox(opts, text="Split files bigger than", variable=self.var_split, **cb).pack(side="left")
        ctk.CTkEntry(opts, width=48, height=28, textvariable=self.var_mb, justify="center",
                     font=ctk.CTkFont(FONT, 12), border_color=LINE).pack(side="left", padx=6)
        ctk.CTkLabel(opts, text="MB", text_color=TEXT, font=ctk.CTkFont(FONT, 12)).pack(side="left")
        opts2 = ctk.CTkFrame(b, fg_color="transparent")
        opts2.pack(fill="x", pady=(8, 0))
        ctk.CTkCheckBox(opts2, text="Write Tax Invoices and Credit Notes in separate files "
                                    "(named E-INVOICE_V1_JSON_<TYPE>_<from>_TO_<to>.json)",
                        variable=self.var_sep, **cb).pack(side="left")

        # ---- 3. Generate ---------------------------------------------------------------
        b = self._card(wrap, "Generate", "3")
        row = ctk.CTkFrame(b, fg_color="transparent")
        row.pack(fill="x")
        self.go_btn = ctk.CTkButton(row, text="⚡  Generate JSON", height=42, width=220, fg_color=BRAND,
                                    hover_color=BRAND_HOVER, font=ctk.CTkFont(FONT, 15, "bold"),
                                    command=self._start, state="disabled")
        self.go_btn.pack(side="left")
        self.cancel_btn = ctk.CTkButton(row, text="Cancel", height=42, width=100, fg_color="#E2E8F0",
                                        hover_color="#CBD5E1", text_color=TEXT, font=ctk.CTkFont(FONT, 13),
                                        command=lambda: self.cancel_event.set())
        prog = ctk.CTkFrame(row, fg_color="transparent")
        prog.pack(side="left", fill="x", expand=True, padx=(18, 0))
        top = ctk.CTkFrame(prog, fg_color="transparent")
        top.pack(fill="x")
        self.stage_lbl = ctk.CTkLabel(top, text="Ready", text_color=MUTED, anchor="w", font=ctk.CTkFont(FONT, 12))
        self.stage_lbl.pack(side="left")
        self.pct_lbl = ctk.CTkLabel(top, text="0%", text_color=TEXT, anchor="e", font=ctk.CTkFont(FONT, 12, "bold"))
        self.pct_lbl.pack(side="right")
        self.bar = ctk.CTkProgressBar(prog, height=12, progress_color=BRAND, fg_color="#E2E8F0")
        self.bar.set(0)
        self.bar.pack(fill="x", pady=(4, 0))

        # ---- results -----------------------------------------------------------------------
        self.result_wrap = ctk.CTkFrame(wrap, fg_color="transparent")
        self.result_wrap.pack(fill="both", expand=True)

        self.banner = ctk.CTkFrame(self.result_wrap, corner_radius=12)
        self.banner_lbl = ctk.CTkLabel(self.banner, text="", anchor="w", justify="left", wraplength=880,
                                       font=ctk.CTkFont(FONT, 13, "bold"))
        self.banner_lbl.pack(fill="x", padx=16, pady=10)

        self.sum_head = ctk.CTkFrame(self.result_wrap, fg_color="transparent")
        self.sum_lbl = ctk.CTkLabel(self.sum_head, text="", text_color=TEXT, anchor="w",
                                    font=ctk.CTkFont(FONT, 13, "bold"))
        self.sum_lbl.pack(side="left")
        self.type_sel = ctk.CTkSegmentedButton(self.sum_head, values=["-"], command=self._on_type_select,
                                               selected_color=BRAND, selected_hover_color=BRAND_HOVER,
                                               font=ctk.CTkFont(FONT, 12))

        self.tiles = ctk.CTkFrame(self.result_wrap, fg_color="transparent")
        for c in range(5):
            self.tiles.grid_columnconfigure(c, weight=1, uniform="tile")
        self.tile_vals = {}
        # (key, label, row, column, column-span)
        for key, label, r, c, span in (
                ("inv", "Documents", 0, 0, 1), ("items", "Line items", 0, 1, 1),
                ("tax", "Total taxable value", 0, 2, 1), ("oth", "Total Other Charges", 0, 3, 1),
                ("rnd", "Total Round off", 0, 4, 1),
                ("sgst", "Total SGST", 1, 0, 1), ("cgst", "Total CGST", 1, 1, 1),
                ("igst", "Total IGST", 1, 2, 1), ("tot", "Total invoice value", 1, 3, 2)):
            t = ctk.CTkFrame(self.tiles, fg_color=CARD, corner_radius=12, border_width=1, border_color=LINE)
            t.grid(row=r, column=c, columnspan=span, sticky="ew", padx=(0, 8), pady=(0, 8))
            ctk.CTkLabel(t, text=label, text_color=MUTED, font=ctk.CTkFont(FONT, 11)).pack(anchor="w", padx=12, pady=(6, 0))
            v = ctk.CTkLabel(t, text="-", text_color=TEXT, font=ctk.CTkFont(FONT, 15, "bold"))
            v.pack(anchor="w", padx=12, pady=(0, 6))
            self.tile_vals[key] = v

        self.actions = ctk.CTkFrame(self.result_wrap, fg_color="transparent")
        self.open_btn = ctk.CTkButton(self.actions, text="📂  Show JSON in folder", height=34, fg_color=BRAND,
                                      hover_color=BRAND_HOVER, font=ctk.CTkFont(FONT, 12, "bold"),
                                      command=self._open_output)
        self.csv_btn = ctk.CTkButton(self.actions, text="⬇  Save issue list (CSV)", height=34, fg_color="#E2E8F0",
                                     hover_color="#CBD5E1", text_color=TEXT, font=ctk.CTkFont(FONT, 12),
                                     command=self._save_issues)
        self.files_lbl = ctk.CTkLabel(self.actions, text="", text_color=MUTED, anchor="w",
                                      font=ctk.CTkFont(FONT, 11))

        self.table_frame = ctk.CTkFrame(self.result_wrap, fg_color=CARD, corner_radius=12,
                                        border_width=1, border_color=LINE)
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Issues.Treeview", rowheight=26, font=(FONT, 10), background=CARD,
                        fieldbackground=CARD, foreground=TEXT, borderwidth=0)
        style.configure("Issues.Treeview.Heading", font=(FONT, 10, "bold"), background="#F8FAFC",
                        foreground=MUTED, relief="flat")
        style.map("Issues.Treeview", background=[("selected", "#CCFBF1")], foreground=[("selected", TEXT)])
        cols = ("sev", "row", "doc", "col", "msg")
        self.tree = ttk.Treeview(self.table_frame, columns=cols, show="headings", style="Issues.Treeview",
                                 height=7)
        for c, text, w, anchor in (("sev", "Type", 78, "w"), ("row", "Excel row", 76, "center"),
                                   ("doc", "Document No.", 120, "w"), ("col", "Column", 170, "w"),
                                   ("msg", "What to fix", 380, "w")):
            self.tree.heading(c, text=text, anchor="w" if anchor == "w" else "center")
            self.tree.column(c, width=w, minwidth=w, anchor=anchor, stretch=(c == "msg"))
        self.tree.tag_configure("ERROR", background="#FEF2F2", foreground=ERR_FG)
        self.tree.tag_configure("WARNING", background="#FFFBEB", foreground=WARN_FG)
        self.detail_lbl = ctk.CTkLabel(self.table_frame, text="Click a row to read the full message.",
                                       text_color=MUTED, anchor="w", justify="left", wraplength=900,
                                       font=ctk.CTkFont(FONT, 11))
        self.detail_lbl.pack(side="bottom", fill="x", padx=12, pady=(0, 8))
        sb = ctk.CTkScrollbar(self.table_frame, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        sb.pack(side="right", fill="y", padx=(0, 6), pady=8)
        self.tree.bind("<<TreeviewSelect>>", self._show_detail)
        self.tree.bind("<MouseWheel>", lambda e: (self.tree.yview_scroll(-1 if e.delta > 0 else 1, "units"),
                                                  "break")[1])

        self._empty_hint = ctk.CTkLabel(
            self.result_wrap, text_color=MUTED, justify="left", font=ctk.CTkFont(FONT, 12),
            text="Tip: the program checks GSTIN, state, tax and totals for every invoice before it writes "
                 "the file,\nso mistakes are caught here and not on the e-invoice portal.")
        self._empty_hint.pack(anchor="w", pady=(4, 0))

    # ============================================================== portal sign-in
    def _login_msg(self, text: str, kind: str = "info"):
        color = {"info": "#CCFBF1", "ok": "#BBF7D0", "warn": "#FDE68A", "err": "#FECACA"}[kind]
        self.login_status.configure(text=text, text_color=color)

    def _load_saved_login(self):
        if not self.store.available():
            self.save_btn.configure(state="disabled")
            self.forget_btn.configure(state="disabled")
            self._login_msg("Tip: the CAPTCHA is typed by you on the portal. (Saving the login works on Windows only.)")
            return
        saved = self.store.load()
        if saved:
            self.user_entry.insert(0, saved[0])
            self.pass_field.set(saved[1])
            self._login_msg("✔ Saved login loaded - stored encrypted on this PC only.", "ok")
        else:
            self._login_msg("Type your portal user name and password. Press Save to remember them on this PC only. "
                            "The CAPTCHA is typed by you on the portal.")

    def _credentials(self):
        return self.user_entry.get().strip(), self.pass_field.get()

    def _save_login(self):
        user, pwd = self._credentials()
        if not user or not pwd:
            self._login_msg("Please type both the user name and the password first.", "warn")
            return
        try:
            self.store.save(user, pwd)
            self._login_msg("✔ Saved on this PC. It is encrypted for this Windows user and this computer - it "
                            "cannot be opened on another PC, even if the file is copied.", "ok")
        except Exception as exc:
            self._login_msg(f"Could not save: {exc}", "err")

    def _forget_login(self):
        self.store.clear()
        self.user_entry.delete(0, "end")
        self.pass_field.clear()
        self._login_msg("Saved login removed from this PC.", "info")

    def _login_click(self):
        if self.login_busy:
            return
        user, pwd = self._credentials()
        if not user or not pwd:
            self._login_msg("Please type both the user name and the password first.", "warn")
            return
        self.login_busy = True
        self.login_btn.configure(state="disabled", text="Opening…")
        self._login_msg("Starting…")
        self.login_queue = queue.Queue()
        q = self.login_queue

        def work():
            res = sign_in(user, pwd, status=lambda m: q.put(("s", m)))
            q.put(("done", res))

        threading.Thread(target=work, daemon=True).start()
        self.after(120, self._poll_login)

    def _poll_login(self):
        done = None
        try:
            while True:
                kind, payload = self.login_queue.get_nowait()
                if kind == "s":
                    self._login_msg(payload)
                else:
                    done = payload
        except queue.Empty:
            pass
        if done is None:
            self.after(120, self._poll_login)
            return
        self.login_busy = False
        self.login_btn.configure(state="normal", text="🔐  Login to IRN Portal")
        self._login_msg(("✔ " if done.ok else "⚠ ") + done.message, "ok" if done.ok else "warn")

    # ============================================================== helpers
    def _restore_options(self):
        s = self.settings
        self.var_sort.set(s.get("sort", True))
        self.var_skip.set(s.get("skip", False))
        self.var_split.set(s.get("split", True))
        self.var_sep.set(s.get("separate", True))
        self.var_mb.set(str(s.get("max_mb", C.DEFAULT_MAX_FILE_MB)))
        self.output_dir = s.get("output_dir", "") if s.get("fixed_output") else ""
        self._set_entry(self.out_entry, self.output_dir)

    def _persist(self):
        self.settings.update(sort=self.var_sort.get(), skip=self.var_skip.get(), split=self.var_split.get(),
                             separate=self.var_sep.get(), max_mb=self._max_mb_value(), output_dir=self.output_dir,
                             fixed_output=bool(self.output_dir))
        save_settings(self.settings)

    @staticmethod
    def _set_entry(entry: ctk.CTkEntry, text: str):
        entry.configure(state="normal")
        entry.delete(0, "end")
        entry.insert(0, text)
        entry.configure(state="readonly")

    def _max_mb_value(self) -> float:
        try:
            v = float(self.var_mb.get())
            return v if v > 0 else C.DEFAULT_MAX_FILE_MB
        except ValueError:
            return C.DEFAULT_MAX_FILE_MB

    def _set_busy(self, busy: bool):
        self.running = busy
        state = "disabled" if busy else "normal"
        self.browse_btn.configure(state=state)
        self.out_btn.configure(state=state)
        self.go_btn.configure(state="disabled" if busy or not self.input_path else "normal")
        if busy:
            self.cancel_btn.pack(side="left", padx=(10, 0))
        else:
            self.cancel_btn.pack_forget()

    # ============================================================== actions
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select the Excel sheet", initialdir=self.settings.get("input_dir") or None,
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if not path:
            return
        self.input_path = path
        self.settings["input_dir"] = os.path.dirname(path)
        self._set_entry(self.in_entry, path)
        size = os.path.getsize(path) / 1024
        self.file_info.configure(text=f"{os.path.basename(path)}  ·  {size:,.0f} KB  ·  ready to generate",
                                 text_color=OK_FG)
        self.go_btn.configure(state="normal")
        self._reset_progress()
        self._hide_results()

    def _browse_output(self):
        d = filedialog.askdirectory(title="Choose the folder for the JSON file",
                                    initialdir=self.output_dir or self.settings.get("input_dir") or None)
        if d:
            self.output_dir = d
            self._set_entry(self.out_entry, d)

    def _reset_progress(self):
        self.bar.set(0)
        self.pct_lbl.configure(text="0%")
        self.stage_lbl.configure(text="Ready", text_color=MUTED)

    def _scroll_body(self, fraction: float):
        try:
            self.body_scroll._parent_canvas.yview_moveto(fraction)
        except Exception:
            pass

    def _hide_results(self):
        for w in (self.banner, self.sum_head, self.tiles, self.actions, self.table_frame,
                  self.open_btn, self.csv_btn, self.files_lbl):
            w.pack_forget()
        self._empty_hint.pack(anchor="w", pady=(4, 0))

    def _start(self):
        if self.running or not self.input_path:
            return
        self._persist()
        self._hide_results()
        self._empty_hint.pack_forget()
        self._scroll_body(0.0)
        self.cancel_event = threading.Event()
        self.queue = queue.Queue()
        self._set_busy(True)
        self.t_start = time.perf_counter()
        self._last_progress = (0.0, "Starting…")

        kwargs = dict(
            input_path=self.input_path,
            output_dir=self.output_dir or None,
            skip_invalid=self.var_skip.get(),
            max_mb=self._max_mb_value() if self.var_split.get() else None,
            sort_by_doc_no=self.var_sort.get(),
            separate_by_type=self.var_sep.get(),
            cancel=self.cancel_event,
        )

        def work():
            res = generate(progress=lambda f, m: self.queue.put(("p", f, m)), **kwargs)
            self.queue.put(("done", res))

        threading.Thread(target=work, daemon=True).start()
        self.after(40, self._poll)

    def _poll(self):
        done = None
        try:
            while True:
                msg = self.queue.get_nowait()
                if msg[0] == "p":
                    self._last_progress = (msg[1], msg[2])
                else:
                    done = msg[1]
        except queue.Empty:
            pass
        frac, text = self._last_progress
        self.bar.set(frac)
        self.pct_lbl.configure(text=f"{int(frac * 100)}%")
        self.stage_lbl.configure(text=f"{text}   ({time.perf_counter() - self.t_start:.1f}s)", text_color=MUTED)
        if done is not None:
            self._finish(done)
        else:
            self.after(40, self._poll)

    # ============================================================== results
    def _banner(self, kind: str, text: str):
        bg, fg = {"ok": (OK_BG, OK_FG), "warn": (WARN_BG, WARN_FG), "err": (ERR_BG, ERR_FG),
                  "info": (INFO_BG, INFO_FG)}[kind]
        self.banner.configure(fg_color=bg)
        self.banner_lbl.configure(text=text, text_color=fg)
        self.banner.pack(fill="x", pady=(0, 10))

    def _finish(self, res: RunResult):
        self._finish_inner(res)
        self.after(150, lambda: self._scroll_body(1.0))      # bring the results into view

    def _finish_inner(self, res: RunResult):
        self._set_busy(False)
        self.result = res
        self._empty_hint.pack_forget()
        self.bar.set(1.0 if (res.ok or res.errors) else self.bar.get())
        self.pct_lbl.configure(text="100%" if (res.ok or res.errors) else self.pct_lbl.cget("text"))
        self.stage_lbl.configure(text=f"Finished in {res.elapsed:.2f}s", text_color=MUTED)

        if res.cancelled:
            self._banner("info", "Cancelled - no file was written.")
            return
        if res.fatal_error:
            self._banner("err", "⚠  " + res.fatal_error)
            if res.issues:
                self._fill_table(res)
            return

        if res.ok:
            types = [t for t in DOC_TYPE_ORDER if t in res.summaries]
            self.sum_head.pack(fill="x", pady=(0, 6))
            self.tiles.pack(fill="x", pady=(0, 2))
            if len(types) > 1:
                self.type_sel.configure(values=[DOC_TYPE_LABELS[t][1] for t in types])
                self.type_sel.pack(side="right")
            else:
                self.type_sel.pack_forget()
            self._type_keys = {DOC_TYPE_LABELS[t][1]: t for t in types}
            first = types[0]
            self.type_sel.set(DOC_TYPE_LABELS[first][1])
            self._render_summary(first)
            n_files = len(res.output_files)
            parts = " + ".join(f"{res.summaries[t].documents:,} "
                               f"{DOC_TYPE_LABELS[t][0 if res.summaries[t].documents == 1 else 1]}"
                               for t in types)
            msg = f"✔  {parts} written to JSON in {res.elapsed:.2f} seconds"
            if n_files > 1:
                msg += f"  -  {n_files} files"
            kind = "ok"
            if res.invoices_skipped:
                msg += f"\n⚠  {res.invoices_skipped:,} invoice(s) with errors were SKIPPED - see the list below."
                kind = "warn"
            elif res.warnings:
                msg += f"\n{res.warnings:,} warning(s) - the file is fine, but please have a look below."
                kind = "warn"
            self._banner(kind, msg)
            self.actions.pack(fill="x", pady=(0, 8))
            self.open_btn.pack(side="left")
            names = ", ".join(os.path.basename(p) for p in res.output_files[:3])
            if n_files > 3:
                names += f" … (+{n_files - 3} more)"
            self.files_lbl.configure(text=f"  {names}")
            self.files_lbl.pack(side="left", padx=8)
        else:
            self._banner("err",
                         f"✖  Nothing was written - {res.invoices_skipped:,} of {res.invoices_total:,} invoices "
                         f"have errors.\nFix the Excel rows listed below and run again, or tick "
                         f"“Skip invoices that have errors” to write the valid ones now.")
            self.actions.pack(fill="x", pady=(0, 8))

        if res.issues:
            self.csv_btn.pack(side="right")
            self._fill_table(res)

    def _on_type_select(self, label: str):
        self._render_summary(self._type_keys.get(label))

    def _render_summary(self, doc_type):
        sm = self.result.summaries.get(doc_type) if self.result else None
        if sm is None:
            return
        self.sum_lbl.configure(text=f"Totals for {DOC_TYPE_LABELS[doc_type][1]}")
        for k, v in (("inv", f"{sm.documents:,}"), ("items", f"{sm.items:,}"),
                     ("tax", fmt_inr(sm.taxable)), ("oth", fmt_inr(sm.other)),
                     ("rnd", fmt_inr(sm.round_off)), ("sgst", fmt_inr(sm.sgst)),
                     ("cgst", fmt_inr(sm.cgst)), ("igst", fmt_inr(sm.igst)),
                     ("tot", fmt_inr(sm.total))):
            self.tile_vals[k].configure(text=v)

    def _fill_table(self, res: RunResult):
        self.tree.delete(*self.tree.get_children())
        for i in res.issues[:MAX_ISSUES_SHOWN]:
            self.tree.insert("", "end", tags=(i.severity,), values=(
                "Error" if i.severity == ERROR else "Warning", i.excel_row or "", i.doc_no, i.field, i.message))
        self.table_frame.pack(fill="both", expand=True)
        if len(res.issues) > MAX_ISSUES_SHOWN:
            self.stage_lbl.configure(text=f"Showing first {MAX_ISSUES_SHOWN:,} of {len(res.issues):,} issues - "
                                          "save the CSV for the full list")

    def _show_detail(self, _event=None):
        sel = self.tree.selection()
        if sel:
            sev, row, doc, col, msg = self.tree.item(sel[0], "values")
            self.detail_lbl.configure(text=f"Row {row} · {doc} · {col}: {msg}", text_color=TEXT)

    def _open_guide(self):
        """Open (or bring forward) the sample-sheet and notes window."""
        win = getattr(self, "_guide_win", None)
        try:
            if win is not None and win.winfo_exists():
                win.deiconify(); win.lift(); win.focus_force()
                return
        except Exception:
            pass
        self._guide_win = GuideWindow(self, set_icon=self._set_window_icon)

    def _open_portal(self):
        """Open the GST e-Invoice portal in the user's default browser."""
        try:
            if not webbrowser.open(C.PORTAL_URL, new=2):
                raise RuntimeError("no browser reported")
        except Exception:
            try:
                if sys.platform.startswith("win"):
                    os.startfile(C.PORTAL_URL)                  # type: ignore[attr-defined]
            except Exception:
                pass

    def _open_output(self):
        if self.result and self.result.output_files:
            open_in_explorer(self.result.output_files[0])

    def _save_issues(self):
        if not self.result or not self.result.issues:
            return
        base = os.path.splitext(os.path.basename(self.input_path))[0]
        path = filedialog.asksaveasfilename(
            title="Save the issue list", defaultextension=".csv", initialfile=f"{base}_issues.csv",
            initialdir=os.path.dirname(self.input_path), filetypes=[("CSV (opens in Excel)", "*.csv")])
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh)
            w.writerow(["Type", "Excel row", "Document No.", "Column", "What to fix"])
            for i in self.result.issues:
                w.writerow(["Error" if i.severity == ERROR else "Warning", i.excel_row or "", i.doc_no,
                            i.field, i.message])


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
