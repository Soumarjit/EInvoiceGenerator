"""The "Sample sheet & notes" window.

Tabs
  * Sample sheet  - the example Excel (headings + first rows) shown right here, with buttons to
                    save a copy or open it in Excel
  * Column guide  - what to type in every column
  * Important notes - accepted values, special supply types, what is checked, how the JSON is named
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from tkinter import filedialog, ttk
from typing import List

import customtkinter as ctk
from openpyxl import load_workbook

from .guide import COLUMN_GUIDE, HOW_TO_USE, NOTES, SAMPLE_INTRO
from .paths import resource_path
from .theme import (BG, BRAND, BRAND_HOVER, CARD, ERR_FG, FONT, LINE, MUTED, NOTE_BG, NOTE_FG, NOTE_LINE, OK_FG,
                    TEXT)

SAMPLE_FILE = resource_path("assets", "sample_einvoice_data.xlsx")
SAMPLE_ROWS_SHOWN = 20


def _cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else f"{v:g}"
    return str(v)


def read_sample(path: str = SAMPLE_FILE):
    """(headings, rows) of the first sheet of the sample workbook."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        rows = [[_cell_text(c) for c in r] for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    rows = [r for r in rows if any(r)]
    return rows[0], rows[1:SAMPLE_ROWS_SHOWN + 1]


class GuideWindow(ctk.CTkToplevel):
    def __init__(self, parent, set_icon=None):
        super().__init__(parent)
        self.title("Sample sheet & notes")
        self.geometry("1080x720")
        self.minsize(900, 560)
        self.configure(fg_color=BG)
        self.transient(parent)
        if set_icon:
            set_icon(self)

        tabs = ctk.CTkTabview(self, fg_color=CARD, segmented_button_selected_color="#5EEAD4",
                              segmented_button_selected_hover_color="#2DD4BF",
                              segmented_button_unselected_color="#E2E8F0",
                              segmented_button_unselected_hover_color="#CCFBF1", text_color=TEXT,
                              corner_radius=12, border_width=1, border_color=LINE)
        tabs.pack(fill="both", expand=True, padx=16, pady=16)
        for name in ("How to use", "Sample sheet", "Column guide", "Important notes"):
            tabs.add(name)
        self._build_howto(tabs.tab("How to use"))
        self._build_sample(tabs.tab("Sample sheet"))
        self._build_columns(tabs.tab("Column guide"))
        self._build_notes(tabs.tab("Important notes"))
        tabs.set("How to use")
        self.after(150, self.lift)

    # ------------------------------------------------------------------ how to use
    def _build_howto(self, tab):
        box = ctk.CTkScrollableFrame(tab, fg_color="transparent")
        box.pack(fill="both", expand=True)
        for n, (title, text) in enumerate(HOW_TO_USE, start=1):
            card = ctk.CTkFrame(box, fg_color="#F8FAFC", border_width=1, border_color=LINE, corner_radius=10)
            card.pack(fill="x", padx=4, pady=(0, 8))
            ctk.CTkLabel(card, text=str(n), width=30, height=30, corner_radius=15, fg_color=BRAND, text_color="white",
                         font=ctk.CTkFont(FONT, 13, "bold")).grid(row=0, column=0, rowspan=2, padx=(12, 10),
                                                                  pady=12, sticky="n")
            ctk.CTkLabel(card, text=title, text_color=TEXT, anchor="w",
                         font=ctk.CTkFont(FONT, 14, "bold")).grid(row=0, column=1, sticky="w", pady=(10, 0))
            ctk.CTkLabel(card, text=text, text_color=TEXT, anchor="w", justify="left", wraplength=900,
                         font=ctk.CTkFont(FONT, 12)).grid(row=1, column=1, sticky="w", pady=(2, 12), padx=(0, 14))

    # ------------------------------------------------------------------ sample sheet
    def _build_sample(self, tab):
        ctk.CTkLabel(tab, text=SAMPLE_INTRO, text_color=TEXT, anchor="w", justify="left", wraplength=980,
                     font=ctk.CTkFont(FONT, 13)).pack(fill="x", padx=8, pady=(4, 8))

        bar = ctk.CTkFrame(tab, fg_color="transparent")
        bar.pack(fill="x", padx=8, pady=(0, 8))
        ctk.CTkButton(bar, text="💾  Save a copy of the sample sheet…", height=34, fg_color=BRAND,
                      hover_color=BRAND_HOVER, font=ctk.CTkFont(FONT, 12, "bold"),
                      command=self._save_copy).pack(side="left")
        ctk.CTkButton(bar, text="📊  Open sample in Excel", height=34, fg_color="#E2E8F0", hover_color="#CBD5E1",
                      text_color=TEXT, font=ctk.CTkFont(FONT, 12), command=self._open_excel
                      ).pack(side="left", padx=(10, 0))
        self.msg = ctk.CTkLabel(bar, text="", text_color=MUTED, anchor="w", font=ctk.CTkFont(FONT, 12))
        self.msg.pack(side="left", padx=14)

        frame = ctk.CTkFrame(tab, fg_color=CARD, border_width=1, border_color=LINE, corner_radius=8)
        frame.pack(fill="both", expand=True, padx=8, pady=(0, 4))
        try:
            headings, rows = read_sample()
        except Exception as exc:
            ctk.CTkLabel(frame, text=f"The sample sheet could not be opened.\n{exc}", text_color=ERR_FG
                         ).pack(padx=20, pady=20)
            return

        ids = [f"c{i}" for i in range(len(headings))]
        tree = ttk.Treeview(frame, columns=ids, show="headings", style="Issues.Treeview", height=10)
        for cid, h in zip(ids, headings):
            tree.heading(cid, text=h, anchor="w")
            tree.column(cid, width=min(max(len(h) * 8 + 26, 96), 230), minwidth=70, stretch=False, anchor="w")
        for r in rows:
            tree.insert("", "end", values=r + [""] * (len(ids) - len(r)))
        xs = ctk.CTkScrollbar(frame, orientation="horizontal", command=tree.xview)
        ys = ctk.CTkScrollbar(frame, command=tree.yview)
        tree.configure(xscrollcommand=xs.set, yscrollcommand=ys.set)
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew", padx=(6, 0), pady=(6, 0))
        ys.grid(row=0, column=1, sticky="ns", pady=(6, 0), padx=(0, 4))
        xs.grid(row=1, column=0, sticky="ew", padx=6, pady=(0, 4))
        ctk.CTkLabel(tab, text=f"{len(headings)} columns · first {len(rows)} rows shown · scroll sideways to see "
                               "all headings. The full sample (with a “How to fill” sheet) opens in Excel.",
                     text_color=MUTED, anchor="w", font=ctk.CTkFont(FONT, 11)).pack(fill="x", padx=8, pady=(2, 0))

    def _say(self, text: str, ok: bool = True):
        self.msg.configure(text=text, text_color=OK_FG if ok else ERR_FG)

    def _save_copy(self):
        path = filedialog.asksaveasfilename(
            parent=self, title="Save a copy of the sample sheet", defaultextension=".xlsx",
            initialfile="EINVOICE_DATA_sample.xlsx", filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        try:
            shutil.copyfile(SAMPLE_FILE, path)
            self._say("✔ Saved - fill it in with your invoices and pick it in step 1.")
        except OSError as exc:
            self._say(f"Could not save: {exc}", ok=False)

    def _open_excel(self):
        tmp = os.path.join(tempfile.gettempdir(), "EINVOICE_DATA_sample.xlsx")
        try:
            shutil.copyfile(SAMPLE_FILE, tmp)               # open a copy, never the bundled original
            if sys.platform.startswith("win"):
                os.startfile(tmp)                           # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", tmp])
            else:
                subprocess.Popen(["xdg-open", tmp])
            self._say("Opening in Excel…")
        except Exception as exc:
            self._say(f"Could not open Excel: {exc}", ok=False)

    # ------------------------------------------------------------------ column guide
    def _build_columns(self, tab):
        box = ctk.CTkScrollableFrame(tab, fg_color="transparent")
        box.pack(fill="both", expand=True)
        widths = (190, 74, 460, 180)
        for c, (title, w) in enumerate(zip(("Column heading", "Needed", "What to enter", "Example"), widths)):
            ctk.CTkLabel(box, text=title, text_color="white", fg_color=BRAND, anchor="w", width=w, height=28,
                         corner_radius=4, font=ctk.CTkFont(FONT, 12, "bold")
                         ).grid(row=0, column=c, sticky="ew", padx=(0, 2), pady=(0, 4), ipadx=6)
        for r, (heading, needed, what, example) in enumerate(COLUMN_GUIDE, start=1):
            bg = "#F8FAFC" if r % 2 else CARD
            req = needed == "Required"
            cells = ((heading, TEXT, True, widths[0]), (needed, BRAND if req else MUTED, req, widths[1]),
                     (what, TEXT, False, widths[2]), (example, MUTED, False, widths[3]))
            for c, (text, color, bold, w) in enumerate(cells):
                ctk.CTkLabel(box, text=text, text_color=color, anchor="nw", justify="left", fg_color=bg,
                             width=w, wraplength=w - 12, corner_radius=0,
                             font=ctk.CTkFont(FONT, 12, "bold" if bold else "normal")
                             ).grid(row=r, column=c, sticky="nsew", padx=(0, 2), pady=(0, 2), ipadx=6, ipady=3)

    # ------------------------------------------------------------------ notes
    def _build_notes(self, tab):
        box = ctk.CTkScrollableFrame(tab, fg_color="transparent")
        box.pack(fill="both", expand=True)
        for title, bullets in NOTES:
            card = ctk.CTkFrame(box, fg_color=NOTE_BG, border_width=1, border_color=NOTE_LINE, corner_radius=10)
            card.pack(fill="x", padx=4, pady=(0, 10))
            ctk.CTkLabel(card, text=title, text_color=NOTE_FG, anchor="w",
                         font=ctk.CTkFont(FONT, 14, "bold")).pack(fill="x", padx=14, pady=(10, 4))
            for b in bullets:
                ctk.CTkLabel(card, text="•  " + b, text_color=TEXT, anchor="w", justify="left", wraplength=940,
                             font=ctk.CTkFont(FONT, 12)).pack(fill="x", padx=18, pady=(0, 4))
            ctk.CTkFrame(card, height=6, fg_color="transparent").pack()
