"""A password box that behaves like a phone keyboard:

  * each typed character is shown for a moment (~0.7 s), then turns into a dot
  * an eye button shows the whole password only while the mouse button is HELD down
  * copying/cutting from the box is blocked (the box only ever contains dots)

The real password lives in `self._real`; the Entry widget only ever receives the dots (or
the one briefly revealed character), so nothing readable is left in the widget.
All editing (typing, backspace, delete, paste, replacing a selection) is handled here
instead of trusting the Entry's own text, which keeps the real value exactly in step.
"""
from __future__ import annotations

from typing import Callable, Optional

import customtkinter as ctk

MASK = "•"
MAX_LEN = 64


class PasswordField(ctk.CTkFrame):
    def __init__(self, master, *, height: int = 38, reveal_ms: int = 700,
                 command: Optional[Callable[[], None]] = None, font=None, border_color="#E2E8F0",
                 fg_color="#F8FAFC", eye_fg="#E2E8F0", eye_hover="#CBD5E1", eye_text="#0F172A",
                 text_color=None, **kw):
        super().__init__(master, fg_color="transparent", **kw)
        self.reveal_ms = reveal_ms
        self.command = command
        self._real = ""
        self._reveal_pos: Optional[int] = None
        self._hide_job = None
        self._held = False

        self.grid_columnconfigure(0, weight=1)
        entry_kw = {"text_color": text_color} if text_color else {}
        self.entry = ctk.CTkEntry(self, height=height, font=font, border_color=border_color, fg_color=fg_color,
                                  **entry_kw)
        self.entry.grid(row=0, column=0, sticky="ew")
        self.eye = ctk.CTkButton(self, text="👁", width=height, height=height, fg_color=eye_fg,
                                 hover_color=eye_hover, text_color=eye_text, cursor="hand2",
                                 font=ctk.CTkFont(size=15))
        self.eye.grid(row=0, column=1, padx=(6, 0))

        inner = self._inner = self.entry._entry           # the real tkinter.Entry inside CTkEntry
        inner.bind("<KeyPress>", self._on_key)
        for ev in ("<<Paste>>",):
            inner.bind(ev, self._on_paste)
        for ev in ("<<Copy>>", "<<Cut>>", "<Control-c>", "<Control-x>", "<Control-C>", "<Control-X>"):
            inner.bind(ev, lambda e: "break")
        self.eye.bind("<ButtonPress-1>", lambda e: self._hold(True), add="+")
        self.eye.bind("<ButtonRelease-1>", lambda e: self._hold(False), add="+")
        self.eye.bind("<Leave>", lambda e: self._hold(False), add="+")

    # ------------------------------------------------------------------- public API
    def get(self) -> str:
        return self._real

    def set(self, text: str) -> None:
        self._cancel_hide()
        self._real = (text or "")[:MAX_LEN]
        self._reveal_pos = None
        self._render(len(self._real))

    def clear(self) -> None:
        self.set("")

    def focus_entry(self) -> None:
        self._inner.focus_set()

    # --------------------------------------------------------------------- rendering
    def _display(self) -> str:
        if self._held:
            return self._real
        shown = [MASK] * len(self._real)
        if self._reveal_pos is not None and 0 <= self._reveal_pos < len(self._real):
            shown[self._reveal_pos] = self._real[self._reveal_pos]
        return "".join(shown)

    def _render(self, cursor: Optional[int] = None) -> None:
        inner = self._inner
        if cursor is None:
            cursor = inner.index("insert")
        inner.delete(0, "end")
        inner.insert(0, self._display())
        inner.icursor(min(cursor, len(self._real)))

    # ------------------------------------------------------------------ editing
    def _selection(self):
        inner = self._inner
        if inner.selection_present():
            a, b = inner.index("sel.first"), inner.index("sel.last")
            return min(a, b), max(a, b)
        c = inner.index("insert")
        return c, c

    def _insert(self, text: str, reveal: bool) -> None:
        a, b = self._selection()
        room = MAX_LEN - (len(self._real) - (b - a))
        text = text[:max(room, 0)]
        if not text:
            return
        self._real = self._real[:a] + text + self._real[b:]
        end = a + len(text)
        self._reveal_pos = end - 1 if reveal and len(text) == 1 else None
        self._render(end)
        self._cancel_hide()
        if self._reveal_pos is not None:
            self._hide_job = self.after(self.reveal_ms, self._hide_reveal)

    def _delete(self, backwards: bool) -> None:
        a, b = self._selection()
        if a == b:
            if backwards and a > 0:
                a -= 1
            elif not backwards and b < len(self._real):
                b += 1
            else:
                return
        self._real = self._real[:a] + self._real[b:]
        self._reveal_pos = None
        self._cancel_hide()
        self._render(a)

    def _hide_reveal(self) -> None:
        self._hide_job = None
        self._reveal_pos = None
        self._render()

    def _cancel_hide(self) -> None:
        if self._hide_job is not None:
            try:
                self.after_cancel(self._hide_job)
            except Exception:
                pass
            self._hide_job = None

    def _hold(self, down: bool) -> None:
        if self._held == down:
            return
        self._held = down
        self._render()

    # ------------------------------------------------------------------- events
    def _on_key(self, e):
        ks = e.keysym
        if ks == "BackSpace":
            self._delete(True)
            return "break"
        if ks == "Delete":
            self._delete(False)
            return "break"
        if ks in ("Return", "KP_Enter"):
            if self.command:
                self.command()
            return "break"
        ch = e.char
        if ch and len(ch) == 1 and ord(ch) >= 32 and ord(ch) != 127:
            self._insert(ch, reveal=True)
            return "break"
        return None                      # arrows, Home/End, Tab, Ctrl+A ... keep default behaviour

    def _on_paste(self, _e=None):
        try:
            text = self.clipboard_get()
        except Exception:
            return "break"
        text = "".join(c for c in text if c not in "\r\n\t")
        self._insert(text, reveal=False)
        return "break"
