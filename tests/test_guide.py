"""The bundled sample sheet and the on-screen guide must stay correct."""
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from einvoice.engine import generate                         # noqa: E402
from einvoice.guide import COLUMN_GUIDE, NOTES, SHORT_NOTE   # noqa: E402
from einvoice.guide_window import SAMPLE_FILE, read_sample   # noqa: E402
from einvoice.masters import SUPPLY_TYPES                    # noqa: E402
from einvoice.reader import REQUIRED_FIELDS, norm            # noqa: E402


class SampleSheetTests(unittest.TestCase):
    def test_sample_exists_and_generates_cleanly(self):
        self.assertTrue(os.path.exists(SAMPLE_FILE))
        res = generate(SAMPLE_FILE, tempfile.mkdtemp(), base_name="s")
        self.assertTrue(res.ok, res.fatal_error)
        self.assertEqual((res.errors, res.warnings), (0, 0))
        self.assertGreaterEqual(res.invoices_written, 5)

    def test_column_guide_matches_sample_headings_exactly(self):
        headings, rows = read_sample()
        self.assertEqual([h for h, *_ in COLUMN_GUIDE], headings)
        self.assertTrue(rows)

    def test_every_required_heading_is_in_the_sample(self):
        headings, _ = read_sample()
        have = {norm(h) for h in headings}
        for label in REQUIRED_FIELDS.values():
            self.assertIn(norm(label), have, label)

    def test_notes_mention_all_supply_types_and_doc_types(self):
        text = SHORT_NOTE + " ".join(b for _t, bs in NOTES for b in bs)
        for t in SUPPLY_TYPES:
            self.assertIn(t, text)
        self.assertIn("Tax Invoice", text)
        self.assertIn("Credit Note", text)


def _display():
    try:
        import tkinter
        r = tkinter.Tk(); r.destroy(); return True
    except Exception:
        return False


@unittest.skipUnless(_display(), "needs a display (run under xvfb-run)")
class GuideWindowTests(unittest.TestCase):
    def test_window_builds_all_tabs(self):
        import customtkinter as ctk
        from einvoice.guide_window import GuideWindow
        root = ctk.CTk()
        try:
            win = GuideWindow(root)
            root.update()
            tabs = win.winfo_children()[0]
            for name in ("How to use", "Sample sheet", "Column guide", "Important notes"):
                tabs.set(name); root.update()
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main(verbosity=2)
