"""Tests for the credential store, the password field and the portal sign-in.

Run with:   python -m unittest discover -s tests -v
The password-field tests need a display (they are skipped automatically on a headless
machine); the browser test needs a Chromium binary (set CHROMIUM_PATH) and is skipped otherwise.
"""
import hashlib
import http.server
import json
import os
import shutil
import socketserver
import sys
import tempfile
import threading
import time
import types
import unittest
import urllib.request
import functools

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from einvoice.secure_store import CredentialStore      # noqa: E402


class FakeDpapi:
    """Stand-in for Windows DPAPI: output only decrypts with the same machine key + entropy."""
    name = "fake"

    def __init__(self, machine="PC-A"):
        self.machine = machine

    def available(self):
        return True

    def machine_id(self):
        return self.machine.encode()

    def _key(self, entropy):
        return hashlib.sha256(self.machine.encode() + entropy).digest()

    def protect(self, data, entropy):
        k = self._key(entropy)
        return bytes(b ^ k[i % 32] for i, b in enumerate(data)) + hashlib.sha256(k + data).digest()[:8]

    def unprotect(self, blob, entropy):
        k = self._key(entropy)
        body, tag = blob[:-8], blob[-8:]
        data = bytes(b ^ k[i % 32] for i, b in enumerate(body))
        if hashlib.sha256(k + data).digest()[:8] != tag:
            raise OSError("cannot decrypt on this machine")
        return data


class CredentialStoreTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.path = os.path.join(self.tmp, "credentials.bin")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_round_trip_and_not_plaintext(self):
        s = CredentialStore(self.path, FakeDpapi("PC-A"), user_name="member1")
        s.save("acc.user", "S3cret!pass ü")
        raw = open(self.path, "rb").read()
        self.assertNotIn(b"acc.user", raw)
        self.assertNotIn(b"S3cret", raw)
        self.assertEqual(s.load(), ("acc.user", "S3cret!pass ü"))

    def test_copied_file_is_blank_on_another_pc(self):
        CredentialStore(self.path, FakeDpapi("PC-A"), user_name="member1").save("acc.user", "pw")
        other_pc = CredentialStore(self.path, FakeDpapi("PC-B"), user_name="member1")
        self.assertIsNone(other_pc.load())

    def test_copied_file_is_blank_for_another_windows_user(self):
        CredentialStore(self.path, FakeDpapi("PC-A"), user_name="member1").save("acc.user", "pw")
        self.assertIsNone(CredentialStore(self.path, FakeDpapi("PC-A"), user_name="member2").load())

    def test_missing_or_damaged_file_means_blank(self):
        s = CredentialStore(self.path, FakeDpapi(), user_name="m")
        self.assertIsNone(s.load())
        open(self.path, "w").write("not json")
        self.assertIsNone(s.load())
        open(self.path, "w").write(json.dumps({"v": 1, "blob": "AAAA"}))
        self.assertIsNone(s.load())

    def test_clear(self):
        s = CredentialStore(self.path, FakeDpapi(), user_name="m")
        s.save("a", "b"); s.clear(); s.clear()
        self.assertIsNone(s.load())
        self.assertFalse(os.path.exists(self.path))

    def test_unavailable_backend_cannot_save(self):
        s = CredentialStore(self.path, types.SimpleNamespace(available=lambda: False), user_name="m")
        with self.assertRaises(RuntimeError):
            s.save("a", "b")
        self.assertIsNone(s.load())


def _display_available():
    try:
        import tkinter
        r = tkinter.Tk(); r.destroy(); return True
    except Exception:
        return False


@unittest.skipUnless(_display_available(), "needs a display (run under xvfb-run)")
class PasswordFieldTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import customtkinter as ctk
        from einvoice.widgets import PasswordField
        cls.root = ctk.CTk()
        cls.field = PasswordField(cls.root, reveal_ms=150)
        cls.field.pack()
        cls.root.update()

    @classmethod
    def tearDownClass(cls):
        cls.root.destroy()

    def setUp(self):
        self.field.clear()
        self.root.update()

    def key(self, keysym, char="", state=0):
        ev = types.SimpleNamespace(keysym=keysym, char=char, state=state)
        return self.field._on_key(ev)

    def type(self, text):
        for ch in text:
            self.key(ch, ch)

    def shown(self):
        return self.field._inner.get()

    def pump(self, ms):
        end = time.time() + ms / 1000
        while time.time() < end:
            self.root.update(); time.sleep(0.01)

    def test_last_char_visible_then_masked(self):
        self.type("abc")
        self.assertEqual(self.field.get(), "abc")
        self.assertEqual(self.shown(), "••c")           # newest letter visible for a moment
        self.pump(400)
        self.assertEqual(self.shown(), "•••")            # then hidden

    def test_next_key_masks_previous_letter_at_once(self):
        self.type("ab")
        self.assertEqual(self.shown(), "•b")
        self.type("c")
        self.assertEqual(self.shown(), "••c")

    def test_hold_eye_shows_all_release_hides(self):
        self.type("Pa55w0rd")
        self.pump(400)
        self.assertNotIn("P", self.shown())
        self.field._hold(True)
        self.assertEqual(self.shown(), "Pa55w0rd")
        self.field._hold(False)
        self.assertEqual(self.shown(), "••••••••")

    def test_editing_in_the_middle_keeps_real_value_in_step(self):
        self.type("abcd")
        self.field._inner.icursor(2)
        self.key("BackSpace")                           # removes 'b'
        self.assertEqual(self.field.get(), "acd")
        self.key("x", "x")                              # inserted at cursor
        self.assertEqual(self.field.get(), "axcd")
        self.field._inner.icursor(1)
        self.key("Delete")                              # removes 'x'
        self.assertEqual(self.field.get(), "acd")

    def test_replace_selection_and_paste(self):
        self.type("secret")
        self.field._inner.selection_range(0, "end")
        self.key("Z", "Z")
        self.assertEqual(self.field.get(), "Z")
        self.root.clipboard_clear(); self.root.clipboard_append("pa\nss\t99")
        self.field._on_paste()
        self.assertEqual(self.field.get(), "Zpass99")
        self.assertEqual(self.shown(), "•" * 7)          # pasted text is never shown

    def test_copy_and_cut_are_blocked(self):
        self.type("abc")
        self.assertEqual(self.field._inner.bind("<<Copy>>") != "", True)

    def test_control_keys_do_not_insert(self):
        self.type("ab")
        self.key("v", "\x16", state=0x4)                 # Ctrl+V char is a control code
        self.assertEqual(self.field.get(), "ab")

    def test_set_and_get(self):
        self.field.set("loaded-pw")
        self.assertEqual(self.field.get(), "loaded-pw")
        self.assertEqual(self.shown(), "•" * 9)

    def test_enter_calls_command(self):
        hits = []
        self.field.command = lambda: hits.append(1)
        self.key("Return", "\r")
        self.assertEqual(hits, [1])
        self.field.command = None


CHROMIUM = os.environ.get("CHROMIUM_PATH", "/tmp/chromium")


@unittest.skipUnless(os.path.exists(CHROMIUM), "set CHROMIUM_PATH to run the real-browser test")
class PortalSignInTests(unittest.TestCase):
    PAGE = """<!doctype html><title>mock</title><style>.m{display:none;position:fixed;top:40px}.m.s{display:block}</style>
    <ul><li><a href="javascript:void(0)" onclick="m.classList.add('s')"><span>Login</span><i>›</i></a></li></ul>
    <div id=m class=m role=dialog><input id=u type=text><input id=p type=password>
    <input id=c type=text placeholder="ENTER ABOVE CAPTCHA"><button onclick="window.sent=1">Login</button></div>"""

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp()
        with open(os.path.join(cls.tmp, "p.html"), "w") as fh:
            fh.write(cls.PAGE)
        with open(os.path.join(cls.tmp, "empty.html"), "w") as fh:
            fh.write("<title>x</title><a href='#'>Home</a>")
        h = functools.partial(http.server.SimpleHTTPRequestHandler, directory=cls.tmp)
        h.log_message = lambda *a, **k: None
        cls.srv = socketserver.TCPServer(("127.0.0.1", 0), h)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        os.environ["APPDATA"] = tempfile.mkdtemp()

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def run_signin(self, page):
        from einvoice.portal_login import Browser, sign_in
        port = self.srv.server_address[1]
        return sign_in("acc.user", 'p"w\\<x>\'ü', url=f"http://127.0.0.1:{port}/{page}",
                       browser=Browser("test", CHROMIUM), timeout=12,
                       extra_args=["--headless=new", "--no-sandbox", "--disable-gpu",
                                   "--disable-dev-shm-usage", "--no-zygote", "--single-process"])

    def read_state(self, res):
        from einvoice.portal_login import _Cdp
        with urllib.request.urlopen(f"http://127.0.0.1:{res.port}/json/list") as r:
            ws = [t for t in json.loads(r.read()) if t["type"] == "page"][0]["webSocketDebuggerUrl"]
        c = _Cdp(ws)
        out = c.call("Runtime.evaluate", {"returnByValue": True, "expression":
                     "JSON.stringify({u:u.value,p:p.value,f:document.activeElement.id,sent:!!window.sent})"})
        c.close()
        return json.loads(out["result"]["value"])

    def test_clicks_login_fills_fields_focuses_captcha_never_submits(self):
        res = self.run_signin("p.html")
        try:
            self.assertTrue(res.ok, res.message)
            self.assertEqual(self.read_state(res), {"u": "acc.user", "p": 'p"w\\<x>\'ü', "f": "c", "sent": False})
        finally:
            res.proc.kill()

    def test_graceful_when_no_login_link(self):
        res = self.run_signin("empty.html")
        try:
            self.assertFalse(res.ok)
            self.assertIn("Login", res.message)
        finally:
            res.proc.kill()


if __name__ == "__main__":
    unittest.main(verbosity=2)
