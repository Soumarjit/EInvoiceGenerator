"""Opens the GST e-Invoice portal in the user's browser, clicks "Login" and fills in the
user name and password typed in this program.

What it does NOT do: it never solves or reads the CAPTCHA and never presses the final
Login button - the person types the captcha and signs in themselves.

How it works
  1. Finds the Windows default browser.  If that is Chrome / Edge / Brave / Vivaldi / Opera
     (all Chromium based) it is used.  Otherwise Edge, Chrome or Brave is used instead,
     because Firefox and others cannot be driven this way.
  2. Starts it in a clean, temporary browser profile with a private DevTools port bound to
     127.0.0.1 and an unpredictable number.  (A normal, already-running browser window
     cannot be controlled; a clean profile also avoids stale cookies/cache, which the
     portal itself recommends clearing.)
  3. Talks to the page over the DevTools protocol: waits for the "Login" link, clicks it,
     waits for the login pop-up, fills user name + password, and puts the cursor in the
     CAPTCHA box.
  4. The credentials go straight from memory to the page.  They are never written to disk
     or logs.  If something goes wrong, a diagnostic file is written that contains only
     element names (no values).
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
from dataclasses import dataclass
from typing import Callable, List, Optional, Sequence

from . import constants as C
from .secure_store import data_dir

StatusFn = Optional[Callable[[str], None]]

CHROMIUM_EXES = {"chrome.exe": "Google Chrome", "msedge.exe": "Microsoft Edge", "brave.exe": "Brave",
                 "vivaldi.exe": "Vivaldi", "opera.exe": "Opera", "chromium.exe": "Chromium",
                 "browser.exe": "Yandex Browser"}


@dataclass
class Browser:
    name: str
    exe: str
    chromium: bool = True


@dataclass
class SignInResult:
    ok: bool
    message: str
    browser: str = ""
    proc: Optional[subprocess.Popen] = None     # kept so tests can close the browser
    port: int = 0


# ------------------------------------------------------------------ finding a browser
def _exe_from_command(cmd: str) -> Optional[str]:
    cmd = cmd.strip()
    if cmd.startswith('"'):
        end = cmd.find('"', 1)
        return cmd[1:end] if end > 0 else None
    low = cmd.lower()
    i = low.find(".exe")
    return cmd[:i + 4] if i > 0 else None


def default_browser() -> Optional[Browser]:
    """The browser Windows opens for https links (None if it cannot be determined)."""
    if not sys.platform.startswith("win"):
        for cand in ("google-chrome", "chromium", "chromium-browser", "microsoft-edge", "brave-browser"):
            path = shutil.which(cand)
            if path:
                return Browser(cand, path, True)
        return None
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice") as k:
            prog_id = winreg.QueryValueEx(k, "ProgId")[0]
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id + r"\shell\open\command") as k:
            cmd = winreg.QueryValueEx(k, "")[0]
        exe = _exe_from_command(cmd)
        if exe and os.path.exists(exe):
            base = os.path.basename(exe).lower()
            return Browser(CHROMIUM_EXES.get(base, os.path.splitext(os.path.basename(exe))[0].title()),
                           exe, base in CHROMIUM_EXES)
    except Exception:
        pass
    return None


def _fallback_chromium() -> Optional[Browser]:
    roots = [os.environ.get(v) for v in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA")]
    rels = [("Microsoft Edge", r"Microsoft\Edge\Application\msedge.exe"),
            ("Google Chrome", r"Google\Chrome\Application\chrome.exe"),
            ("Brave", r"BraveSoftware\Brave-Browser\Application\brave.exe")]
    for name, rel in rels:
        for root in roots:
            if root and os.path.exists(os.path.join(root, rel)):
                return Browser(name, os.path.join(root, rel), True)
    return None


def pick_browser() -> Optional[Browser]:
    b = default_browser()
    if b and b.chromium:
        return b
    return _fallback_chromium()


# ------------------------------------------------------------------------- JavaScript
_JS_TEMPLATE = r"""
(async () => {
  const U = __USER__, P = __PASS__;
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const isVisible = el => {
    if (!el) return false;
    const r = el.getBoundingClientRect(), cs = getComputedStyle(el);
    return r.width > 0 && r.height > 0 && cs.visibility !== 'hidden' && cs.display !== 'none';
  };
  const findPwd = () => [...document.querySelectorAll('input[type=password]')].find(isVisible);
  const textOf = el => (el.innerText || el.value || '').replace(/\s+/g, ' ').trim();
  const describe = () => ({
    url: location.href, title: document.title, ready: document.readyState,
    inputs: [...document.querySelectorAll('input')].map(i => ({type: i.type, id: i.id, name: i.name,
              placeholder: i.placeholder, visible: isVisible(i)})).slice(0, 40),
    clickables: [...document.querySelectorAll('a,button,[role=button],input[type=button],input[type=submit]')]
              .filter(isVisible).map(e => ({tag: e.tagName, id: e.id, text: textOf(e).slice(0, 40)})).slice(0, 60)
  });
  const findLoginTrigger = () => {
    const sel = 'a,button,[role=button],li,span,div,input[type=button],input[type=submit]';
    const hits = [...document.querySelectorAll(sel)].filter(e => isVisible(e) && /^login$/i.test(textOf(e)));
    // keep the innermost matches (an <li> containing the <a> also reads "Login")
    const inner = hits.filter(e => !hits.some(o => o !== e && e.contains(o)));
    return inner[0] || null;
  };

  const deadline = Date.now() + __TIMEOUT__;
  while (document.readyState !== 'complete' && Date.now() < deadline) await sleep(200);

  let pwd = findPwd(), clicked = false;
  if (!pwd) {
    let trigger = null;
    while (!trigger && Date.now() < deadline) { trigger = findLoginTrigger(); if (!trigger) await sleep(300); }
    if (!trigger) return {ok: false, step: 'no-login-button', info: describe()};
    trigger.scrollIntoView({block: 'center'});
    trigger.click(); clicked = true;
    while (!(pwd = findPwd()) && Date.now() < deadline) await sleep(250);
  }
  if (!pwd) return {ok: false, step: 'no-login-form', info: describe()};
  await sleep(300);                                   // let the pop-up finish animating

  const box = pwd.closest('.modal-content, .modal, [role=dialog], form') || document;
  const skip = ['hidden', 'checkbox', 'radio', 'button', 'submit', 'image', 'file', 'reset'];
  const inputs = [...box.querySelectorAll('input')].filter(i => isVisible(i) && !skip.includes((i.type || 'text').toLowerCase()));
  const idx = inputs.indexOf(pwd);
  const textTypes = ['text', 'email', 'tel', 'number', ''];
  const user = inputs.slice(0, Math.max(idx, 0)).reverse().find(i => textTypes.includes(i.type))
            || inputs.find(i => i !== pwd && textTypes.includes(i.type));
  const after = inputs.slice(idx + 1);
  const captcha = after.find(i => /captcha/i.test([i.id, i.name, i.placeholder, i.className].join(' ')))
               || after.find(i => textTypes.includes(i.type));
  if (!user) return {ok: false, step: 'no-username-field', info: describe()};

  const setVal = (el, v) => {
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    el.focus(); setter.call(el, v);
    for (const t of ['input', 'change', 'keyup']) el.dispatchEvent(new Event(t, {bubbles: true}));
  };
  setVal(user, U); setVal(pwd, P);
  if (captcha) captcha.focus();
  return {ok: true, clicked, userFilled: user.value === U, passwordFilled: pwd.value === P, captchaFocused: !!captcha};
})()
"""


def build_script(username: str, password: str, timeout_ms: int = 30000) -> str:
    return (_JS_TEMPLATE.replace("__USER__", json.dumps(username))
            .replace("__PASS__", json.dumps(password))
            .replace("__TIMEOUT__", str(int(timeout_ms))))


# --------------------------------------------------------------------- DevTools client
def _cleanup_old_profiles(base: str) -> None:
    cutoff = time.time() - 3 * 3600
    try:
        for name in os.listdir(base):
            p = os.path.join(base, name)
            if os.path.isdir(p) and os.path.getmtime(p) < cutoff:
                shutil.rmtree(p, ignore_errors=True)
    except OSError:
        pass


def _wait_for_devtools_port(profile_dir: str, proc: subprocess.Popen, timeout: float) -> int:
    path = os.path.join(profile_dir, "DevToolsActivePort")
    end = time.time() + timeout
    while time.time() < end:
        if os.path.exists(path):
            try:
                with open(path, encoding="utf-8") as fh:
                    port = int(fh.readline().strip())
                if port > 0:
                    return port
            except (ValueError, OSError):
                pass
        if proc.poll() is not None:
            break
        time.sleep(0.15)
    raise RuntimeError("The browser did not start in automatic mode.")


def _page_ws_url(port: int, timeout: float) -> str:
    end = time.time() + timeout
    last = None
    while time.time() < end:
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=3) as r:
                targets = json.loads(r.read().decode("utf-8"))
            pages = [t for t in targets if t.get("type") == "page" and t.get("webSocketDebuggerUrl")]
            if pages:
                gst = [t for t in pages if "gst.gov.in" in t.get("url", "")]
                return (gst or pages)[0]["webSocketDebuggerUrl"]
        except Exception as exc:                       # browser still starting
            last = exc
        time.sleep(0.2)
    raise RuntimeError(f"Could not find the portal tab ({last}).")


class _Cdp:
    def __init__(self, ws_url: str):
        try:
            import websocket
        except ImportError as exc:
            raise RuntimeError("The 'websocket-client' package is missing (pip install websocket-client).") from exc
        self._ws = websocket.create_connection(ws_url, timeout=120, suppress_origin=True)
        self._id = 0

    def call(self, method: str, params: Optional[dict] = None):
        self._id += 1
        mid = self._id
        self._ws.send(json.dumps({"id": mid, "method": method, "params": params or {}}))
        while True:
            msg = json.loads(self._ws.recv())
            if msg.get("id") == mid:
                if "error" in msg:
                    raise RuntimeError(msg["error"].get("message", "DevTools error"))
                return msg.get("result", {})

    def close(self):
        try:
            self._ws.close()
        except Exception:
            pass


def _write_debug(info: dict, step: str) -> str:
    path = os.path.join(data_dir(), "login_debug.txt")
    try:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(f"step: {step}\n")
            json.dump(info, fh, indent=2, ensure_ascii=False)
    except OSError:
        pass
    return path


_FAIL_TEXT = {
    "no-login-button": "The page opened but I could not find the “Login” link.",
    "no-login-form": "I clicked “Login” but the sign-in pop-up did not appear.",
    "no-username-field": "The sign-in pop-up appeared but I could not find the user-name box.",
}


def sign_in(username: str, password: str, *, url: str = C.PORTAL_URL, status: StatusFn = None,
            browser: Optional[Browser] = None, extra_args: Sequence[str] = (),
            timeout: float = 45.0) -> SignInResult:
    say = status or (lambda _m: None)
    browser = browser or pick_browser()
    if browser is None:
        return SignInResult(False, "No Chrome, Edge or Brave browser was found on this PC, so the automatic "
                                   "sign-in is not possible. Open the portal with the button at the top "
                                   "and type the details by hand.")
    base = os.path.join(data_dir(), "browser_sessions")
    os.makedirs(base, exist_ok=True)
    _cleanup_old_profiles(base)
    profile = tempfile.mkdtemp(prefix="s_", dir=base)
    try:                                   # no "save this password?" pop-ups in the temporary profile
        os.makedirs(os.path.join(profile, "Default"), exist_ok=True)
        with open(os.path.join(profile, "Default", "Preferences"), "w", encoding="utf-8") as fh:
            json.dump({"credentials_enable_service": False,
                       "profile": {"password_manager_enabled": False}}, fh)
    except OSError:
        pass

    say(f"Opening {browser.name}…")
    args = [browser.exe, "--remote-debugging-port=0", f"--user-data-dir={profile}", "--no-first-run",
            "--no-default-browser-check", "--disable-sync", "--disable-features=PasswordLeakDetection,Translate",
            *extra_args, url]
    try:
        proc = subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except OSError as exc:
        return SignInResult(False, f"Could not start {browser.name}: {exc}", browser.name)

    cdp = None
    try:
        port = _wait_for_devtools_port(profile, proc, 25)
        say("Waiting for the e-Invoice portal page…")
        ws_url = _page_ws_url(port, 25)
        cdp = _Cdp(ws_url)
        try:
            cdp.call("Page.bringToFront")
        except Exception:
            pass
        say("Clicking “Login” and filling your details…")
        script = build_script(username, password, int((timeout - 5) * 1000))
        result = None
        for _attempt in range(3):          # the portal may reload once while we are working
            try:
                out = cdp.call("Runtime.evaluate", {"expression": script, "awaitPromise": True,
                                                    "returnByValue": True, "timeout": int(timeout * 1000)})
                if "exceptionDetails" in out:
                    raise RuntimeError(out["exceptionDetails"].get("text", "script error"))
                result = out["result"].get("value")
                break
            except RuntimeError as exc:
                if "context" in str(exc).lower() or "navigat" in str(exc).lower():
                    time.sleep(1.5)
                    continue
                raise
        if not result:
            raise RuntimeError("The page kept reloading.")
        if not result.get("ok"):
            step = result.get("step", "unknown")
            path = _write_debug(result.get("info", {}), step)
            return SignInResult(False, f"{_FAIL_TEXT.get(step, 'Auto-fill failed.')} The portal is open - please "
                                       f"click Login and type your details by hand. (Technical note saved to {path})",
                                browser.name, proc, port)
        if not (result.get("userFilled") and result.get("passwordFilled")):
            return SignInResult(False, "The details could not be typed into the form. The portal is open - "
                                       "please type them by hand.", browser.name, proc, port)
        return SignInResult(True, "Done - the user name and password are filled in. Type the CAPTCHA shown on the "
                                  "portal and press Login.", browser.name, proc, port)
    except Exception as exc:
        return SignInResult(False, f"Automatic sign-in stopped: {exc}. If the portal opened, please sign in by hand.",
                            browser.name, proc)
    finally:
        if cdp:
            cdp.close()
