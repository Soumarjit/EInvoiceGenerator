"""Saves the portal user name + password on THIS PC only.

How "only this PC" is enforced
  * The file lives in the user's own %APPDATA% folder - it is never inside the program
    folder, the .exe or the .zip, so sharing the application shares nothing.
  * The content is encrypted with Windows DPAPI (CryptProtectData).  DPAPI keys belong to
    the Windows user account of this PC, so the file cannot be decrypted by another
    Windows user, nor on another PC - even if the file itself is copied there.
  * We additionally mix the PC's MachineGuid and the Windows user name into DPAPI's
    "entropy", so even a roaming-profile / domain account cannot open it on a different
    machine.
  * If the file cannot be decrypted for any reason, the program behaves as if nothing was
    saved (blank fields) - it never shows an error or garbage to a second user.

The password is never written in clear text, never logged, and never put into
settings.json.

Self-test on a Windows PC:   python -m einvoice.secure_store
"""
from __future__ import annotations

import base64
import hashlib
import json
import os
import sys
from typing import Optional, Tuple

FILE_VERSION = 1
_ENTROPY_PREFIX = b"Travelogy-EInvoice|credentials|v1|"


def data_dir() -> str:
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    folder = os.path.join(base, "TravelogyEInvoice")
    os.makedirs(folder, exist_ok=True)
    return folder


# --------------------------------------------------------------------------- backends
class DpapiBackend:
    """Windows Data Protection API via ctypes (no extra packages needed)."""

    name = "Windows DPAPI"

    @staticmethod
    def available() -> bool:
        return sys.platform.startswith("win")

    def machine_id(self) -> bytes:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography",
                             0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY)
        try:
            return str(winreg.QueryValueEx(key, "MachineGuid")[0]).encode("utf-8")
        finally:
            winreg.CloseKey(key)

    def protect(self, data: bytes, entropy: bytes) -> bytes:
        return self._call(True, data, entropy)

    def unprotect(self, blob: bytes, entropy: bytes) -> bytes:
        return self._call(False, blob, entropy)

    @staticmethod
    def _call(encrypt: bool, data: bytes, entropy: bytes) -> bytes:
        import ctypes
        from ctypes import wintypes

        class DATA_BLOB(ctypes.Structure):
            _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

        def make_blob(raw: bytes):
            buf = ctypes.create_string_buffer(raw, len(raw))
            return DATA_BLOB(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char))), buf

        crypt32 = ctypes.WinDLL("crypt32", use_last_error=True)
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.LocalFree.argtypes = [ctypes.c_void_p]
        kernel32.LocalFree.restype = ctypes.c_void_p

        blob_in, keep1 = make_blob(data)
        blob_ent, keep2 = make_blob(entropy)
        blob_out = DATA_BLOB()
        CRYPTPROTECT_UI_FORBIDDEN = 0x1

        if encrypt:
            ok = crypt32.CryptProtectData(ctypes.byref(blob_in), "Travelogy E-Invoice login", ctypes.byref(blob_ent),
                                          None, None, CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(blob_out))
        else:
            ok = crypt32.CryptUnprotectData(ctypes.byref(blob_in), None, ctypes.byref(blob_ent),
                                            None, None, CRYPTPROTECT_UI_FORBIDDEN, ctypes.byref(blob_out))
        if not ok:
            raise OSError(f"DPAPI call failed (error {ctypes.get_last_error()})")
        try:
            return ctypes.string_at(blob_out.pbData, blob_out.cbData)
        finally:
            kernel32.LocalFree(ctypes.cast(blob_out.pbData, ctypes.c_void_p))
            del keep1, keep2


class UnavailableBackend:
    """Used on non-Windows systems: saving is simply not offered."""
    name = "none"

    @staticmethod
    def available() -> bool:
        return False


# ------------------------------------------------------------------------------ store
class CredentialStore:
    def __init__(self, path: Optional[str] = None, backend=None, user_name: Optional[str] = None):
        self.path = path or os.path.join(data_dir(), "credentials.bin")
        self.backend = backend if backend is not None else (
            DpapiBackend() if DpapiBackend.available() else UnavailableBackend())
        self._user_name = user_name

    # -- helpers ---------------------------------------------------------------------
    def available(self) -> bool:
        return bool(getattr(self.backend, "available", lambda: False)())

    def _entropy(self) -> bytes:
        win_user = self._user_name or os.environ.get("USERNAME") or os.environ.get("USER") or ""
        material = _ENTROPY_PREFIX + self.backend.machine_id() + b"|" + win_user.encode("utf-8")
        return hashlib.sha256(material).digest()

    def exists(self) -> bool:
        return os.path.isfile(self.path)

    # -- public API --------------------------------------------------------------------
    def save(self, username: str, password: str) -> None:
        if not self.available():
            raise RuntimeError("Saving the login is only supported on Windows.")
        plain = json.dumps({"u": username, "p": password}, ensure_ascii=False).encode("utf-8")
        blob = self.backend.protect(plain, self._entropy())
        payload = {"v": FILE_VERSION, "blob": base64.b64encode(blob).decode("ascii")}
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(payload, fh)
        os.replace(tmp, self.path)

    def load(self) -> Optional[Tuple[str, str]]:
        """Return (username, password), or None if nothing usable is saved on THIS PC/user."""
        if not (self.available() and self.exists()):
            return None
        try:
            with open(self.path, encoding="utf-8") as fh:
                payload = json.load(fh)
            if payload.get("v") != FILE_VERSION:
                return None
            blob = base64.b64decode(payload["blob"])
            plain = self.backend.unprotect(blob, self._entropy())
            data = json.loads(plain.decode("utf-8"))
            return str(data["u"]), str(data["p"])
        except Exception:
            return None            # other PC / other Windows user / damaged file -> behave as "nothing saved"

    def clear(self) -> None:
        try:
            os.remove(self.path)
        except FileNotFoundError:
            pass


if __name__ == "__main__":                      # quick self-test for a Windows PC
    store = CredentialStore(path=os.path.join(data_dir(), "selftest_credentials.bin"))
    if not store.available():
        print("DPAPI is only available on Windows - nothing to test here.")
        sys.exit(1)
    store.save("demo.user", "P@ss w0rd ✓")
    ok = store.load() == ("demo.user", "P@ss w0rd ✓")
    with open(store.path, "rb") as fh:
        raw = fh.read()
    leaked = b"P@ss" in raw or b"demo.user" in raw
    store.clear()
    print("round-trip OK:", ok, "| plaintext visible in file:", leaked)
    sys.exit(0 if ok and not leaked else 2)
