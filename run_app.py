"""Double-click entry point (this is also what gets packaged into the .exe)."""
import sys
import traceback


def _crash_log(exc_text: str) -> None:
    import os
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    folder = os.path.join(base, "TravelogyEInvoice")
    os.makedirs(folder, exist_ok=True)
    with open(os.path.join(folder, "crash.log"), "a", encoding="utf-8") as fh:
        fh.write(exc_text + "\n")


if __name__ == "__main__":
    try:
        from einvoice.gui import main
        main()
    except Exception:                      # pragma: no cover - last-resort safety net
        text = traceback.format_exc()
        _crash_log(text)
        try:
            import tkinter
            from tkinter import messagebox
            root = tkinter.Tk(); root.withdraw()
            messagebox.showerror("E-Invoice Generator",
                                 "The program hit an unexpected problem.\n\nDetails were saved to\n"
                                 "%APPDATA%\\TravelogyEInvoice\\crash.log\n\n" + text[-600:])
        except Exception:
            pass
        sys.exit(1)
