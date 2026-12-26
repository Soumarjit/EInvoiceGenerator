"""Locating bundled files (works from source and inside the PyInstaller .exe)."""
import os
import sys


def resource_path(*parts: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
    return os.path.normpath(os.path.join(base, *parts))
