"""Start the desktop app with Python 3.10+ and Tk."""
from __future__ import annotations

import sys
from pathlib import Path


def configure_imports():
    """Find sibling modules in isolated mode and prefer the bundled Excel libraries."""
    here = Path(__file__).resolve().parent
    libraries = here / "support" / "excel_libs.zip"
    for path in (here, libraries):
        if path.exists() and str(path) not in sys.path:
            sys.path.insert(0, str(path))


def main():
    configure_imports()
    import tkinter as tk

    from interface import App

    if sys.platform == "win32":
        import ctypes
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except (AttributeError, OSError):
            pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
