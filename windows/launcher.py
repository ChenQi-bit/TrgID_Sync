"""Windows entry point for the portable distribution."""

import sys
from pathlib import Path

import TrgID_Sync as app

if __name__ == "__main__":
    # PyInstaller places the module in _internal. Keep results next to the EXE.
    if getattr(sys, "frozen", False):
        app.BASE_DIR = Path(sys.executable).resolve().parent
    # Preserve Chinese messages when stdout is redirected to a pipeline or file.
    for stream in (sys.stdout, sys.stderr):
        if stream is not None and not stream.isatty():
            stream.reconfigure(encoding="utf-8")
    sys.exit(app.main([] if sys.stdout is None else None))
