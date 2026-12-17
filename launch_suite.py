# -*- coding: utf-8 -*-
"""Lanzador silencioso para Master Budget Suite Pro."""

from pathlib import Path
import os
import subprocess
import sys

BASE_DIR = Path(__file__).resolve().parent
MAIN = BASE_DIR / "main.py"
VENV_PYW = BASE_DIR / ".venv" / "Scripts" / "pythonw.exe"
VENV_PY = BASE_DIR / ".venv" / "Scripts" / "python.exe"


def main() -> None:
    exe = str(VENV_PYW if VENV_PYW.is_file() else (VENV_PY if VENV_PY.is_file() else sys.executable))
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    subprocess.Popen([exe, str(MAIN)], cwd=str(BASE_DIR), creationflags=flags)


if __name__ == "__main__":
    main()
