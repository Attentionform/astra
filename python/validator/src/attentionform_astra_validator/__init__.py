"""The Word file validator program that ``attentionform-astra`` uses."""
from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Optional

__all__ = ["binary_path"]


def binary_path() -> Optional[Path]:
    """The validator program inside this package, or ``None`` when the package holds none."""
    path = Path(__file__).resolve().parent / "_bin" / ("ooxml-validator.exe" if sys.platform == "win32" else "ooxml-validator")
    if not path.is_file():
        return None
    if sys.platform != "win32" and not os.access(path, os.X_OK):
        try:  # an installer that dropped the executable bit
            path.chmod(path.stat().st_mode | 0o111)
        except OSError:
            pass
    return path
