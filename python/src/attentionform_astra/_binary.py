"""Finds the ASTra program: the one inside a platform wheel, one named by the environment, or `astra` on PATH."""
from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path
from typing import Dict, List, Optional, Sequence

from .errors import WorkerStartError


def bundled_binary() -> Optional[Path]:
    """The program that a platform wheel carries, or ``None`` for a wheel without one."""
    name = "astra.exe" if sys.platform == "win32" else "astra"
    path = Path(__file__).resolve().parent / "_bin" / name
    if not path.is_file():
        return None
    if sys.platform != "win32" and not os.access(path, os.X_OK):
        try:  # an installer that dropped the executable bit
            path.chmod(path.stat().st_mode | 0o111)
        except OSError:
            pass
    return path


def bundled_validator_env(command: str, env: Dict[str, str]) -> Dict[str, str]:
    """``env`` for starting ``command``: with ``OOXML_VALIDATOR_CLI`` naming the installed validator when ``command`` is the program in the wheel.

    The program in the wheel has no validator beside it (it is a package of its own). Another program brings its own, and a variable that
    is already set stays.
    """
    program = bundled_binary()
    if program is None or env.get("OOXML_VALIDATOR_CLI"):
        return env
    try:
        # A bare name (ASTRA_BIN=astra) is the program that PATH gives for it.
        if not os.path.samefile(shutil.which(command) or command, program):
            return env
        from attentionform_astra_validator import binary_path
    except (OSError, ImportError):
        return env
    validator = binary_path()
    return env if validator is None else {**env, "OOXML_VALIDATOR_CLI": str(validator)}


def find_command(command: Optional[Sequence[str]] = None) -> List[str]:
    """The command that starts the program (without the worker option).

    Order: the ``command`` given, the environment variable ``ASTRA_BIN`` (a path), the program in the wheel, then ``astra`` on PATH.
    """
    if command:
        return [str(c) for c in command]
    env = os.environ.get("ASTRA_BIN", "").strip()
    if env:
        if not Path(env).exists() and shutil.which(env) is None:
            raise WorkerStartError("E_NOT_FOUND", f"ASTRA_BIN names '{env}', which does not exist.", "Set ASTRA_BIN to the astra program, or unset it.")
        return [env]
    bundled = bundled_binary()
    if bundled is not None:
        return [str(bundled)]
    found = shutil.which("astra")
    if found:
        return [found]
    raise WorkerStartError(
        "E_NOT_FOUND",
        "The astra program was not found: this install has none inside it, ASTRA_BIN is not set and there is no `astra` on PATH.",
        "Install a platform wheel of attentionform-astra (pip install attentionform-astra), or set ASTRA_BIN to the astra program.",
    )
