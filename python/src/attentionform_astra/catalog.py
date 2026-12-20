"""What ships with ASTra, to look at before using it: the templates and the style guides."""
from __future__ import annotations

import json
import os
import subprocess
from typing import Any, Dict, List, Optional, Sequence

from ._binary import bundled_validator_env, find_command
from .errors import AstraError, ValidationError

__all__ = ["list_templates", "template_recipe", "list_style_guides", "describe_style_guide"]


def _ask(arguments: List[str], command: Optional[Sequence[str]], timeout: float) -> Dict[str, Any]:
    argv = [*find_command(command), "--json", *arguments]
    try:
        done = subprocess.run(argv, capture_output=True, encoding="utf-8", timeout=timeout, check=False, env=bundled_validator_env(argv[0], dict(os.environ)))
    except (OSError, subprocess.TimeoutExpired) as err:
        raise AstraError("E_IO", f"Cannot run {argv[0]}: {err}", "Check that the astra program exists and can run.") from err
    try:
        answer = json.loads(done.stdout)
    except ValueError:
        raise AstraError("E_IO", done.stderr.strip() or f"{argv[0]} gave no answer", "Check that the astra program exists and can run.") from None
    if answer.get("ok") is not True:
        raise ValidationError(str(answer.get("code") or "E_VALIDATION"), str(answer.get("error") or "astra could not answer"), answer.get("remedy"))
    return answer


def list_templates(command: Optional[Sequence[str]] = None, timeout: float = 60.0) -> List[Dict[str, Any]]:
    """The built-in templates: ``[{"name": "report", "summary": "...", "fields": ["title", ...], "passages": 6}]``. A name goes to ``template``."""
    return _ask(["template", "list"], command, timeout)["templates"]


def template_recipe(
    name: str,
    *,
    style_guide: Optional[str] = None,
    page_size: Optional[str] = None,
    landscape: bool = False,
    margins: Optional[str] = None,
    command: Optional[Sequence[str]] = None,
    timeout: float = 60.0,
) -> List[Dict[str, Any]]:
    """The operations that draw a built-in template on a blank document of the page, as ``Document.batch`` takes them.

    They depend on the page and the guide, so give the ones you will create the document with. Raises ``ValidationError`` for a template without a recipe.
    """
    arguments = ["template", "recipe", name]
    if style_guide is not None:
        arguments += ["--style-guide", style_guide]
    if page_size is not None:
        arguments += ["--page-size", page_size]
    if landscape:
        arguments.append("--landscape")
    if margins is not None:
        arguments += ["--margins", margins]
    return _ask(arguments, command, timeout)["operations"]


def list_style_guides(command: Optional[Sequence[str]] = None, timeout: float = 60.0) -> List[Dict[str, str]]:
    """The bundled style guides: ``[{"name": "corporate", "summary": "..."}]``. A name goes to ``style_guide``."""
    return _ask(["guide", "list"], command, timeout)["guides"]


def describe_style_guide(guide: str, command: Optional[Sequence[str]] = None, timeout: float = 60.0) -> Dict[str, Any]:
    """What a style guide (a bundled name or a ``.md`` path) sets: ``settings`` holds every key with what it changes (``does``) and its ``value``."""
    return _ask(["guide", "show", guide], command, timeout)["guide"]
