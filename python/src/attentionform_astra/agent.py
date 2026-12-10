"""Tools for an AI agent: the schemas of the MCP tools, for Anthropic and OpenAI, and a dispatcher that runs a tool call."""
from __future__ import annotations

import json
import os
import threading
from importlib import resources
from typing import TYPE_CHECKING, Any, Dict, List, Optional

from .errors import AstraError

if TYPE_CHECKING:  # pragma: no cover
    from .astra import Astra
    from .document import Document
    from .worker import WorkerClient

_READ = ("open_document", "inspect_document", "search_content", "close_document")
_EDIT = (*_READ, "new_document", "execute_batch", "describe_operation", "validate_document", "save_document")
#: The tool names of each profile; ``full`` is every tool of the MCP server.
PROFILES = {"read": _READ, "edit": _EDIT, "full": None}
#: Parameters that name a file or folder. A relative value is taken from the first root, and the process refuses what is outside the roots.
_PATH_KEYS = ("path", "outPath", "outputDir")


def _all_tools() -> List[Dict[str, Any]]:
    return json.loads(resources.files("attentionform_astra").joinpath("_tools.json").read_text(encoding="utf-8"))


class AgentTools:
    """The tools of one profile (``read``, ``edit`` or ``full``) for a model, and ``call`` to run what the model asks for.

    The schemas are those of the MCP server (``schemas/mcp``), the same that TypeScript serves. ``call`` never raises for a tool error: it returns
    ``{"ok": False, "error": {"code", "message", "remedy"}}``, which a model can read and act on.
    """

    def __init__(self, astra: "Astra", profile: str = "edit") -> None:
        if profile not in PROFILES:
            raise ValueError(f"profile must be one of {', '.join(PROFILES)}")
        self._astra = astra
        self.profile = profile
        allowed = PROFILES[profile]
        tools = _all_tools()
        self.definitions = [t for t in tools if allowed is None or t["name"] in allowed]
        self._names = {t["name"] for t in self.definitions}
        self._sessions: Dict[str, "WorkerClient"] = {}
        self._lock = threading.Lock()

    # -- for the model ---------------------------------------------------------------------------

    def anthropic(self) -> List[Dict[str, Any]]:
        """The tools as the Anthropic Messages API takes them (``name``, ``description``, ``input_schema``)."""
        return [{"name": t["name"], "description": t["description"], "input_schema": t["input_schema"]} for t in self.definitions]

    def openai(self) -> List[Dict[str, Any]]:
        """The tools as the OpenAI API takes them (``type: function``)."""
        return [{"type": "function", "function": {"name": t["name"], "description": t["description"], "parameters": t["input_schema"]}} for t in self.definitions]

    # -- running a call --------------------------------------------------------------------------

    def adopt(self, document: "Document") -> str:
        """Lets the model work on a document that the program opened: returns the ``sessionId`` to tell the model."""
        with self._lock:
            self._sessions[document.session_id] = document._worker
        return document.session_id

    def call(self, name: str, arguments: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        """Runs one tool call. Returns ``{"ok": True, "result": ...}`` or ``{"ok": False, "error": {...}}``."""
        if name not in self._names:
            return {"ok": False, "error": {"code": "E_VALIDATION", "message": f"Unknown tool '{name}' in the {self.profile} profile.", "remedy": f"Use one of: {', '.join(sorted(self._names))}."}}
        args = dict(arguments or {})
        if not isinstance(arguments or {}, dict):
            return {"ok": False, "error": {"code": "E_VALIDATION", "message": "The arguments must be an object."}}
        root = self._astra.roots[0]
        for key in _PATH_KEYS:
            value = args.get(key)
            if isinstance(value, str) and value and not os.path.isabs(value):
                args[key] = os.path.join(root, value)
        try:
            session = args.get("sessionId")
            if isinstance(session, str):
                with self._lock:
                    worker = self._sessions.get(session)
                if worker is None:
                    raise AstraError("E_SESSION", f"Unknown session '{session}'.", "Call open_document or new_document first.")
            else:
                worker = self._astra._next_worker()
            result = worker.call(name, args, timeout=self._astra.timeout)
        except AstraError as err:
            return {"ok": False, "error": {"code": err.code, "message": err.message, **({"remedy": err.remedy} if err.remedy else {}), **({"details": err.details} if err.details is not None else {})}}
        if name in ("open_document", "new_document") and isinstance(result, dict) and "sessionId" in result:
            with self._lock:
                self._sessions[str(result["sessionId"])] = worker
        if name == "close_document" and isinstance(args.get("sessionId"), str):
            with self._lock:
                self._sessions.pop(args["sessionId"], None)
        return {"ok": True, "result": result}

    def call_json(self, name: str, arguments_json: str) -> str:
        """For a model that sends its arguments as text (OpenAI): parses them, runs the call and returns the outcome as JSON text."""
        try:
            arguments = json.loads(arguments_json) if arguments_json else {}
        except ValueError:
            return json.dumps({"ok": False, "error": {"code": "E_VALIDATION", "message": "The arguments are not valid JSON."}})
        return json.dumps(self.call(name, arguments))
