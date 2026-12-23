"""Tools for an AI agent: the schemas of the MCP tools, for Anthropic and OpenAI, and a dispatcher that runs a tool call."""
from __future__ import annotations

import json
import os
import re
import threading
from importlib import resources
from typing import TYPE_CHECKING, Any, Dict, List, Optional, Tuple

from .errors import AstraError, SessionError

if TYPE_CHECKING:  # pragma: no cover
    from .astra import Astra
    from .document import Document
    from .worker import WorkerClient

_READ = ("open_document", "inspect_document", "search_content", "close_document")
_EDIT = (*_READ, "new_document", "execute_batch", "describe_operation", "validate_document", "save_document")
#: The tool names of each profile. ``read`` and ``edit`` are the same lists as the TypeScript ``AgentToolkit`` (``tests/parity/agent-tools.json`` checks both);
#: ``full`` is every tool of the MCP server, as in the TypeScript toolkit (see docs/python-sdk.md).
PROFILES = {"read": _READ, "edit": _EDIT, "full": None}
#: The actions of ``execute_batch`` that the ``edit`` profile allows, as in the TypeScript toolkit; ``full`` allows every action.
EDIT_ACTIONS = ("insert", "replace", "delete", "style")
#: Parameters that name a file or folder. A relative value is taken from the first root that holds it (else the first root), and a value outside the
#: roots is refused here: the private scratch folder of ``Astra`` is not the agent's.
_PATH_KEYS = ("path", "outPath", "outputDir", "allowedDir")
#: ``template`` and ``styleGuide`` are a built-in name or a file; only a file is a path (as the program itself tells them apart).
_TEMPLATE_FILE = re.compile(r"\.(docx|dotx|docm|dotm|md|markdown)$|[\\/]", re.IGNORECASE)
_GUIDE_FILE = re.compile(r"\.md$|[\\/]", re.IGNORECASE)


def _path_keys(args: Dict[str, Any]) -> List[str]:
    keys = list(_PATH_KEYS)
    for key, is_file in (("template", _TEMPLATE_FILE), ("styleGuide", _GUIDE_FILE)):
        value = args.get(key)
        if isinstance(value, str) and is_file.search(value.strip()):
            keys.append(key)
    return keys


def _outside() -> Dict[str, Any]:
    return {"ok": False, "error": {"code": "E_SANDBOX", "message": "The path is outside the allowed folders.", "remedy": "Use a path relative to the allowed folders, such as report.docx."}}

_STOP = r"[^\s\"'`()\[\]]"
#: Absolute host paths, as the TypeScript ``redactHostPaths`` finds them (POSIX homes, temp and system folders, macOS, Windows drives and shares).
_HOST_PATHS = [
    re.compile(r"/private/" + _STOP + "*"),
    re.compile(r"/home/" + _STOP + "*"),
    re.compile(r"/tmp/" + _STOP + "*"),
    re.compile(r"/var/" + _STOP + "*"),
    re.compile(r"/Users/" + _STOP + "*"),
    re.compile(r"/(?:root|etc|opt|usr|srv|mnt|media|data|workspace|app)(?=[/\s\"'`()\[\]]|$)(?:/" + _STOP + "*)?"),
    re.compile(r"[A-Za-z]:\\" + _STOP + "*"),
    re.compile(r"\\\\" + _STOP + "+"),
]


def _redact_host_paths(text: str) -> str:
    for pattern in _HOST_PATHS:
        text = pattern.sub("[redacted-path]", text)
    return text


def _inside(path: str, root: str) -> bool:
    path, root = os.path.normcase(path), os.path.normcase(root)
    return path == root or path.startswith(root.rstrip(os.sep) + os.sep)


#: Tools that read or write a file of the host: not offered when the ``Astra`` has no roots.
_PATH_TOOLS = ("open_document", "save_document", "import_document", "export_original_document")


#: What a tool says about itself when there are no folders: it names no path, and PDF (which is written to a file) is not offered.
_NO_PATH_DESCRIPTIONS = {
    "new_document": "Create a new document from a template (blank, report, memo and others) with an optional page {size, orientation, margins}. It is kept in memory. Returns a sessionId. Add content with compose_document.",
    "export_document": "Return the document as Markdown or HTML text in content. view original shows the text without the tracked changes.",
}


_NO_PATH_DESCRIPTIONS_MORE = {
    "visual_inspect": "See the layout of the document: a 2D telemetry (ASCII wireframe, page breakdown, margins, defects). It shows the live state, including unsaved edits. Returns {ok:true,sessionId,revision,dirty,telemetry}. Page images are files, so they are not offered here.",
}

#: Fields that name a folder or write a file, for the tools that otherwise stay: dropped from what the model sees when there are no folders.
_NO_PATH_FIELDS_BY_TOOL = {
    "visual_inspect": ("outputDir", "withVisual", "pages", "format", "jpegQuality", "dpi", "renderer", "pdfToImage", "allowNetworkReferences", "showMarkup"),
    "compose_document": ("allowedDir",),
    "execute_batch": ("allowedDir",),
}


def _without_paths(tool: Dict[str, Any]) -> Dict[str, Any]:
    """The tool as a model sees it when the ``Astra`` has no folders: no ``outPath``, no PDF, no folder fields."""
    schema = tool.get("input_schema")
    if not isinstance(schema, dict) or (tool["name"] not in _NO_PATH_DESCRIPTIONS and tool["name"] not in _NO_PATH_FIELDS_BY_TOOL):
        return tool
    if tool["name"] in _NO_PATH_FIELDS_BY_TOOL:
        dropped = _NO_PATH_FIELDS_BY_TOOL[tool["name"]]
        description = _NO_PATH_DESCRIPTIONS_MORE.get(tool["name"], tool["description"])
        if tool["name"] == "compose_document":
            # An image of a Markdown document comes from a file in a folder, and there is none: only a data URL works.
            description = re.sub(r"read from allowedDir \([^)]*\)", "(a data URL; a file path or a remote URL fails)", description, count=1)
        props = {k: v for k, v in schema.get("properties", {}).items() if k not in dropped}
        required = [k for k in schema.get("required", []) if k in props]
        return {**tool, "description": description, "input_schema": {**schema, "properties": props, "required": required}}
    props = {k: v for k, v in schema.get("properties", {}).items() if k not in ("outPath", "imageMode", "assetPrefix", "tagged_pdf", "tagged", "strict", "renderer", "allowNetworkReferences", "showMarkup", "requireVerifiedToc", "force")}
    if tool["name"] == "export_document":
        props["format"] = {"type": "string", "enum": ["html", "markdown", "md"], "description": 'Target format: "html", "markdown" or "md".'}
    required = [k for k in schema.get("required", []) if k in props]
    return {**tool, "description": _NO_PATH_DESCRIPTIONS[tool["name"]], "input_schema": {**schema, "properties": props, "required": required}}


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
        if profile != "full":
            # The small profiles list only the edit actions in execute_batch and describe_operation, as the TypeScript toolkit does.
            self.definitions = [{**t, "input_schema": t["edit_input_schema"]} if "edit_input_schema" in t else t for t in self.definitions]
        self.definitions = [{k: v for k, v in t.items() if k != "edit_input_schema"} for t in self.definitions]
        if not astra.roots:
            # No folders: no tool names a file, as in the TypeScript toolkit without roots. The program keeps the documents (adopt, document).
            self.definitions = [_without_paths(t) for t in self.definitions if t["name"] not in _PATH_TOOLS]
        self._names = {t["name"] for t in self.definitions}
        #: session id -> (the process that holds it, that process's generation when it was opened, the file of the document or None)
        self._sessions: Dict[str, Tuple["WorkerClient", int, Optional[str]]] = {}
        #: session id -> the Document that the program holds for it: one object for each session, as in the TypeScript toolkit
        self._documents: Dict[str, "Document"] = {}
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
            self._sessions[document.session_id] = (document._worker, document._generation, document.path)
            self._documents[document.session_id] = document
        return document.session_id

    def document(self, session_id: str) -> "Document":
        """The :class:`Document` behind a ``sessionId`` that the model got from ``new_document`` or ``open_document`` (or that ``adopt`` returned), for the
        program to read back (``to_bytes()``) or save. Raises ``SessionError`` when there is no such session."""
        from .document import Document

        with self._lock:
            held = self._sessions.get(session_id)
            if held is None:
                raise SessionError("E_SESSION", f"Unknown session '{session_id}'.", "Use a sessionId that this AgentTools gave to the model, or adopt() a document first.")
            worker, generation, file = held
            document = self._documents.get(session_id)
            if document is None:
                document = Document(self._astra, worker, session_id, file, generation)
                self._documents[session_id] = document
        return document

    def call(self, name: str, arguments: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        """Runs one tool call. Returns ``{"ok": True, "result": ...}`` or ``{"ok": False, "error": {...}}``."""
        if name not in self._names:
            return {"ok": False, "error": {"code": "E_VALIDATION", "message": f"Unknown tool '{name}' in the {self.profile} profile.", "remedy": f"Use one of: {', '.join(sorted(self._names))}."}}
        if arguments is not None and not isinstance(arguments, dict):
            return {"ok": False, "error": {"code": "E_VALIDATION", "message": "The arguments must be an object.", "remedy": "Send the arguments as a JSON object."}}
        args = dict(arguments or {})
        # An action that this profile does not offer is neither run nor described.
        if self.profile != "full" and name in ("execute_batch", "describe_operation"):
            listed = args.get("operations")
            asked = [args] if name == "describe_operation" else listed if isinstance(listed, list) else []
            refused = next((o for o in asked if not isinstance(o, dict) or (o.get("action") not in EDIT_ACTIONS and (name == "execute_batch" or "action" in o))), None)
            if refused is not None:
                shown = refused.get("action") if isinstance(refused, dict) else refused
                return {"ok": False, "error": {"code": "E_VALIDATION", "message": f'The operation "{shown}" is not available in the {self.profile} profile.', "remedy": f"Use {', '.join(EDIT_ACTIONS)}, or create the tools with the full profile."}}
        operations = args.get("operations")
        for operation in operations if isinstance(operations, list) else []:
            file = operation.get("filePath") if isinstance(operation, dict) else None
            # A relative name is taken from the document's folder, which the program holds to the roots; an absolute one is checked here.
            if isinstance(file, str) and os.path.isabs(file) and self._absolute(file) is None:
                return self._publish(_outside())
        for key in _path_keys(args):
            value = args.get(key)
            if isinstance(value, str) and value:
                if "\0" in value or "\n" in value or "\r" in value:
                    return {"ok": False, "error": {"code": "E_SANDBOX", "message": "The path is not usable (a null byte or a line break).", "remedy": "Use a plain file path."}}
                target = self._absolute(value)
                if target is None:
                    return self._publish(_outside())
                args[key] = target
        if name == "visual_inspect" and args.get("withVisual") is True:
            if not self._astra.roots:
                return {"ok": False, "error": {"code": "E_SANDBOX", "message": "Page images are written to files, and this toolkit has no folders.", "remedy": "Ask for the layout without withVisual; the program reads page images with Document.visual_inspect()."}}
            if "outputDir" not in args:
                # Images go inside the first folder, where the model can read them and the result shows a path that works; not into a temporary folder.
                args["outputDir"] = os.path.join(self._astra.roots[0], ".astra", "pages")
        try:
            session = args.get("sessionId")
            if isinstance(session, str):
                with self._lock:
                    held = self._sessions.get(session)
                if held is None:
                    raise SessionError("E_SESSION", f"Unknown session '{session}'.", "Call open_document or new_document first.")
                worker, generation, _file = held
                if not worker.alive or worker.generation != generation:
                    with self._lock:
                        self._sessions.pop(session, None)
                        self._documents.pop(session, None)
                    raise SessionError("E_SESSION", f"The astra process that held session '{session}' ended, and its unsaved edits are gone.", "Call open_document again and repeat the edits that were not saved.")
            else:
                worker = self._astra._next_worker()
            # The model's call reaches the roots and nothing else: not the scratch folder, not the folder of a document the program handed over.
            result = worker.call(name, args, timeout=self._astra.timeout, only_roots=self._astra.roots)
        except AstraError as err:
            return self._publish({"ok": False, "error": {"code": err.code, "message": err.message, **({"remedy": err.remedy} if err.remedy else {}), **({"details": err.details} if err.details is not None else {}), **({"maybeApplied": err.maybe_applied} if err.maybe_applied is not None else {})}})
        if name in ("open_document", "new_document") and isinstance(result, dict) and "sessionId" in result:
            file = args.get("path") if name == "open_document" else args.get("outPath")
            with self._lock:
                self._sessions[str(result["sessionId"])] = (worker, worker.generation, file if isinstance(file, str) else None)
        elif name == "save_document" and isinstance(args.get("sessionId"), str) and isinstance(args.get("outPath"), str) and not args.get("copy"):
            self._set_file(args["sessionId"], args["outPath"])
        if name == "close_document" and isinstance(args.get("sessionId"), str):
            with self._lock:
                self._sessions.pop(args["sessionId"], None)
                closed = self._documents.pop(args["sessionId"], None)
            if closed is not None:
                closed.closed = True
        return self._publish({"ok": True, "result": result})

    def _set_file(self, session_id: str, file: str) -> None:
        """The document of a session was saved under another name: the session and the Document that the program holds follow it."""
        with self._lock:
            held = self._sessions.get(session_id)
            if held is not None:
                self._sessions[session_id] = (held[0], held[1], file)
            document = self._documents.get(session_id)
        if document is not None:
            document.path = file

    # -- paths -----------------------------------------------------------------------------------

    def _absolute(self, value: str) -> Optional[str]:
        """The absolute path for ``value`` inside the roots, or ``None`` when it is outside them. The process still checks links, hidden names and types."""
        roots = self._astra.roots
        if not roots:
            return None
        if os.path.isabs(value):
            target = value
        else:
            target = next((os.path.join(r, value) for r in roots if os.path.lexists(os.path.join(r, value))), os.path.join(roots[0], value))
        real = os.path.realpath(target)
        return target if any(_inside(real, r) for r in roots) else None

    def _publish(self, outcome: Dict[str, Any]) -> Dict[str, Any]:
        """What the model sees: a path inside the roots relative to them (it works when sent back), the scratch folder and, in an error, every other
        absolute path as ``[redacted-path]``. Document text in a result is left as it is. Each string is changed on its own, so no JSON escape breaks."""
        # Longest first, so a root inside another root is taken out whole.
        roots = sorted(set(self._astra.roots), key=len, reverse=True)
        scratch = re.compile(re.escape(self._astra._scratch()) + _STOP + "*")
        error = not outcome.get("ok")

        def hide(text: str) -> str:
            for root in roots:
                if text == root:
                    return "."
                text = text.replace(root + os.sep, "")
            text = scratch.sub("[redacted-path]", text)
            return _redact_host_paths(text) if error else text

        def walk(value: Any) -> Any:
            if isinstance(value, str):
                return hide(value)
            if isinstance(value, list):
                return [walk(v) for v in value]
            if isinstance(value, dict):
                return {k: walk(v) for k, v in value.items()}
            return value

        return walk(outcome)

    def call_json(self, name: str, arguments_json: str) -> str:
        """For a model that sends its arguments as text (OpenAI): parses them, runs the call and returns the outcome as JSON text."""
        try:
            arguments = json.loads(arguments_json) if arguments_json else {}
        except ValueError:
            return json.dumps({"ok": False, "error": {"code": "E_VALIDATION", "message": "The arguments are not valid JSON.", "remedy": "Send the arguments as one JSON object."}})
        return json.dumps(self.call(name, arguments))
