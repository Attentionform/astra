"""Exceptions. Every error that the engine reports keeps its code, its message and its remedy."""
from __future__ import annotations

import re
from typing import Any, Dict, Optional


class AstraError(Exception):
    """An error reported by ASTra. ``code`` is the engine code (``E_VALIDATION``, ``E_NOT_FOUND``, ...)."""

    def __init__(
        self,
        code: str,
        message: str,
        remedy: Optional[str] = None,
        *,
        details: Any = None,
        maybe_applied: Optional[bool] = None,
    ) -> None:
        self.code = code
        self.message = message
        self.remedy = remedy
        self.details = details
        #: For a timeout, a cancel or a crash: ``True`` when the work had started and may still have been done.
        self.maybe_applied = maybe_applied
        text = f"[{code}] {message}"
        # The engine writes its remedy into some messages already.
        if remedy and "Remedy:" not in message:
            text += f" Remedy: {remedy}"
        super().__init__(text)


class ValidationError(AstraError):
    """The input was refused (``E_VALIDATION``): a wrong parameter, an operation that does not fit the document."""


class BatchError(ValidationError):
    """A batch failed and nothing was applied. ``details`` holds ``operation_errors`` (each with its ``operation_index``, ``error`` and ``hint``) and
    ``rollback_triggered``."""


class NotFoundError(AstraError):
    """A file or a node does not exist (``E_NOT_FOUND``)."""


class NeedsChoiceError(AstraError):
    """``sanitize`` must be told what to do with tracked changes, comments, macros or hidden text. Nothing was changed. ``details`` holds ``found`` (the
    counts) and ``required_options``."""


class SandboxError(AstraError):
    """A path is outside the allowed folders (``E_SANDBOX``)."""


class RenderError(AstraError):
    """LibreOffice or Word failed, or did not finish, while drawing a PDF or page images (``E_RENDER``). Nothing was written."""


class SessionError(AstraError):
    """The document is closed, or the process that held it is gone (``E_SESSION``, ``E_STATE``)."""


class WorkerTimeout(AstraError):
    """A request did not finish in time (``E_TIMEOUT``). The work may still complete: read the document before you repeat an edit."""


class WorkerCrashed(AstraError):
    """The ASTra process ended while a request was running or before it could be sent. The documents open in it, and their unsaved edits, are gone."""


class WorkerStartError(AstraError):
    """The ASTra program could not be started or did not say ``ready``."""


_BY_CODE = {
    "E_VALIDATION": ValidationError,
    "E_NOT_FOUND": NotFoundError,
    "E_SANDBOX": SandboxError,
    "E_SESSION": SessionError,
    "E_STATE": SessionError,
    "E_TIMEOUT": WorkerTimeout,
    "E_NEEDS_CHOICE": NeedsChoiceError,
    "E_RENDER": RenderError,
}


#: The program behind the SDK also serves the command line and MCP, and its advice names their flags and tools: a Python caller has methods.
_LIBRARY_WORDS = [
    (re.compile(r"name its folder with --allowed-dir or ASTRA_EXTRA_DOC_ROOTS"), "add its folder to Astra(roots=[...])"),
    (re.compile(r"ask the person who set up ASTra to add (?:that|another) folder"), "add its folder to Astra(roots=[...])"),
    (re.compile(r"start the server with --allowed-dir <folder> to allow another folder"), "add the folder to Astra(roots=[...])"),
    (re.compile(r"; MCP execute_batch allowedDir; CLI batch --allowed-dir|\s*\(CLI --allowed-dir\)"), ""),
    (re.compile(r"--allowed-dir(?: <\w+>)?(?: or ASTRA_EXTRA_DOC_ROOTS)?|ASTRA_EXTRA_DOC_ROOTS"), "Astra(roots=[...])"),
    (re.compile(r"`astra search [^`]*`|\bastra search(?: <docx> <text>)?|\bsearch_content\b"), "doc.search()"),
    (re.compile(r"`astra inspect`|\bastra inspect\b|\bget_document_toon(?:\(\))?|\binspect_document\b"), "doc.inspect()"),
    (re.compile(r"\bopen_document\b"), "astra.open()"),
    (re.compile(r"\bnew_document\b"), "astra.create()"),
    (re.compile(r"\bsave_document\b"), "doc.save()"),
    (re.compile(r"\bclose_document\b"), "doc.close()"),
    (re.compile(r"\bexecute_batch\b"), "doc.batch()"),
    (re.compile(r"\bcompose_document\b"), "doc.compose()"),
    (re.compile(r"Check the parameters of (?:sanitize_copy|sanitize_document) against the tool schema\."), "Check the names and values of the options."),
]


def _walk(value: Any) -> Any:
    """The same words in every text of an error's details, such as the errors of each operation of a batch."""
    if isinstance(value, str):
        return _words(value)
    if isinstance(value, list):
        return [_walk(item) for item in value]
    if isinstance(value, dict):
        return {key: _walk(item) for key, item in value.items()}
    return value


#: A quotation inside a message is the caller's own text, such as the words that were searched for: it is never rewritten.
_QUOTATION = re.compile(r"""(?:^|(?<=[\s(:\[]))(["'])(?:(?!\1(?=[\s.,;:!?)\]]|$))[\s\S])*\1(?=[\s.,;:!?)\]]|$)""")


def _words(text: str) -> str:
    def change(part: str) -> str:
        for pattern, instead in _LIBRARY_WORDS:
            part = pattern.sub(instead, part)
        return part

    out, last = [], 0
    for quoted in _QUOTATION.finditer(text):
        out.append(change(text[last : quoted.start()]) + quoted.group(0))
        last = quoted.end()
    return "".join(out) + change(text[last:])


_CAMEL = re.compile(r"^[a-z]+(?:[A-Z]+[a-z0-9]*)+$")
#: Under these keys lies a map whose keys are data (ids, kinds, names), not field names.
_DATA_MAPS = frozenset({"renamedIds", "byKind", "revisionByKind", "counts", "nodePages", "variables", "properties"})


def snake_keys(value: Any) -> Any:
    """A result with snake_case keys, as Python's are: ``commitId`` is ``commit_id``. ``doc.call`` and the agent tools return the protocol's names."""
    if isinstance(value, dict):
        out = {}
        for key, item in value.items():
            name = re.sub(r"[A-Z]+", lambda m: "_" + m.group(0).lower(), key) if _CAMEL.match(key) else key
            out[name] = item if key in _DATA_MAPS else snake_keys(item)
        return out
    if isinstance(value, list):
        return [snake_keys(item) for item in value]
    return value


def in_library_words(error: AstraError) -> AstraError:
    """The same error, saying what a Python caller can do. Not for an agent's calls: an agent has the tools that the message names."""
    return type(error)(error.code, _words(error.message), _words(error.remedy) if error.remedy else error.remedy, details=_walk(error.details), maybe_applied=error.maybe_applied)


def error_from_body(body: Dict[str, Any], *, batch: bool = False) -> AstraError:
    """The exception for an error body ``{code, message, remedy?, details?, maybeApplied?}``."""
    code = str(body.get("code") or "E_FAILED")
    cls = _BY_CODE.get(code, AstraError)
    if batch and cls is ValidationError:
        cls = BatchError
    return cls(
        code,
        str(body.get("message") or "The request failed."),
        body.get("remedy"),
        details=snake_keys(body.get("details")),
        maybe_applied=body.get("maybeApplied"),
    )
