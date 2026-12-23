"""Exceptions. Every error that the engine reports keeps its code, its message and its remedy."""
from __future__ import annotations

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
    """A batch failed and nothing was applied. ``details`` holds ``operationErrors`` (each with its ``operationIndex``, ``error`` and ``hint``) and
    ``rollbackTriggered``."""


class NotFoundError(AstraError):
    """A file or a node does not exist (``E_NOT_FOUND``)."""


class NeedsChoiceError(AstraError):
    """``sanitize`` must be told what to do with tracked changes, comments or macros. Nothing was changed. ``details`` holds ``found`` (the
    counts) and ``requiredOptions``."""


class SandboxError(AstraError):
    """A path is outside the allowed folders (``E_SANDBOX``)."""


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
}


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
        details=body.get("details"),
        maybe_applied=body.get("maybeApplied"),
    )
