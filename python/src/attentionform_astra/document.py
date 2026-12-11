"""``Document``: one open document with typed helpers over the tools of the worker."""
from __future__ import annotations

import os
import tempfile
from typing import TYPE_CHECKING, Any, Dict, Iterator, List, Optional, Sequence, Union

from .errors import AstraError, BatchError, SessionError, ValidationError, error_from_body

if TYPE_CHECKING:  # pragma: no cover
    from .astra import Astra
    from .worker import WorkerClient

Operation = Dict[str, Any]


class Transaction:
    """Collects edits and applies them as one atomic batch when the ``with`` block ends without an error. After an error nothing is applied."""

    def __init__(self, document: "Document", **options: Any) -> None:
        self._document = document
        self._options = options
        self.operations: List[Operation] = []
        self.result: Optional[Dict[str, Any]] = None

    def add(self, *operations: Operation) -> "Transaction":
        self.operations.extend(operations)
        return self

    def replace(self, target: str, text: str, **options: Any) -> "Transaction":
        return self.add(_replace(target, text, options))

    def replace_text(self, find: str, text: str, *, target: str = "document", **options: Any) -> "Transaction":
        return self.add(_replace_text(find, text, target, options))

    def add_paragraph(self, text: str, **options: Any) -> "Transaction":
        return self.add(_paragraph(text, options))

    def add_heading(self, text: str, *, level: int = 1, **options: Any) -> "Transaction":
        return self.add(_heading(text, level, options))

    def table(self, rows: Sequence[Sequence[str]], **options: Any) -> "Transaction":
        return self.add(_table(rows, options))

    def delete(self, *targets: str) -> "Transaction":
        return self.add(*_deletes(targets))

    def __enter__(self) -> "Transaction":
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> bool:
        if exc_type is None and self.operations:
            self.result = self._document.batch(self.operations, **self._options)
        return False


def _replace(target: str, text: str, options: Dict[str, Any]) -> Operation:
    return {"action": "replace", "target": target, "text": text, **options}


def _replace_text(find: str, text: str, target: str, options: Dict[str, Any]) -> Operation:
    return {"action": "replace", "target": target, "find": find, "text": text, **options}


def _paragraph(text: str, options: Dict[str, Any]) -> Operation:
    """An insert of a paragraph. With ``style`` the paragraph gets that paragraph style as part of the insertion (``params.style``)."""
    options = dict(options)
    style = options.pop("style", None)
    op: Operation = {"action": "insert", "type": "paragraph", "anchor": options.pop("anchor", "end"), "position": options.pop("position", "after"), "text": text, **options}
    if style is not None:
        op["params"] = {**op.get("params", {}), "style": style}
    return op


def _heading(text: str, level: int, options: Dict[str, Any]) -> Operation:
    if not isinstance(level, int) or isinstance(level, bool) or level < 1 or level > 9:
        raise ValidationError("E_VALIDATION", f"add_heading: level must be an integer from 1 to 9 (got {level!r}).", "Pass level 1 to 9.")
    return _paragraph(text, {**options, "style": f"Heading {level}"})


def _table(rows: Sequence[Sequence[str]], options: Dict[str, Any]) -> Operation:
    options = dict(options)
    op: Operation = {"action": "insert", "type": "table", "anchor": options.pop("anchor", "end"), "position": options.pop("position", "after")}
    headers = options.pop("headers", None)
    if headers is not None:
        op["headers"] = list(headers)
    op["rows"] = [list(r) for r in rows]
    op.update(options)
    return op


def _deletes(targets: Sequence[str]) -> List[Operation]:
    if not targets:
        raise ValidationError("E_VALIDATION", "delete: no node id was given.", "Pass the ids of the nodes to delete.")
    return [{"action": "delete", "target": t} for t in targets]


class Document:
    """An open document. Use :meth:`Astra.open` or :meth:`Astra.create`; as a context manager it closes itself.

    Edits stay in memory until :meth:`save`. Node ids come from :meth:`inspect` and :meth:`search`.
    """

    def __init__(self, astra: "Astra", worker: "WorkerClient", session_id: str, path: Optional[str], generation: int) -> None:
        self._astra = astra
        self._worker = worker
        self.session_id = session_id
        self.path = path
        self._save_as: Optional[str] = None
        self._generation = generation
        self.closed = False

    # -- tool calls ------------------------------------------------------------------------------

    def _call(self, tool: str, params: Optional[Dict[str, Any]] = None, *, timeout: Optional[float] = None, batch: bool = False) -> Any:
        if self.closed:
            raise SessionError("E_STATE", "The document is closed.", "Open it again with Astra.open().")
        if self._worker.closed:
            raise SessionError("E_STATE", "Astra is closed, and the document with it.", "Create a new Astra and open the document again.")
        if not self._worker.alive or self._worker.generation != self._generation:
            raise self._lost()
        args = {"sessionId": self.session_id, **(params or {})}
        try:
            result = self._worker.call(tool, args, **({"timeout": timeout} if timeout is not None else {}))
        except SessionError:
            if self._worker.generation != self._generation:
                raise self._lost() from None
            raise
        except BatchError:
            raise
        except ValidationError as err:
            if batch:
                raise BatchError(err.code, err.message, err.remedy, details=err.details) from None
            raise
        if isinstance(result, dict) and result.get("ok") is False:
            raise error_from_body(result, batch=batch)
        return result

    def _lost(self) -> SessionError:
        return SessionError(
            "E_SESSION",
            "The astra process that held this document ended, and its unsaved edits are gone.",
            f"Open {self.path or 'the document'} again and repeat the edits that were not saved.",
            maybe_applied=True,
        )

    def call(self, tool: str, **params: Any) -> Dict[str, Any]:
        """Calls any tool of the worker for this document (``export_document``, ``get_document_history``, ...); ``sessionId`` is added."""
        return self._call(tool, params)

    # -- reading ---------------------------------------------------------------------------------

    def inspect(self, fidelity: str = "compact", **options: Any) -> str:
        """The document as the text that agents read: one row for each node, with its id. Takes the window options (``offset``, ``limit``,
        ``aroundNode``, ``window``, ``maxTokens``). It returns the text only: use :meth:`list_revisions`, :meth:`list_comments` or :meth:`read` for the
        tracked changes and comments."""
        if "include" in options or "revisionId" in options or "commentId" in options:
            raise TypeError("inspect() returns text only. Use doc.list_revisions(), doc.list_comments() or doc.read(include=[...]) for tracked changes and comments.")
        return str(self._call("inspect_document", {"fidelity": fidelity, **options})["toonText"])

    def read(self, fidelity: str = "compact", **options: Any) -> Dict[str, Any]:
        """The whole answer of ``inspect_document``: ``toonText`` and the window fields, and with ``include=["revisions", "comments"]`` the tracked
        changes and the comment threads (``revisions``, ``comments``)."""
        return self._call("inspect_document", {"fidelity": fidelity, **options})

    def list_revisions(self, *, offset: Optional[int] = None, limit: Optional[int] = None, id: Optional[int] = None) -> Any:
        """The tracked changes of the whole package, a page at a time, or one in full with ``id``."""
        params: Dict[str, Any] = {"fidelity": "outline", "include": ["revisions"]}
        if offset is not None:
            params["reviewOffset"] = offset
        if limit is not None:
            params["reviewLimit"] = limit
        if id is not None:
            params["revisionId"] = id
        return self._call("inspect_document", params).get("revisions")

    def list_comments(self, *, offset: Optional[int] = None, limit: Optional[int] = None, id: Optional[int] = None) -> Any:
        """The comment threads, a page at a time, or one thread in full with ``id``."""
        params: Dict[str, Any] = {"fidelity": "outline", "include": ["comments"]}
        if offset is not None:
            params["reviewOffset"] = offset
        if limit is not None:
            params["reviewLimit"] = limit
        if id is not None:
            params["commentId"] = id
        return self._call("inspect_document", params).get("comments")

    def search(self, query: str, **options: Any) -> Dict[str, Any]:
        """Finds text in the whole document. The reply holds ``total`` and ``matches`` (each with an ``id`` that an edit can target)."""
        return self._call("search_content", {"query": query, **options})

    # -- editing ---------------------------------------------------------------------------------

    def batch(self, operations: Sequence[Operation], **options: Any) -> Dict[str, Any]:
        """Applies the operations as one atomic batch: when one fails, none is applied and :class:`BatchError` is raised."""
        return self._call("execute_batch", {"operations": list(operations), **options}, batch=True)

    def replace(self, target: str, text: str, **options: Any) -> Dict[str, Any]:
        return self.batch([_replace(target, text, options)])

    def replace_text(self, find: str, text: str, *, target: str = "document", **options: Any) -> Dict[str, Any]:
        return self.batch([_replace_text(find, text, target, options)])

    def add_paragraph(self, text: str, **options: Any) -> Dict[str, Any]:
        return self.batch([_paragraph(text, options)])

    def add_heading(self, text: str, *, level: int = 1, **options: Any) -> Dict[str, Any]:
        return self.batch([_heading(text, level, options)])

    def table(self, rows: Sequence[Sequence[str]], **options: Any) -> Dict[str, Any]:
        return self.batch([_table(rows, options)])

    def delete(self, *targets: str) -> Dict[str, Any]:
        return self.batch(_deletes(targets))

    def compose(self, markdown: str, *, anchor: Optional[str] = None, position: Optional[str] = None, **options: Any) -> Dict[str, Any]:
        """Adds Markdown to the document: at the end, or at an anchor (a node id, ``start`` or ``end``) with ``position`` before or after.

        Without an anchor a new document from a built-in template has its placeholder body replaced, as ``Astra.create(markdown=...)`` does.
        """
        params: Dict[str, Any] = {"markdown": markdown, **options}
        if anchor is not None:
            params["anchor"] = anchor
        if position is not None:
            params["position"] = position
        return self._call("compose_document", params)

    def transaction(self, **options: Any) -> Transaction:
        """``with doc.transaction() as tx: tx.replace(...); tx.add_paragraph(...)``: one atomic batch at the end of the block, nothing after an error."""
        return Transaction(self, **options)

    # -- output ----------------------------------------------------------------------------------

    def validate(self) -> Dict[str, Any]:
        """Checks the document against the Office schema. Returns the result when it is valid; raises :class:`ValidationError` when it is not, with the
        whole result (``validation`` with its errors, ``normalizeHint``) in ``details``."""
        result = self._call("validate_document")
        validation = result.get("validation") if isinstance(result, dict) else None
        if isinstance(validation, dict) and validation.get("valid") is False:
            errors = validation.get("errors") or []
            first = errors[0] if errors and isinstance(errors[0], dict) else {}
            count = validation.get("errorCount", len(errors))
            detail = f": {first.get('description')}" if first.get("description") else ""
            raise ValidationError(
                "E_VALIDATION",
                f"The document does not pass the Office schema ({count} error{'s' if count != 1 else ''}){detail}",
                "Fix the parts the errors name, or run doc.call('normalize_document') for the supported repairs, then validate again.",
                details=result,
            )
        return result

    def save(self, path: Optional[str] = None, **options: Any) -> Dict[str, Any]:
        """Writes the document to its file, or to ``path`` (as Word's Save As: later saves go there too). The session stays open.

        A document made by ``Astra.create()`` without a path has no file yet, so ``save()`` needs a ``path``.
        """
        params: Dict[str, Any] = dict(options)
        if path is not None:
            params["outPath"] = self._astra._resolve(path)
        elif self._save_as is not None:
            params["outPath"] = self._save_as
        elif self.path is None:
            raise AstraError("E_STATE", "The document has no file path to save to.", "Pass a path: doc.save('out.docx').")
        result = self._call("save_document", params)
        if "outPath" in params:
            self._save_as = params["outPath"]
        saved = result.get("path") if isinstance(result, dict) else None
        if saved:
            self.path = saved
        return result

    def sanitize(self, **options: Any) -> Dict[str, Any]:
        """Removes what the document carries without showing (edit-session ids, author names, picture metadata, personal data; on request tracked changes and
        comments). Changes this document and returns the report. Options: ``zeroRetention``, ``purgeRSIDs``, ``purgeAuthors``, ``purgeExif``, ``purgePII``,
        ``acceptAllRevisions``, ``stripComments``, ``replacementAuthor``."""
        return self._call("sanitize_document", dict(options))

    def stats(self) -> Dict[str, Any]:
        """The words, paragraphs, tables, callouts and images, and an estimate of the pages."""
        return self._call("get_stats")

    def to_bytes(self) -> bytes:
        """The document as the bytes of a ``.docx``.

        Written as a copy to a private temporary file, which is then deleted. Like Word's Save a Copy, it leaves the
        document as it was: the same file, the same unsaved changes and history, so a later ``save()`` still writes
        to the document's own file.
        """
        with tempfile.TemporaryDirectory(prefix="astra-bytes-", dir=self._astra._scratch()) as folder:
            target = os.path.join(folder, "document.docx")
            self._call("save_document", {"outPath": target, "copy": True})
            with open(target, "rb") as handle:
                return handle.read()

    def to_pdf(self, path: str, **options: Any) -> Dict[str, Any]:
        """Renders the document to a PDF file (needs LibreOffice, or Word on Windows)."""
        return self._call("export_document", {"format": "pdf", "outPath": self._astra._resolve(path), **options}, timeout=600.0)

    def to_pdf_bytes(self, **options: Any) -> bytes:
        """The document as the bytes of a PDF (needs LibreOffice, or Word on Windows). Goes through a private temporary file, as ``to_bytes`` does."""
        with tempfile.TemporaryDirectory(prefix="astra-pdf-", dir=self._astra._scratch()) as folder:
            target = os.path.join(folder, "document.pdf")
            self._call("export_document", {"format": "pdf", "outPath": target, **options}, timeout=600.0)
            with open(target, "rb") as handle:
                return handle.read()

    def to_markdown(self, **options: Any) -> str:
        """The document as Markdown text."""
        result = self._call("export_document", {"format": "markdown", **options})
        return str(result.get("content", ""))

    def to_html(self, **options: Any) -> str:
        result = self._call("export_document", {"format": "html", **options})
        return str(result.get("content", ""))

    # -- end -------------------------------------------------------------------------------------

    def close(self) -> None:
        """Closes the document. Unsaved edits are dropped."""
        if self.closed:
            return
        self.closed = True
        if self._worker.generation == self._generation:
            try:
                self._worker.call("close_document", {"sessionId": self.session_id}, timeout=30.0)
            except AstraError:
                pass

    def __enter__(self) -> "Document":
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    def __repr__(self) -> str:
        return f"<Document {self.path or self.session_id}{' closed' if self.closed else ''}>"
