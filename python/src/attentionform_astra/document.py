"""``Document``: one open document with typed helpers over the tools of the worker."""
from __future__ import annotations

import os
import re
import tempfile
from typing import TYPE_CHECKING, Any, Dict, Iterator, List, Optional, Sequence, Union, Tuple

from .errors import AstraError, BatchError, SessionError, ValidationError, error_from_body, in_library_words, snake_keys

if TYPE_CHECKING:  # pragma: no cover
    from .astra import Astra
    from .worker import WorkerClient

Operation = Dict[str, Any]


def _given(**values: Any) -> Dict[str, Any]:
    """The parameters that were given: those that are not ``None``."""
    return {key: value for key, value in values.items() if value is not None}


#: The one option whose name in the protocol has an underscore too.
_PROTOCOL_UNDERSCORE = frozenset({"tagged_pdf"})


def _wire(options: Dict[str, Any]) -> Dict[str, Any]:
    """Keyword options as the protocol names them: ``track_changes`` is ``trackChanges``. A protocol name given as a keyword is refused with the
    Python one, so that there is one way to write each option. Raw operations and ``doc.call`` take the protocol's names."""
    named: Dict[str, Any] = {}
    for name, value in options.items():
        if any(letter.isupper() for letter in name):
            snake = re.sub(r"[A-Z]", lambda m: "_" + m.group(0).lower(), name)
            raise ValidationError("E_VALIDATION", f'"{name}" is not a keyword option.', f"Python options are snake_case: write {snake}.")
        first, *rest = name.split("_")
        named[name if name in _PROTOCOL_UNDERSCORE else first + "".join(part[:1].upper() + part[1:] for part in rest)] = value
    return named


class Transaction:
    """Collects edits and applies them as one atomic batch when the ``with`` block ends without an error. After an error nothing is applied."""

    def __init__(self, document: "Document", **options: Any) -> None:
        self._document = document
        self._options = options
        _wire(options)  # a wrong name is refused here, not at the end of the block
        self.operations: List[Operation] = []
        self.result: Optional[Dict[str, Any]] = None

    def add(self, *operations: Operation) -> "Transaction":
        self.operations.extend(operations)
        return self

    def replace(self, target: str, text: str, **options: Any) -> "Transaction":
        return self.add(_replace(target, text, _wire(options)))

    def replace_text(self, find: str, text: str, *, target: str = "document", **options: Any) -> "Transaction":
        return self.add(_replace_text(find, text, target, _wire(options)))

    def add_paragraph(self, text: str, **options: Any) -> "Transaction":
        return self.add(_paragraph(text, _wire(options)))

    def add_heading(self, text: str, *, level: int = 1, **options: Any) -> "Transaction":
        return self.add(_heading(text, level, _wire(options)))

    def table(self, rows: Sequence[Sequence[Cell]], **options: Any) -> "Transaction":
        return self.add(_table(rows, _wire(options)))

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


# A cell of a new table: its text, or one text for each paragraph.
Cell = Union[str, Sequence[str]]


def _table(rows: Sequence[Sequence[Cell]], options: Dict[str, Any]) -> Operation:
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
        #: The result of the Markdown conversion that :meth:`Astra.create` ran when it was given ``markdown``: its warnings, and the
        #: placeholders that the Markdown left (``placeholders_remaining``, such as the cover fields of a template) to fill with ``replace``.
        #: ``None`` without ``markdown``.
        self.compose_result: Optional[Dict[str, Any]] = None

    # -- tool calls ------------------------------------------------------------------------------

    def _call(self, tool: str, params: Optional[Dict[str, Any]] = None, *, timeout: Optional[float] = None, batch: bool = False, wire: bool = False) -> Any:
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
            raise in_library_words(error_from_body(result, batch=batch))
        return result if wire else snake_keys(result)

    def _lost(self) -> SessionError:
        return SessionError(
            "E_SESSION",
            "The astra process that held this document ended, and its unsaved edits are gone.",
            f"Open {self.path or 'the document'} again and repeat the edits that were not saved.",
            maybe_applied=True,
        )

    def call(self, tool: str, **params: Any) -> Dict[str, Any]:
        """Calls any tool of the worker for this document (``export_document``, ``get_document_history``, ...); ``sessionId`` is added. The result keeps the protocol's names (``commitId``)."""
        return self._call(tool, params, wire=True)

    # -- reading ---------------------------------------------------------------------------------

    def inspect(self, fidelity: str = "compact", **options: Any) -> str:
        """The document as the text that agents read: one row for each node, with its id. The whole document, unless a window is asked for with
        ``offset``, ``limit``, ``around_node``, ``window`` or ``max_tokens``. It returns the text only: use :meth:`list_revisions`,
        :meth:`list_comments` or :meth:`read` for the tracked changes and comments."""
        options = _wire(options)
        if "include" in options or "revisionId" in options or "commentId" in options:
            raise TypeError("inspect() returns text only. Use doc.list_revisions(), doc.list_comments() or doc.read(include=[...]) for tracked changes and comments.")
        params: Dict[str, Any] = {"fidelity": fidelity, **options}
        if any(name in options for name in ("offset", "limit", "aroundNode", "window", "maxTokens")):
            return str(self._call("inspect_document", params)["toon_text"])
        # One request: asking window by window did the work for the whole document once per window.
        return str(self._call("inspect_document", {**params, "everyRow": True})["toon_text"])

    def read(self, fidelity: str = "compact", **options: Any) -> Dict[str, Any]:
        """The whole answer of ``inspect_document``: ``toonText`` and the window fields, and with ``include=["revisions", "comments"]`` the tracked
        changes and the comment threads (``revisions``, ``comments``)."""
        return self._call("inspect_document", {"fidelity": fidelity, **_wire(options)})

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
        return self._call("search_content", {"query": query, **_wire(options)})

    # -- editing ---------------------------------------------------------------------------------

    def batch(self, operations: Sequence[Operation], **options: Any) -> Dict[str, Any]:
        """Applies the operations as one atomic batch: when one fails, none is applied and :class:`BatchError` is raised."""
        return self._call("execute_batch", {"operations": list(operations), **_wire(options)}, batch=True)

    def replace(self, target: str, text: str, **options: Any) -> Dict[str, Any]:
        return self.batch([_replace(target, text, _wire(options))])

    def replace_text(self, find: str, text: str, *, target: str = "document", **options: Any) -> Dict[str, Any]:
        return self.batch([_replace_text(find, text, target, _wire(options))])

    def add_paragraph(self, text: str, **options: Any) -> Dict[str, Any]:
        return self.batch([_paragraph(text, _wire(options))])

    def add_heading(self, text: str, *, level: int = 1, **options: Any) -> Dict[str, Any]:
        return self.batch([_heading(text, level, _wire(options))])

    def table(self, rows: Sequence[Sequence[Cell]], **options: Any) -> Dict[str, Any]:
        return self.batch([_table(rows, _wire(options))])

    def delete(self, *targets: str) -> Dict[str, Any]:
        return self.batch(_deletes(targets))

    def compose(self, markdown: str, *, anchor: Optional[str] = None, position: Optional[str] = None, **options: Any) -> Dict[str, Any]:
        """Adds Markdown to the document: at the end, or at an anchor (a node id, ``start`` or ``end``) with ``position`` before or after.

        Without an anchor a new document from a built-in template has its placeholder body replaced, as ``Astra.create(markdown=...)`` does. An
        edited body is kept and the Markdown goes after it; ``body="replace"`` removes it. ``sample_body`` in the result says which happened.
        """
        params: Dict[str, Any] = {"markdown": markdown, **_wire(options)}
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
        whole result (``validation`` with its errors, ``normalize_hint``) in ``details``."""
        result = self._call("validate_document")
        validation = result.get("validation") if isinstance(result, dict) else None
        if isinstance(validation, dict) and validation.get("valid") is False:
            errors = validation.get("errors") or []
            first = errors[0] if errors and isinstance(errors[0], dict) else {}
            count = validation.get("error_count", len(errors))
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

        A file that changed on disk since it was opened or last saved is not overwritten (``AstraError`` ``E_CONFLICT``); ``overwrite=True`` replaces it.

        A document made by ``Astra.create()`` without a path has no file yet, so ``save()`` needs a ``path``.
        """
        params: Dict[str, Any] = _wire(options)
        if path is not None:
            params["outPath"] = self._astra._resolve(path)
        elif self._save_as is not None:
            params["outPath"] = self._save_as
        elif self.path is None:
            raise SessionError("E_STATE", "The document has no file path to save to.", "Pass a path: doc.save('out.docx').")
        result = self._call("save_document", params)
        if "outPath" in params:
            self._save_as = params["outPath"]
        saved = result.get("path") if isinstance(result, dict) else None
        if saved:
            self.path = saved
        return result

    def sanitize(
        self,
        *,
        profile: Optional[str] = None,
        revisions: Optional[str] = None,
        comments: Optional[str] = None,
        macros: Optional[str] = None,
        hidden_text: Optional[str] = None,
        redact_pii: Optional[bool] = None,
        replacement_author: Optional[str] = None,
        zero_retention: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Removes what the document carries without showing: edit-session ids, author names, document properties and picture data. Changes this
        document and returns the report. Tracked changes, comments, macros and hidden text are removed or kept as you say (``revisions="accept"|"keep"``,
        ``comments="remove"|"keep"``, ``macros="strip"|"keep"``, ``hidden_text="remove"|"keep"``, or ``profile="recipient"`` to accept and remove); a
        document that holds some and no choice raises :class:`NeedsChoiceError` and nothing changes. The visible text changes only with ``redact_pii=True``."""
        return self._call(
            "sanitize_document",
            _given(profile=profile, revisions=revisions, comments=comments, macros=macros, hiddenText=hidden_text, redactPii=redact_pii, replacementAuthor=replacement_author, zeroRetention=zero_retention),
        )

    def sanitized_copy(
        self,
        *,
        profile: Optional[str] = None,
        revisions: Optional[str] = None,
        comments: Optional[str] = None,
        macros: Optional[str] = None,
        hidden_text: Optional[str] = None,
        redact_pii: Optional[bool] = None,
        replacement_author: Optional[str] = None,
        zero_retention: Optional[bool] = None,
    ) -> Tuple[bytes, Dict[str, Any]]:
        """A cleaned copy as bytes, with its report, by the same rule and options as :meth:`sanitize`. This document is not changed."""
        choices = _given(profile=profile, revisions=revisions, comments=comments, macros=macros, hiddenText=hidden_text, redactPii=redact_pii, replacementAuthor=replacement_author, zeroRetention=zero_retention)
        data = self.to_bytes()
        with tempfile.TemporaryDirectory(prefix="astra-copy-", dir=self._astra._scratch()) as folder:
            source, target = os.path.join(folder, "in.docx"), os.path.join(folder, "out.docx")
            with open(source, "wb") as handle:
                handle.write(data)
            # Not through the session: opening a copy could push this document, or another of the program's, out of the store.
            try:
                result = self._worker.call("sanitize_copy", {"path": source, "outPath": target, **choices}, timeout=self._astra.timeout)
            except AstraError as err:
                raise in_library_words(err) from None
            if isinstance(result, dict) and result.get("ok") is False:
                raise in_library_words(error_from_body(result))
            with open(target, "rb") as handle:
                return handle.read(), snake_keys(result["report"])

    def normalize(self) -> Dict[str, Any]:
        """Repairs the structure of the document to the form that Word writes (the tool ``normalize_document``): returns the repairs made and what remains."""
        return self._call("normalize_document")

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
        return self._call("export_document", {"format": "pdf", "outPath": self._astra._resolve(path), **_wire(options)}, timeout=600.0)

    def to_pdf_bytes(self, **options: Any) -> bytes:
        """The document as the bytes of a PDF (needs LibreOffice, or Word on Windows). Goes through a private temporary file, as ``to_bytes`` does."""
        with tempfile.TemporaryDirectory(prefix="astra-pdf-", dir=self._astra._scratch()) as folder:
            target = os.path.join(folder, "document.pdf")
            self._call("export_document", {"format": "pdf", "outPath": target, **_wire(options)}, timeout=600.0)
            with open(target, "rb") as handle:
                return handle.read()

    def to_markdown(self, **options: Any) -> str:
        """The document as Markdown text."""
        result = self._call("export_document", {"format": "markdown", **_wire(options)})
        return str(result.get("content", ""))

    def to_html(self, **options: Any) -> str:
        result = self._call("export_document", {"format": "html", **_wire(options)})
        return str(result.get("content", ""))

    def export(self, format: str, *, out_path: Optional[str] = None, **options: Any) -> Dict[str, Any]:
        """Exports the document with every option of the ``export_document`` tool: ``format`` is ``html``, ``markdown`` (or ``md``) or ``pdf``. Without
        ``out_path`` the result holds the text in ``content`` (Markdown and HTML); with it the file is written and the result names it, with the image
        files of a Markdown export (``image_mode="file"``, ``asset_prefix``). Other options are the tool's, written in snake_case (``view``, ``tagged_pdf``,
        ``renderer``, ``show_markup``, ...). ``to_markdown``, ``to_html`` and ``to_pdf`` are the short forms."""
        params: Dict[str, Any] = {"format": format, **_wire(options)}
        if out_path is not None:
            params["outPath"] = self._astra._resolve(out_path)
        return self._call("export_document", params, timeout=600.0 if format == "pdf" else None)

    # -- history, the original, layout, files ---------------------------------------------------------

    def history(self, *, limit: Optional[int] = None, offset: Optional[int] = None) -> Dict[str, Any]:
        """The saved versions of the file, newest first: each with its id (``commit_id``), message, author, time, and the nodes it touched. The history is kept
        next to the file, so the document needs a path and a first save."""
        return self._call("get_document_history", _given(limit=limit, offset=offset))

    def preview_revert(self, *, steps: Optional[int] = None, commit_id: Optional[str] = None) -> Dict[str, Any]:
        """What :meth:`revert` would change, with nothing changed: ``steps`` back from now, or to the version ``commit_id``."""
        return self._call("preview_revert", _given(steps=steps, commitId=commit_id))

    def revert(
        self,
        *,
        steps: Optional[int] = None,
        commit_id: Optional[str] = None,
        discard_unsaved: Optional[bool] = None,
        overwrite: Optional[bool] = None,
        message: Optional[str] = None,
        author: Optional[str] = None,
        reason: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Returns the document to an earlier saved version (``steps`` back, or ``commit_id``) and records the return as a new version, so :meth:`redo`
        can undo it. A document with unsaved edits is refused unless ``discard_unsaved`` is true, and a file changed on disk unless ``overwrite`` is true."""
        return self._call("revert_document", _given(steps=steps, commitId=commit_id, discardUnsaved=discard_unsaved, overwrite=overwrite, message=message, author=author, reason=reason))

    def redo(self, *, overwrite: Optional[bool] = None, message: Optional[str] = None, author: Optional[str] = None, reason: Optional[str] = None) -> Dict[str, Any]:
        """Undoes the last :meth:`revert`: the document returns to the state it had before it."""
        return self._call("redo_document", _given(overwrite=overwrite, message=message, author=author, reason=reason))

    def export_original(self, path: str, *, overwrite: Optional[bool] = None) -> Dict[str, Any]:
        """Writes the file exactly as it was when ASTra first opened it to ``path`` (``overwrite=True`` replaces a file that is there)."""
        return self._call("export_original_document", {"outPath": self._astra._resolve(path), **_given(overwrite=overwrite)})

    def restore_original(self, *, discard: Optional[bool] = None) -> Dict[str, Any]:
        """Replaces the working file with the exact original and records that as a new version. Unsaved edits are refused unless ``discard`` is true."""
        return self._call("restore_original_document", _given(discard=discard))

    def visual_inspect(
        self,
        *,
        pages: Optional[Sequence[Any]] = None,
        with_visual: Optional[bool] = None,
        format: Optional[str] = None,
        jpeg_quality: Optional[int] = None,
        dpi: Optional[int] = None,
        output_dir: Optional[str] = None,
        renderer: Optional[str] = None,
        pdf_to_image: Optional[str] = None,
        allow_network_references: Optional[bool] = None,
        show_markup: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """The layout of the document: a telemetry of the pages (a wireframe, margins, defects) and, with ``with_visual=True``, an image for each page,
        rendered by Word or LibreOffice into ``output_dir`` or a folder of the system. It shows the live state, including unsaved edits."""
        params = _given(
            pages=list(pages) if pages is not None else None,
            withVisual=with_visual,
            format=format,
            jpegQuality=jpeg_quality,
            dpi=dpi,
            renderer=renderer,
            pdfToImage=pdf_to_image,
            allowNetworkReferences=allow_network_references,
            showMarkup=show_markup,
        )
        if output_dir is not None:
            params["outputDir"] = self._astra._resolve(output_dir)
        return self._call("visual_inspect", params, timeout=600.0)

    def import_file(
        self,
        path: str,
        *,
        allowed_dir: Optional[str] = None,
        style_guide: Optional[str] = None,
        dollar_math: Optional[bool] = None,
        body: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Reads the Markdown file ``path`` into the document, as :meth:`compose` does for a string (the tool ``import_document``). ``allowed_dir`` is the
        folder of the images that the file names."""
        params: Dict[str, Any] = {"path": self._astra._resolve(path), **_given(styleGuide=style_guide, dollarMath=dollar_math, body=body)}
        if allowed_dir is not None:
            params["allowedDir"] = self._astra._resolve(allowed_dir)
        return self._call("import_document", params)

    def describe_operation(self, action: str) -> Dict[str, Any]:
        """The fields, operations and examples of one action of :meth:`batch` (the tool ``describe_operation``)."""
        return self._astra.describe_operation(action)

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
