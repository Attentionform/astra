"""``Astra``: the entry point. It owns one or more ASTra processes and opens documents in them."""
from __future__ import annotations

import itertools
import os
import shutil
import tempfile
import threading
from typing import Any, Dict, List, Optional, Sequence

from .document import Document
from .errors import AstraError, error_from_body, SandboxError, SessionError, ValidationError, snake_keys
from .worker import DEFAULT_TIMEOUT, WorkerClient


def _is_template_file(value: str) -> bool:
    """Whether ``template`` names a file: a Word file or a Markdown template by its ending, or anything that holds a path separator."""
    return value.lower().endswith((".docx", ".dotx", ".docm", ".dotm", ".md", ".markdown")) or "/" in value or "\\" in value


class Astra:
    """Runs ASTra for a program.

    ``roots`` are the folders that documents may be read from and written to (the current folder when none is given); a private scratch folder is
    always added. With ``roots=[]`` no host folder is used: documents are created in memory (``create``) or from bytes (``open_bytes``) and read back with
    ``to_bytes``, and ``agent_tools`` offers no tool that names a file. ``workers`` is the number of ASTra processes: a document lives in the process that opened it, and opening takes the processes in turn.
Each process keeps at most ``max_documents`` documents open (default 10) of ``max_memory_mb`` in all (default 200). When it is full, opening a
document closes the oldest one that has no unsaved edits (its session id then gives ``SessionError``); when none can be closed, the open raises
``AstraError`` E_QUOTA.

    >>> with Astra() as astra:                         # doctest: +SKIP
    ...     with astra.open("report.docx") as doc:
    ...         doc.replace_text("Q3", "Q4")
    ...         doc.save()
    """

    def __init__(
        self,
        *,
        roots: Optional[Sequence[str]] = None,
        command: Optional[Sequence[str]] = None,
        author: Optional[str] = None,
        workers: int = 1,
        timeout: float = DEFAULT_TIMEOUT,
        restart: bool = True,
        env: Optional[Dict[str, str]] = None,
        max_documents: Optional[int] = None,
        max_memory_mb: Optional[int] = None,
    ) -> None:
        if workers < 1:
            raise ValueError("workers must be at least 1")
        self.author = author
        self.timeout = timeout
        # No roots given means the current folder. An empty list means no host folders at all: documents live in memory (see open_bytes), and the
        # model's tools name no file.
        self.roots = [os.path.realpath(r) for r in ([os.getcwd()] if roots is None else roots)]
        self._scratch_dir = os.path.realpath(tempfile.mkdtemp(prefix="astra-py-"))
        merged = {**(env or {})}
        if author:
            merged.setdefault("ASTRA_AUTHOR", author)
        self._workers: List[WorkerClient] = [
            WorkerClient(
                command=command,
                roots=[*self.roots, self._scratch_dir],
                env=merged or None,
                restart=restart,
                max_documents=max_documents,
                max_memory_mb=max_memory_mb,
            )
            for _ in range(workers)
        ]
        self._turn = itertools.count()
        self._files = itertools.count()
        self._lock = threading.Lock()
        self._closed = False

    # -- documents -------------------------------------------------------------------------------

    def _next_worker(self) -> WorkerClient:
        with self._lock:
            if self._closed:
                raise SessionError("E_STATE", "Astra is closed.", "Create a new Astra.")
            return self._workers[next(self._turn) % len(self._workers)]

    def _scratch(self) -> str:
        return self._scratch_dir

    def _resolve(self, path: str) -> str:
        if not self.roots:
            raise SandboxError("E_SANDBOX", "This Astra has no folders (roots=[]), so a document cannot be read from or written to a path.", "Use open_bytes(data) and doc.to_bytes(), or give Astra(roots=[...]).")
        return os.path.abspath(os.fspath(path))

    def open(self, path: "str | os.PathLike[str]", *, author: Optional[str] = None, allow_macros: bool = False, strip_macros: bool = False) -> Document:
        """Opens a ``.docx`` file and returns a :class:`Document`."""
        worker = self._next_worker()
        params: Dict[str, Any] = {"path": self._resolve(os.fspath(path))}
        if author or self.author:
            params["author"] = author or self.author
        if allow_macros:
            params["allowMacros"] = True
        if strip_macros:
            params["stripMacros"] = True
        result = worker.call("open_document", params, timeout=self.timeout)
        return Document(self, worker, str(result["sessionId"]), params["path"], worker.generation)

    def open_bytes(self, data: "bytes | bytearray | memoryview", *, author: Optional[str] = None, strip_macros: bool = False) -> Document:
        """Opens a ``.docx`` that is held in memory (the bytes of an upload, a database row or a response). The document has no file, so ``save()``
        needs a path (when there are roots) and ``to_bytes()`` gives it back. Needs no ``roots``."""
        raw = bytes(data)
        if not raw:
            raise ValidationError("E_VALIDATION", "The bytes are empty.", "Pass the bytes of a .docx file.")
        # The bytes pass through a private file in the scratch folder, deleted as soon as the program has read it: the document then lives in
        # memory only, with no history, and no other folder is touched.
        staged = os.path.join(self._scratch_dir, f"open-{next(self._files)}.docx")
        worker = self._next_worker()
        params: Dict[str, Any] = {"path": staged}
        if author or self.author:
            params["author"] = author or self.author
        if strip_macros:
            params["stripMacros"] = True
        try:
            with open(staged, "wb") as handle:
                handle.write(raw)
            result = worker.call("open_bytes", params, timeout=self.timeout)
        finally:
            try:
                os.unlink(staged)
            except OSError:
                pass
        return Document(self, worker, str(result["sessionId"]), None, worker.generation)

    def create(
        self,
        *,
        template: Optional[str] = None,
        markdown: Optional[str] = None,
        path: "Optional[str | os.PathLike[str]]" = None,
        page: Optional[Dict[str, Any]] = None,
        style_guide: Optional[str] = None,
        strip_macros: bool = False,
        variables: Optional[Dict[str, str]] = None,
    ) -> Document:
        """Makes a new document from a template (``blank`` by default), optionally filled from Markdown, and opens it.

        ``template`` is a built-in name or the path of a Word file (``.docx``, ``.dotx``, ``.docm``, ``.dotm``) inside an allowed folder: the new
        document keeps the styles, margins and headers of the file, Markdown is appended after its content, and the file is only read. A file with
        macros is refused unless ``strip_macros=True`` removes them (a document that keeps macros is a ``.docm``, which this library does not write).

        ``template`` may also be a Markdown template (``.md``): its front matter names what it is built on and the defaults of its variables, its body
        uses them as ``{{name}}``, and ``variables`` gives their values. A variable without a value is left as a placeholder; ``compose_result`` lists
        what is left in ``placeholders_remaining``. Such a template brings its own Markdown, so ``markdown`` is not given with it.

        ``page`` is ``{"size": "A4", "orientation": "landscape", "margins": "20mm"}``. ``style_guide`` is a bundled guide name
        (``corporate``, ``legal``, ``technical`` or ``default``) or the path of a guide ``.md`` file: the document takes the fonts, widow
        control and margin that the guide sets, and later edits and ``compose`` calls follow the guide. A ``page`` margin you give wins over
        the margin of the guide. Without ``path`` the document is in memory until :meth:`Document.save` is given a place (or
        :meth:`Document.to_bytes` reads it).
        """
        if markdown and template and template.lower().endswith((".md", ".markdown")):
            raise ValueError("a Markdown template brings its own Markdown: leave markdown out, and compose more into the document afterwards")
        outline = template is not None and template.lower().endswith((".md", ".markdown"))
        if outline and markdown:
            raise ValueError("a Markdown template brings its own Markdown: leave markdown out, and compose more into the document afterwards")
        worker = self._next_worker()
        existed = path is not None and os.path.exists(self._resolve(os.fspath(path)))
        target = self._resolve(os.fspath(path)) if path is not None else None
        params: Dict[str, Any] = {} if target is None else {"outPath": target}
        if page:
            params["page"] = page
        if template:
            params["template"] = self._resolve(template) if _is_template_file(template) else template
        if strip_macros:
            params["stripMacros"] = True
        if variables:
            params["variables"] = variables
        if style_guide:
            params["styleGuide"] = style_guide
        if self.author:
            params["author"] = self.author
        result = worker.call("new_document", params, timeout=self.timeout)
        document = Document(self, worker, str(result["sessionId"]), target, worker.generation)
        if outline:
            made = snake_keys(result)
            document.compose_result = {key: made[key] for key in ("placeholders_remaining", "warnings") if key in made}
        if markdown:
            try:
                document.compose_result = document.compose(markdown)
            except AstraError:
                document.close()
                # A file that this call made must not stay behind when the Markdown is refused.
                if path is not None and not existed:
                    try:
                        os.unlink(target)
                    except OSError:
                        pass
                raise
        return document

    def describe_operation(self, action: str) -> Dict[str, Any]:
        """The fields, operations and examples of one action of :meth:`Document.batch` (the tool ``describe_operation``). It needs no document."""
        result = self._next_worker().call("describe_operation", {"action": action}, timeout=self.timeout)
        if isinstance(result, dict) and result.get("ok") is False:
            raise error_from_body(result)
        return result

    def latex_to_omml(self, latex: str, *, display: bool = False) -> str:
        """The Word math (OMML, as XML text) of a LaTeX formula, without a document: an ``m:oMath``, or an ``m:oMathPara`` with ``display``.

        To put a formula into a document use the ``equation`` operation; this is for code that writes OOXML of its own.
        """
        result = self._next_worker().call("latex_to_omml", {"latex": latex, "display": display}, timeout=self.timeout)
        return result["omml"]

    def agent_tools(self, profile: str = "edit") -> "AgentTools":
        """The tools for an AI agent: JSON schemas for Anthropic and OpenAI, and a dispatcher that runs a call. See :class:`AgentTools`."""
        from .agent import AgentTools

        return AgentTools(self, profile)

    # -- end -------------------------------------------------------------------------------------

    def close(self) -> None:
        """Ends the ASTra processes (open documents are closed) and deletes the scratch folder."""
        with self._lock:
            if self._closed:
                return
            self._closed = True
        for worker in self._workers:
            worker.close()
        shutil.rmtree(self._scratch_dir, ignore_errors=True)

    def __enter__(self) -> "Astra":
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()





