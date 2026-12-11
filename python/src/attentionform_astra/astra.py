"""``Astra``: the entry point. It owns one or more ASTra processes and opens documents in them."""
from __future__ import annotations

import itertools
import os
import shutil
import tempfile
import threading
from typing import Any, Dict, List, Optional, Sequence

from .document import Document
from .errors import AstraError
from .worker import DEFAULT_TIMEOUT, WorkerClient


class Astra:
    """Runs ASTra for a program.

    ``roots`` are the folders that documents may be read from and written to (the current folder when none is given); a private scratch folder is
    always added. ``workers`` is the number of ASTra processes: a document lives in the process that opened it, and opening takes the processes in turn.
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
        roots: Sequence[str] = (),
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
        self.roots = [os.path.realpath(r) for r in (roots or [os.getcwd()])]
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
                raise AstraError("E_STATE", "Astra is closed.", "Create a new Astra.")
            return self._workers[next(self._turn) % len(self._workers)]

    def _scratch(self) -> str:
        return self._scratch_dir

    def _resolve(self, path: str) -> str:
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

    def create(self, *, template: Optional[str] = None, markdown: Optional[str] = None, path: "Optional[str | os.PathLike[str]]" = None) -> Document:
        """Makes a new document from a template (``blank`` by default), optionally filled from Markdown, and opens it.

        Without ``path`` the file lives in the scratch folder until :meth:`Document.save` is given a place.
        """
        worker = self._next_worker()
        existed = path is not None and os.path.exists(self._resolve(os.fspath(path)))
        target = self._resolve(os.fspath(path)) if path is not None else os.path.join(self._scratch_dir, f"new-{next(self._files)}.docx")
        params: Dict[str, Any] = {"outPath": target}
        if template:
            params["template"] = template
        if self.author:
            params["author"] = self.author
        result = worker.call("new_document", params, timeout=self.timeout)
        document = Document(self, worker, str(result["sessionId"]), target if path is not None else None, worker.generation)
        if markdown:
            try:
                document.compose(markdown)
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





