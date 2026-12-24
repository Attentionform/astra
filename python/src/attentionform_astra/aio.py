"""The ``asyncio`` interface: the same calls, awaited. The work runs in the ASTra process on a thread of the event loop's executor. A task that is cancelled stops waiting; a request that the process already started still finishes there."""
from __future__ import annotations

import asyncio
import functools
from typing import Any, Callable, Dict, List, Optional, Sequence, TypeVar, Tuple

from .astra import Astra
from .document import Document, Operation, _deletes, _heading, _paragraph, _replace, _replace_text, _table, _wire

T = TypeVar("T")


class AsyncTransaction:
    """``async with doc.transaction() as tx:`` collects edits (building them does not wait) and applies them as one atomic batch when the block ends without an error."""

    def __init__(self, document: "AsyncDocument", options: Dict[str, Any]) -> None:
        self._document = document
        self._options = options
        _wire(options)
        self.operations: List[Operation] = []
        self.result: Optional[Dict[str, Any]] = None

    def add(self, *operations: Operation) -> "AsyncTransaction":
        self.operations.extend(operations)
        return self

    def replace(self, target: str, text: str, **options: Any) -> "AsyncTransaction":
        return self.add(_replace(target, text, _wire(options)))

    def replace_text(self, find: str, text: str, *, target: str = "document", **options: Any) -> "AsyncTransaction":
        return self.add(_replace_text(find, text, target, _wire(options)))

    def add_paragraph(self, text: str, **options: Any) -> "AsyncTransaction":
        return self.add(_paragraph(text, _wire(options)))

    def add_heading(self, text: str, *, level: int = 1, **options: Any) -> "AsyncTransaction":
        return self.add(_heading(text, level, _wire(options)))

    def table(self, rows: Sequence[Sequence[str]], **options: Any) -> "AsyncTransaction":
        return self.add(_table(rows, _wire(options)))

    def delete(self, *targets: str) -> "AsyncTransaction":
        return self.add(*_deletes(targets))

    async def __aenter__(self) -> "AsyncTransaction":
        return self

    async def __aexit__(self, exc_type: Any, exc: Any, tb: Any) -> bool:
        if exc_type is None and self.operations:
            self.result = await self._document.batch(self.operations, **self._options)
        return False


class AsyncDocument:
    """A :class:`Document` whose calls are coroutines. Edits to one document still run one after the other inside the process."""

    def __init__(self, document: Document) -> None:
        self._document = document

    @property
    def session_id(self) -> str:
        return self._document.session_id

    @property
    def path(self) -> Optional[str]:
        return self._document.path

    @property
    def closed(self) -> bool:
        return self._document.closed

    @property
    def compose_result(self) -> Optional[Dict[str, Any]]:
        """The result of the Markdown conversion that :meth:`AsyncAstra.create` ran when it was given ``markdown``; see :attr:`Document.compose_result`."""
        return self._document.compose_result

    async def _run(self, fn: Callable[..., T], *args: Any, **kwargs: Any) -> T:
        loop = asyncio.get_running_loop()
        return await loop.run_in_executor(None, functools.partial(fn, *args, **kwargs))

    async def call(self, tool: str, **params: Any) -> Dict[str, Any]:
        return await self._run(self._document.call, tool, **params)

    async def inspect(self, fidelity: str = "compact", **options: Any) -> str:
        return await self._run(self._document.inspect, fidelity, **options)

    async def read(self, fidelity: str = "compact", **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.read, fidelity, **options)

    async def list_revisions(self, **options: Any) -> Any:
        return await self._run(self._document.list_revisions, **options)

    async def list_comments(self, **options: Any) -> Any:
        return await self._run(self._document.list_comments, **options)

    async def search(self, query: str, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.search, query, **options)

    async def batch(self, operations: Sequence[Operation], **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.batch, operations, **options)

    async def replace(self, target: str, text: str, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.replace, target, text, **options)

    async def replace_text(self, find: str, text: str, *, target: str = "document", **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.replace_text, find, text, target=target, **options)

    async def add_paragraph(self, text: str, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.add_paragraph, text, **options)

    async def add_heading(self, text: str, *, level: int = 1, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.add_heading, text, level=level, **options)

    async def table(self, rows: Sequence[Sequence[str]], **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.table, rows, **options)

    async def delete(self, *targets: str) -> Dict[str, Any]:
        return await self._run(self._document.delete, *targets)

    async def compose(self, markdown: str, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.compose, markdown, **options)

    def transaction(self, **options: Any) -> AsyncTransaction:
        """``async with doc.transaction() as tx: ...``: one atomic batch, sent when the block ends."""
        return AsyncTransaction(self, options)

    async def validate(self) -> Dict[str, Any]:
        return await self._run(self._document.validate)

    async def save(self, path: Optional[str] = None, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.save, path, **options)

    async def to_bytes(self) -> bytes:
        return await self._run(self._document.to_bytes)

    async def to_pdf(self, path: str, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.to_pdf, path, **options)

    async def to_pdf_bytes(self, **options: Any) -> bytes:
        return await self._run(self._document.to_pdf_bytes, **options)

    async def sanitize(self, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.sanitize, **options)

    async def sanitized_copy(self, **options: Any) -> Tuple[bytes, Dict[str, Any]]:
        return await self._run(self._document.sanitized_copy, **options)

    async def normalize(self) -> Dict[str, Any]:
        return await self._run(self._document.normalize)

    async def stats(self) -> Dict[str, Any]:
        return await self._run(self._document.stats)

    async def to_markdown(self, **options: Any) -> str:
        return await self._run(self._document.to_markdown, **options)

    async def to_html(self, **options: Any) -> str:
        return await self._run(self._document.to_html, **options)

    async def export(self, format: str, *, out_path: Optional[str] = None, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.export, format, out_path=out_path, **options)

    async def history(self, *, limit: Optional[int] = None, offset: Optional[int] = None) -> Dict[str, Any]:
        return await self._run(self._document.history, limit=limit, offset=offset)

    async def preview_revert(self, *, steps: Optional[int] = None, commit_id: Optional[str] = None) -> Dict[str, Any]:
        return await self._run(self._document.preview_revert, steps=steps, commit_id=commit_id)

    async def revert(self, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.revert, **options)

    async def redo(self, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.redo, **options)

    async def export_original(self, path: str, *, overwrite: Optional[bool] = None) -> Dict[str, Any]:
        return await self._run(self._document.export_original, path, overwrite=overwrite)

    async def restore_original(self, *, discard: Optional[bool] = None) -> Dict[str, Any]:
        return await self._run(self._document.restore_original, discard=discard)

    async def visual_inspect(self, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.visual_inspect, **options)

    async def import_file(self, path: str, **options: Any) -> Dict[str, Any]:
        return await self._run(self._document.import_file, path, **options)

    async def describe_operation(self, action: str) -> Dict[str, Any]:
        return await self._run(self._document.describe_operation, action)

    async def close(self) -> None:
        await self._run(self._document.close)

    async def __aenter__(self) -> "AsyncDocument":
        return self

    async def __aexit__(self, *exc: object) -> None:
        await self.close()


class AsyncAstra:
    """The asynchronous entry point: ``async with AsyncAstra() as astra: doc = await astra.open("a.docx")``."""

    def __init__(self, **options: Any) -> None:
        self._astra = Astra(**options)

    @property
    def sync(self) -> Astra:
        """The synchronous :class:`Astra` underneath (for ``agent_tools()``, whose ``call`` blocks)."""
        return self._astra

    async def open(self, path: str, **options: Any) -> AsyncDocument:
        loop = asyncio.get_running_loop()
        document = await loop.run_in_executor(None, functools.partial(self._astra.open, path, **options))
        return AsyncDocument(document)

    async def open_bytes(self, data: bytes, **options: Any) -> AsyncDocument:
        loop = asyncio.get_running_loop()
        document = await loop.run_in_executor(None, functools.partial(self._astra.open_bytes, data, **options))
        return AsyncDocument(document)

    async def create(self, **options: Any) -> AsyncDocument:
        loop = asyncio.get_running_loop()
        document = await loop.run_in_executor(None, functools.partial(self._astra.create, **options))
        return AsyncDocument(document)

    async def describe_operation(self, action: str) -> Dict[str, Any]:
        return await asyncio.get_running_loop().run_in_executor(None, self._astra.describe_operation, action)

    async def latex_to_omml(self, latex: str, *, display: bool = False) -> str:
        loop = asyncio.get_running_loop()
        return await loop.run_in_executor(None, functools.partial(self._astra.latex_to_omml, latex, display=display))

    async def close(self) -> None:
        await asyncio.get_running_loop().run_in_executor(None, self._astra.close)

    async def __aenter__(self) -> "AsyncAstra":
        return self

    async def __aexit__(self, *exc: object) -> None:
        await self.close()
