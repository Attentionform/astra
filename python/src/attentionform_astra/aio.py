"""The ``asyncio`` interface: the same calls, awaited. The work runs in the ASTra process on a thread of the event loop's executor. A task that is cancelled stops waiting; a request that the process already started still finishes there."""
from __future__ import annotations

import asyncio
import functools
from typing import Any, Dict, Optional, Sequence

from .astra import Astra
from .document import Document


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

    async def _run(self, name: str, *args: Any, **kwargs: Any) -> Any:
        method = getattr(self._document, name)
        loop = asyncio.get_running_loop()
        return await loop.run_in_executor(None, functools.partial(method, *args, **kwargs))

    def __getattr__(self, name: str) -> Any:
        target = getattr(self._document, name)
        if not callable(target):
            return target

        async def call(*args: Any, **kwargs: Any) -> Any:
            return await self._run(name, *args, **kwargs)

        return call

    async def __aenter__(self) -> "AsyncDocument":
        return self

    async def __aexit__(self, *exc: object) -> None:
        await self._run("close")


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

    async def create(self, **options: Any) -> AsyncDocument:
        loop = asyncio.get_running_loop()
        document = await loop.run_in_executor(None, functools.partial(self._astra.create, **options))
        return AsyncDocument(document)

    async def close(self) -> None:
        await asyncio.get_running_loop().run_in_executor(None, self._astra.close)

    async def __aenter__(self) -> "AsyncAstra":
        return self

    async def __aexit__(self, *exc: object) -> None:
        await self.close()
