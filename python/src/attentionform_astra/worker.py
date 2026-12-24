"""A long-lived ASTra process and the worker protocol (``docs/worker-protocol.md``): one JSON object per line in each direction."""
from __future__ import annotations

import collections
import concurrent.futures
import itertools
import json
import os
import subprocess
import threading
from typing import Any, Dict, List, Optional, Sequence

from ._binary import bundled_validator_env, find_command
from .errors import AstraError, WorkerCrashed, WorkerStartError, WorkerTimeout, error_from_body, SessionError, in_library_words

PROTOCOL = 1
DEFAULT_TIMEOUT = 120.0


class WorkerClient:
    """One ASTra process. Thread safe: any thread may call ``submit`` or ``call``; requests for one document run in order inside the process.

    When the process ends, every waiting request fails with :class:`WorkerCrashed`. The next request starts a new process (``restart=True``,
    the default); documents that were open in the old process are gone, and their calls raise a ``SessionError`` that says so.
    """

    def __init__(
        self,
        *,
        command: Optional[Sequence[str]] = None,
        roots: Sequence[str] = (),
        env: Optional[Dict[str, str]] = None,
        restart: bool = True,
        start_timeout: float = 60.0,
        max_documents: Optional[int] = None,
        max_memory_mb: Optional[int] = None,
    ) -> None:
        for name, value in (("max_documents", max_documents), ("max_memory_mb", max_memory_mb)):
            if value is not None and (not isinstance(value, int) or isinstance(value, bool) or value < 1):
                raise ValueError(f"{name} must be a whole number above 0")
        self._limits = [*(["--max-documents", str(max_documents)] if max_documents else []), *(["--max-memory-mb", str(max_memory_mb)] if max_memory_mb else [])]
        self._command = find_command(command)
        self._roots = [os.path.abspath(r) for r in roots]
        self._env = env
        self._restart = restart
        self._start_timeout = start_timeout
        #: Seconds that the client waits beyond a request's time limit for the process's own answer.
        self.margin = 10.0
        self._lock = threading.Lock()
        self._write_lock = threading.Lock()
        self._ids = itertools.count(1)
        self._pending: Dict[str, concurrent.futures.Future] = {}
        self._proc: Optional[subprocess.Popen] = None
        self._stderr_tail: "collections.deque[str]" = collections.deque(maxlen=20)
        self._generation = 0
        self._closed = False
        self.tools: List[str] = []
        self.version: Optional[str] = None

    # -- process ---------------------------------------------------------------------------------

    @property
    def alive(self) -> bool:
        """True while an ASTra process is running for this client."""
        return self._proc is not None and self._proc.poll() is None

    @property
    def closed(self) -> bool:
        return self._closed

    @property
    def generation(self) -> int:
        """Counts the processes started so far. A document remembers the generation that opened it."""
        return self._generation

    def _start_locked(self) -> None:
        # --show-paths: errors name real paths, for the developer; AgentTools redacts them for a model itself.
        argv = [*self._command, "--stdio-worker", "--show-paths", *self._limits]
        for root in self._roots:
            argv += ["--allowed-dir", root]
        # The folders are the ones the program passes as roots. The variable that widens a server does not widen the SDK (or what its agent tools reach).
        inherited = {name: value for name, value in os.environ.items() if name != "ASTRA_EXTRA_DOC_ROOTS"}
        env = bundled_validator_env(argv[0], {**inherited, **(self._env or {})})
        self._stderr_tail.clear()
        try:
            proc = subprocess.Popen(argv, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, bufsize=0)
        except OSError as err:
            raise WorkerStartError("E_IO", f"Cannot start {argv[0]}: {err}", "Check that the astra program exists and can run.") from err
        assert proc.stdout is not None and proc.stderr is not None
        errors = threading.Thread(target=self._drain_stderr, args=(proc.stderr,), name="astra-worker-stderr", daemon=True)
        errors.start()
        # A process that never says ready must not hold this client for ever: kill it when the start time is up, which ends the read below.
        watchdog = threading.Timer(self._start_timeout, proc.kill)
        watchdog.daemon = True
        watchdog.start()
        try:
            first = proc.stdout.readline()
        finally:
            watchdog.cancel()
        try:
            ready = json.loads(first) if first else None
        except ValueError:
            ready = None
        if not isinstance(ready, dict) or ready.get("type") != "ready":
            proc.kill()
            proc.wait()
            raise WorkerStartError("E_IO", f"The astra process did not say ready within {self._start_timeout:g} s.{self._stderr_note()}", "Run `astra --stdio-worker` by hand to see what it prints.")
        if ready.get("protocol") != PROTOCOL:
            proc.kill()
            proc.wait()
            raise WorkerStartError("E_VERSION", f"The astra program speaks worker protocol {ready.get('protocol')}; this package speaks {PROTOCOL}.", "Install matching versions of the program and the package.")
        self.tools = list(ready.get("tools") or [])
        self.version = ready.get("version")
        self._proc = proc
        self._generation += 1
        thread = threading.Thread(target=self._read_loop, args=(proc, self._generation, errors), name="astra-worker-reader", daemon=True)
        thread.start()

    def _drain_stderr(self, stream: Any) -> None:
        """Keeps the last lines of the process's error output, so a crash can say why. The pipe must be read or the process would block on it."""
        try:
            for raw in iter(stream.readline, b""):
                self._stderr_tail.append(raw.decode("utf-8", "replace").rstrip())
        except (OSError, ValueError):
            pass

    def _stderr_note(self) -> str:
        tail = [line for line in self._stderr_tail if line]
        return f" It printed: {' | '.join(tail[-5:])[:600]}" if tail else ""

    def _read_loop(self, proc: subprocess.Popen, generation: int, errors: threading.Thread) -> None:
        assert proc.stdout is not None
        try:
            for raw in iter(proc.stdout.readline, b""):
                try:
                    message = json.loads(raw)
                except ValueError:
                    continue
                if isinstance(message, dict) and message.get("type") == "response":
                    self._deliver(message)
        finally:
            code = proc.wait()
            # What the process last wrote says why it ended: let the thread that reads it finish before the message is built.
            errors.join(timeout=2.0)
            with self._lock:
                if self._proc is proc:
                    self._proc = None
                # Only the requests that went to this process: a call that came after it died has started the next one.
                orphans = [(key, future) for key, future in self._pending.items() if future._astra_generation == generation]  # type: ignore[attr-defined]
                for key, _future in orphans:
                    del self._pending[key]
            for _id, future in orphans:
                if not future.done():
                    future.set_exception(
                        WorkerCrashed(
                            "E_CRASHED",
                            f"The astra process ended (exit code {code}) before it answered. Documents open in it, and their unsaved edits, are gone.{self._stderr_note()}",
                            "Open the document again and repeat the work that was not saved.",
                            maybe_applied=True,
                        )
                    )

    def _deliver(self, message: Dict[str, Any]) -> None:
        with self._lock:
            future = self._pending.pop(str(message.get("id")), None)
        if future is None or future.done():
            return
        if message.get("ok") is True:
            if "resultPath" in message:
                path = message["resultPath"]
                try:
                    with open(path, "rb") as handle:
                        result = json.loads(handle.read())
                    os.unlink(path)
                except (OSError, ValueError) as err:
                    future.set_exception(AstraError("E_IO", f"The result file {path} could not be read: {err}"))
                    return
                future.set_result(result)
            else:
                future.set_result(message.get("result"))
        else:
            future.set_exception(error_from_body(message.get("error") or {}))

    # -- requests --------------------------------------------------------------------------------

    def submit(
        self, method: str, params: Optional[Dict[str, Any]] = None, *, timeout: Optional[float] = DEFAULT_TIMEOUT, only_roots: Optional[Sequence[str]] = None
    ) -> "concurrent.futures.Future[Any]":
        """Sends a request and returns a future for its result. The worker also gets the time limit, and answers ``E_TIMEOUT`` itself."""
        future: concurrent.futures.Future = concurrent.futures.Future()
        with self._lock:
            if self._closed:
                raise SessionError("E_STATE", "The client is closed.", "Create a new Astra.")
            # A process can be gone before the reader has seen it go; a request must not be written to it.
            if self._proc is None or self._proc.poll() is not None:
                if self._generation > 0 and not self._restart:
                    raise WorkerCrashed("E_CRASHED", "The astra process ended and restart is off.", "Create a new Astra.")
                self._start_locked()
            proc = self._proc
            request_id = str(next(self._ids))
            future._astra_generation = self._generation  # type: ignore[attr-defined]
            self._pending[request_id] = future
        line: Dict[str, Any] = {"id": request_id, "method": method, "params": params or {}}
        if timeout is not None:
            line["timeoutMs"] = int(timeout * 1000)
        if only_roots is not None:
            line["onlyRoots"] = list(only_roots)
        data = (json.dumps(line, separators=(",", ":")) + "\n").encode("utf-8")
        try:
            assert proc is not None and proc.stdin is not None
            with self._write_lock:
                proc.stdin.write(data)
        except (OSError, ValueError, AssertionError):
            with self._lock:
                self._pending.pop(request_id, None)
            if not future.done():
                future.set_exception(WorkerCrashed("E_CRASHED", "The astra process ended before the request was sent.", "Repeat the request; open documents again.", maybe_applied=False))
        future._astra_id = request_id  # type: ignore[attr-defined]
        return future

    def call(self, method: str, params: Optional[Dict[str, Any]] = None, *, timeout: Optional[float] = DEFAULT_TIMEOUT, only_roots: Optional[Sequence[str]] = None) -> Any:
        """Sends a request and waits for its result, or raises the error. The wait has a small margin over ``timeout`` so the worker's own answer arrives first."""
        future = self.submit(method, params, timeout=timeout, only_roots=only_roots)
        try:
            return future.result(None if timeout is None else timeout + self.margin)
        except AstraError as err:
            # `only_roots` marks an agent's call, which keeps the tool names; the program's own calls speak of its methods.
            if only_roots is None:
                raise in_library_words(err) from None
            raise
        except concurrent.futures.TimeoutError:
            self.cancel(future)
            with self._lock:
                self._pending.pop(getattr(future, "_astra_id", ""), None)
            raise WorkerTimeout("E_TIMEOUT", f"No answer to {method} within {timeout} s.", "The work may still complete: read the document before you repeat an edit.", maybe_applied=True) from None

    def cancel(self, future: "concurrent.futures.Future[Any]") -> None:
        """Asks the process to stop a request that has not finished. Work that already started cannot be stopped midway."""
        request_id = getattr(future, "_astra_id", None)
        if request_id is None or future.done():
            return
        try:
            self.submit("cancel", {"id": request_id}, timeout=5.0)
        except AstraError:
            pass

    def ping(self) -> bool:
        return bool(self.call("ping", timeout=10.0).get("pong"))

    # -- end -------------------------------------------------------------------------------------

    def close(self, *, grace: float = 10.0) -> None:
        """Ends the process: asks it to close the documents and exit, and kills it when it does not."""
        with self._lock:
            if self._closed:
                return
            self._closed = True
            proc = self._proc
        if proc is None:
            return
        try:
            assert proc.stdin is not None
            with self._write_lock:
                proc.stdin.write(b'{"id":"bye","method":"shutdown"}\n')
                proc.stdin.close()
        except (OSError, ValueError):
            pass
        try:
            proc.wait(grace)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()

    def __enter__(self) -> "WorkerClient":
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    def __del__(self) -> None:  # pragma: no cover - best effort
        try:
            self.close(grace=1.0)
        except Exception:
            pass
