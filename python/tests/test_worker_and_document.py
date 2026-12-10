import asyncio
import json
import threading
import time

import pytest

from attentionform_astra import (
    Astra, AsyncAstra, AstraError, BatchError, SandboxError, SessionError, ValidationError, WorkerClient, WorkerCrashed, WorkerStartError, WorkerTimeout,
)


def texts(doc):
    return [line.split(" | ")[5].strip() for line in doc.inspect().splitlines() if " | " in line and line.split(" | ")[1].strip().isdigit()]


def test_a_whole_job_with_typed_helpers(astra):
    doc = astra.create(markdown="# Report\n\nQ3 revenue grew.\n")
    doc.replace_text("Q3", "Q4")
    doc.add_heading("Summary", level=2)
    doc.table([["a", "b"], ["1", "2"]], headers=["x", "y"])
    assert "Q4 revenue grew." in texts(doc)
    assert doc.search("Q4")["total"] == 1
    target = astra.work / "out.docx"
    assert doc.save(str(target))["ok"] is True
    assert doc.validate()["validation"]["valid"] is True
    assert target.read_bytes()[:2] == b"PK" and doc.to_bytes()[:2] == b"PK"
    doc.close()
    with astra.open(target) as again:
        assert "Q4 revenue grew." in texts(again)
        assert "Q4 revenue grew." in again.to_markdown()


def test_a_failed_batch_is_atomic_and_typed(astra):
    doc = astra.create(markdown="Alpha\n")
    before = texts(doc)
    with pytest.raises(BatchError) as caught:
        doc.batch([{"action": "insert", "type": "paragraph", "anchor": "end", "text": "kept?"}, {"action": "replace", "target": "no-such-node", "text": "x"}])
    assert caught.value.code == "E_VALIDATION" and caught.value.remedy
    assert texts(doc) == before
    with pytest.raises(ValidationError):
        doc.add_heading("x", level=12)


def test_transaction_applies_once_and_nothing_after_an_error(astra):
    doc = astra.create(markdown="Alpha\n")
    with doc.transaction() as tx:
        tx.add_paragraph("one").add_paragraph("two")
    assert texts(doc)[-2:] == ["one", "two"]
    before = texts(doc)
    with pytest.raises(RuntimeError):
        with doc.transaction() as tx:
            tx.add_paragraph("never")
            raise RuntimeError("stop")
    assert texts(doc) == before
    with pytest.raises(BatchError):
        with doc.transaction() as tx:
            tx.add_paragraph("also never")
            tx.replace("missing", "x")
    assert texts(doc) == before


def test_paths_outside_the_roots_are_refused(astra, tmp_path_factory):
    outside = tmp_path_factory.mktemp("outside") / "x.docx"
    outside.write_bytes(b"PK")
    with pytest.raises(SandboxError):
        astra.open(outside)


def test_many_threads_share_one_process(astra):
    doc = astra.create(markdown="Start\n")
    errors = []

    def add(n):
        try:
            doc.add_paragraph(f"thread {n}")
        except Exception as err:  # pragma: no cover
            errors.append(err)

    threads = [threading.Thread(target=add, args=(n,)) for n in range(16)]
    [t.start() for t in threads]
    [t.join() for t in threads]
    assert not errors
    assert sorted(t for t in texts(doc) if t.startswith("thread")) == sorted(f"thread {n}" for n in range(16))


def test_two_workers_keep_their_documents_apart(command, tmp_path):
    with Astra(roots=[str(tmp_path)], command=command, workers=2) as astra:
        a, b = astra.create(markdown="A\n"), astra.create(markdown="B\n")
        assert a._worker is not b._worker
        a.add_paragraph("only a")
        assert "only a" not in texts(b)


def test_a_crash_fails_the_waiting_call_and_the_next_call_starts_again(astra):
    doc = astra.create(markdown="Unsaved\n")
    doc.add_paragraph("unsaved edit")
    worker = doc._worker
    worker._proc.kill()
    deadline = time.time() + 10
    while worker._proc is not None and time.time() < deadline:
        time.sleep(0.05)
    with pytest.raises(SessionError) as lost:
        doc.inspect()
    assert "unsaved edits are gone" in lost.value.message or "gone" in lost.value.message
    fresh = astra.create(markdown="After crash\n")
    assert "After crash" in texts(fresh)
    assert worker.generation == 2


def test_a_request_in_flight_when_the_process_dies_raises_worker_crashed(command, tmp_path):
    client = WorkerClient(command=command, roots=[str(tmp_path)])
    try:
        client.call("ping")
        future = client.submit("ping")
        client._proc.kill()
        outcome = None
        try:
            future.result(10)
        except WorkerCrashed as err:
            outcome = err
        except Exception:  # the ping may have been answered before the kill: then the next call shows the crash
            pass
        deadline = time.time() + 10
        while client._proc is not None and time.time() < deadline:
            time.sleep(0.05)
        assert client.call("ping")["pong"] is True  # restarted
        assert outcome is None or outcome.maybe_applied is True
    finally:
        client.close()


def test_restart_off_raises_after_a_crash(command, tmp_path):
    client = WorkerClient(command=command, roots=[str(tmp_path)], restart=False)
    try:
        client.call("ping")
        client._proc.kill()
        deadline = time.time() + 10
        while client._proc is not None and time.time() < deadline:
            time.sleep(0.05)
        with pytest.raises(WorkerCrashed):
            client.call("ping")
    finally:
        client.close()


FAKE = r"""
import json, sys, time
print(json.dumps({"type": "ready", "protocol": 1, "server": "fake", "version": "0", "tools": []}), flush=True)
for line in sys.stdin:
    msg = json.loads(line)
    if msg["method"] == "ping":
        print(json.dumps({"type": "response", "id": msg["id"], "ok": True, "result": {"pong": True}}), flush=True)
    elif msg["method"] == "slow":
        time.sleep(msg.get("timeoutMs", 100) / 1000)
        print(json.dumps({"type": "response", "id": msg["id"], "ok": False, "error": {"code": "E_TIMEOUT", "message": "limit", "maybeApplied": True}}), flush=True)
    elif msg["method"] == "shutdown":
        print(json.dumps({"type": "response", "id": msg["id"], "ok": True, "result": {"closing": True}}), flush=True)
        break
    # any other method: no answer, ever
"""


def fake_client(tmp_path):
    import sys

    script = tmp_path / "fake_worker.py"
    script.write_text(FAKE)
    return WorkerClient(command=[sys.executable, str(script)])


def test_the_process_time_limit_is_a_typed_timeout(tmp_path):
    client = fake_client(tmp_path)
    try:
        with pytest.raises(WorkerTimeout) as caught:
            client.call("slow", timeout=0.2)
        assert caught.value.code == "E_TIMEOUT" and caught.value.maybe_applied is True
        assert client.call("ping")["pong"] is True  # the client goes on after a timeout
    finally:
        client.close()


def test_a_process_that_never_answers_is_a_client_timeout_and_the_request_is_cancelled(tmp_path):
    client = fake_client(tmp_path)
    client.margin = 0.2
    try:
        with pytest.raises(WorkerTimeout) as caught:
            client.call("never", timeout=0.2)
        assert caught.value.maybe_applied is True
        assert client.call("ping")["pong"] is True
    finally:
        client.close()


def test_close_ends_the_process_and_a_closed_document_says_so(command, tmp_path):
    astra = Astra(roots=[str(tmp_path)], command=command)
    doc = astra.create(markdown="x\n")
    proc = doc._worker._proc
    astra.close()
    assert proc.poll() is not None
    with pytest.raises(SessionError):
        doc.inspect()
    with pytest.raises(AstraError):
        astra.open(tmp_path / "a.docx")


def test_the_async_interface(command, tmp_path):
    async def job():
        async with AsyncAstra(roots=[str(tmp_path)], command=command) as astra:
            doc = await astra.create(markdown="Async\n")
            await asyncio.gather(*(doc.add_paragraph(f"p{n}") for n in range(5)))
            found = await doc.search("p3")
            assert found["total"] == 1
            await doc.close()

    asyncio.run(job())


def test_agent_tools_schemas_and_dispatch(astra):
    read, edit, full = (astra.agent_tools(p) for p in ("read", "edit", "full"))
    names = lambda t: [d["name"] for d in t.definitions]  # noqa: E731
    assert names(read) == ["close_document", "inspect_document", "open_document", "search_content"]
    assert "execute_batch" in names(edit) and "export_document" not in names(edit) and "export_document" in names(full)
    assert edit.anthropic()[0].keys() == {"name", "description", "input_schema"}
    assert edit.openai()[0]["type"] == "function"
    made = edit.call("new_document", {"outPath": "made.docx"})
    assert made["ok"] is True, made
    sid = made["result"]["sessionId"]
    assert (astra.work / "made.docx").exists()  # a relative path is taken from the first root
    edited = edit.call("execute_batch", {"sessionId": sid, "operations": [{"action": "insert", "type": "paragraph", "anchor": "end", "text": "by the model"}]})
    assert edited["ok"] is True
    bad = edit.call("execute_batch", {"sessionId": sid, "operations": [{"action": "replace", "target": "nope", "text": "x"}]})
    assert bad["ok"] is False and bad["error"]["code"] == "E_VALIDATION" and bad["error"]["remedy"]
    assert edit.call("export_document", {"sessionId": sid, "format": "markdown"})["error"]["code"] == "E_VALIDATION"
    assert read.call("inspect_document", {"sessionId": sid})["error"]["code"] == "E_SESSION"  # another AgentTools does not know this session
    assert json.loads(edit.call_json("close_document", json.dumps({"sessionId": sid})))["ok"] is True
    assert json.loads(edit.call_json("close_document", "{not json"))["ok"] is False
    outside = edit.call("open_document", {"path": "/etc/hostname"})
    assert outside["ok"] is False and outside["error"]["code"] == "E_SANDBOX"


def test_agent_tools_schemas_are_the_ones_of_the_mcp_server():
    import subprocess, sys
    from pathlib import Path

    script = Path(__file__).resolve().parents[1] / "scripts" / "sync_schemas.py"
    done = subprocess.run([sys.executable, str(script), "--check"], capture_output=True, text=True)
    assert done.returncode == 0, done.stderr


def test_a_process_that_never_says_ready_is_killed_when_the_start_time_is_up(tmp_path):
    import sys

    script = tmp_path / "silent.py"
    script.write_text("import sys, time\nsys.stderr.write('boom: no licence\\n'); sys.stderr.flush()\ntime.sleep(60)\n")
    client = WorkerClient(command=[sys.executable, str(script)], start_timeout=1.0)
    started = time.monotonic()
    with pytest.raises(WorkerStartError) as caught:
        client.call("ping")
    assert time.monotonic() - started < 15
    assert "boom: no licence" in caught.value.message


def test_a_crash_message_carries_the_last_error_output(tmp_path):
    import sys

    script = tmp_path / "dies.py"
    script.write_text(
        "import json, sys\nprint(json.dumps({'type': 'ready', 'protocol': 1, 'server': 'x', 'version': '0', 'tools': []}), flush=True)\n"
        "sys.stdin.readline()\nsys.stderr.write('fatal: out of memory\\n'); sys.stderr.flush()\nsys.exit(3)\n"
    )
    client = WorkerClient(command=[sys.executable, str(script)])
    try:
        with pytest.raises(WorkerCrashed) as caught:
            client.call("anything", timeout=5)
        assert "exit code 3" in caught.value.message and "fatal: out of memory" in caught.value.message
    finally:
        client.close()


def test_agent_tools_tell_a_model_that_a_crash_took_its_session(astra):
    tools = astra.agent_tools("edit")
    opened = tools.call("new_document", {"outPath": "made.docx"})
    assert opened["ok"], opened
    sid = opened["result"]["sessionId"]
    worker = astra._workers[0]
    worker._proc.kill()
    deadline = time.monotonic() + 10
    while worker.alive and time.monotonic() < deadline:
        time.sleep(0.05)
    lost = tools.call("inspect_document", {"sessionId": sid})
    assert lost["ok"] is False and lost["error"]["code"] == "E_SESSION" and "unsaved edits are gone" in lost["error"]["message"]
    again = tools.call("new_document", {"outPath": "again.docx"})  # the next call starts a new process
    assert again["ok"], again


def test_agent_tools_refuse_arguments_that_are_not_an_object(astra):
    tools = astra.agent_tools("edit")
    for bad in (["a"], "text", 3):
        outcome = tools.call("inspect_document", bad)  # type: ignore[arg-type]
        assert outcome["ok"] is False and outcome["error"]["code"] == "E_VALIDATION"
    assert json.loads(tools.call_json("inspect_document", "[1]"))["error"]["code"] == "E_VALIDATION"
