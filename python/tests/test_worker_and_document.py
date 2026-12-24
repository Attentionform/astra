import asyncio
import json
import io
import os
import zipfile
import threading
import time

import pytest

from attentionform_astra import (
    describe_style_guide, list_style_guides, list_templates, template_recipe,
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


@pytest.mark.parametrize("slow_reader", [False, True])
def test_a_crash_message_carries_the_last_error_output(tmp_path, monkeypatch, slow_reader):
    import sys
    import time

    if slow_reader:
        # On a busy machine the thread that reads stderr can still be behind when the process has ended.
        drain = WorkerClient._drain_stderr
        monkeypatch.setattr(WorkerClient, "_drain_stderr", lambda self, stream: (time.sleep(0.5), drain(self, stream))[1])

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


def test_a_call_right_after_a_crash_starts_a_new_process(astra):
    tools = astra.agent_tools("edit")
    assert tools.call("new_document", {"outPath": "made.docx"})["ok"]
    worker = astra._workers[0]
    dead = worker._proc
    dead.kill()
    deadline = time.monotonic() + 10
    while worker._proc is not None and time.monotonic() < deadline:
        time.sleep(0.05)
    # The moment a slow machine shows: the process is gone and the client has not put it away yet.
    worker._proc = dead
    again = tools.call("new_document", {"outPath": "again.docx"})
    assert again["ok"], again


def test_agent_tools_refuse_arguments_that_are_not_an_object(astra):
    tools = astra.agent_tools("edit")
    for bad in (["a"], "text", 3):
        outcome = tools.call("inspect_document", bad)  # type: ignore[arg-type]
        assert outcome["ok"] is False and outcome["error"]["code"] == "E_VALIDATION"
    assert json.loads(tools.call_json("inspect_document", "[1]"))["error"]["code"] == "E_VALIDATION"


def test_save_of_a_document_with_no_file_needs_a_path_and_save_as_moves_it(astra):
    doc = astra.create(markdown="First\n")
    with pytest.raises(AstraError) as caught:
        doc.save()
    assert caught.value.code == "E_STATE" and "doc.save('out.docx')" in caught.value.remedy
    target = astra.work / "kept.docx"
    doc.save(str(target))
    assert doc.path == str(target)
    doc.add_paragraph("Second")
    doc.save()  # goes to the file that Save As chose, not to the scratch folder
    reopened = astra.open(str(target))
    assert any("Second" in line for line in reopened.inspect().splitlines())


def test_a_refused_markdown_leaves_no_file_that_create_made(astra):
    target = astra.work / "refused.docx"
    with pytest.raises(AstraError):
        astra.create(path=str(target), markdown="Hello ![img](/etc/passwd)\n")
    assert not target.exists()


def test_create_does_not_touch_a_file_that_is_already_there(astra):
    target = astra.work / "mine.docx"
    first = astra.create(path=str(target), markdown="Mine\n")
    first.save()
    first.close()
    before = target.read_bytes()
    with pytest.raises(AstraError) as caught:
        astra.create(path=str(target), markdown="Hello ![img](/etc/passwd)\n")
    assert caught.value.code == "E_CONFLICT"
    assert target.read_bytes() == before


def test_the_async_transaction_is_one_atomic_batch_and_the_loop_keeps_running(command, tmp_path):
    ticks = []

    async def heartbeat():
        while True:
            ticks.append(1)
            await asyncio.sleep(0.01)

    async def job():
        beat = asyncio.create_task(heartbeat())
        try:
            async with AsyncAstra(roots=[str(tmp_path)], command=command) as astra:
                doc = await astra.create(markdown="# T\n\nBody\n")
                async with doc.transaction() as tx:
                    tx.add_heading("Added", level=2)
                    tx.add_paragraph("After the heading.")
                assert tx.result is not None and tx.result["ok"] is True
                text = await doc.inspect()
                assert "Heading2 | Added" in text and "After the heading." in text
                # An error in the block applies nothing.
                with pytest.raises(RuntimeError):
                    async with doc.transaction() as tx2:
                        tx2.add_paragraph("never")
                        raise RuntimeError("stop")
                assert "never" not in await doc.inspect()
                # A failing batch is atomic and typed.
                with pytest.raises(BatchError):
                    async with doc.transaction() as tx3:
                        tx3.add_paragraph("kept?")
                        tx3.replace("no-such-node", "x")
                assert "kept?" not in await doc.inspect()
                await doc.close()
        finally:
            beat.cancel()

    asyncio.run(job())
    assert len(ticks) > 5  # the event loop ran while the process worked: no call blocked it


def test_the_async_document_has_the_methods_of_the_sync_one():
    from attentionform_astra import AsyncDocument, Document

    sync = {n for n in dir(Document) if not n.startswith("_")}
    asyn = {n for n in dir(AsyncDocument) if not n.startswith("_")}
    assert sync - asyn == set(), f"AsyncDocument lacks {sorted(sync - asyn)}"


def test_agent_tools_follow_the_contract_shared_with_typescript(astra):
    import json as _json
    from pathlib import Path

    shared = _json.loads((Path(__file__).resolve().parents[2] / "tests" / "parity" / "agent-tools.json").read_text(encoding="utf-8"))
    for profile in ("read", "edit"):
        assert sorted(d["name"] for d in astra.agent_tools(profile).definitions) == sorted(shared["profiles"][profile])
    full = [d["name"] for d in astra.agent_tools("full").definitions]
    assert all(name in full for name in shared["profiles"]["edit"])
    from attentionform_astra.agent import EDIT_ACTIONS

    assert list(EDIT_ACTIONS) == shared["editActions"]
    edit = astra.agent_tools("edit")
    made = edit.call("new_document", {"outPath": "contract.docx"})
    refused = edit.call("execute_batch", {"sessionId": made["result"]["sessionId"], "operations": shared["refusedInEditAndRead"]["operations"]})
    assert refused["ok"] is False and refused["error"]["code"] == shared["refusedInEditAndRead"]["code"]
    for action in shared["refusedInEditAndRead"]["textMentions"]:
        assert action in refused["error"]["message"] + " " + refused["error"].get("remedy", "")
    # The full profile does not refuse by profile.
    full_tools = astra.agent_tools("full")
    sid = full_tools.call("new_document", {"outPath": "contract2.docx"})["result"]["sessionId"]
    outcome = full_tools.call("execute_batch", {"sessionId": sid, "operations": [{"action": "section", "operation": "insert"}]})
    assert "is not available" not in outcome.get("error", {}).get("message", "")


def test_to_bytes_leaves_the_document_saving_to_its_own_file(astra):
    # to_bytes() writes a copy. It once moved the session onto a temporary file that was then deleted, so the next
    # save() reported ok while the document's own file kept the old text (blind evaluation ISS-11).
    target = astra.work / "kept.docx"
    with astra.create(markdown="First version.\n", path=target) as made:
        made.save()
    # Reopened: the document's file is known only to the worker session, as for any file a user opens.
    doc = astra.open(target)
    doc.replace_text("First", "Second")
    history = doc.call("get_document_history")["totalCommits"]
    data = doc.to_bytes()
    assert doc.call("get_document_history")["totalCommits"] == history
    assert data[:2] == b"PK"
    saved = doc.save()
    assert saved["ok"] is True and saved["path"] == str(target)
    doc.close()
    with astra.open(target) as again:
        assert "Second version." in texts(again)


def test_to_bytes_does_not_mark_the_document_saved(astra):
    target = astra.work / "dirty.docx"
    with astra.create(markdown="Draft.\n", path=target) as made:
        made.save()
    doc = astra.open(target)
    doc.replace_text("Draft", "Final")
    doc.to_bytes()
    doc.close()
    with astra.open(target) as again:
        assert "Draft." in texts(again)


def test_agent_tools_show_the_model_no_host_path(astra, tmp_path):
    # Blind evaluation ISS-24: results show paths relative to the roots (and those work when sent back); errors name no host path, and the private
    # scratch folder of Astra is neither shown nor usable.
    tools = astra.agent_tools("full")
    host = astra.create(markdown="Host text\n")
    seen = []

    def call(name, args):
        outcome = tools.call(name, args)
        seen.append(json.dumps(outcome))
        return outcome

    # The host's unsaved documents live in the scratch folder: the model may not reach them.
    host_file = os.path.join(astra._scratch(), "new-1.docx")
    for path in ("../outside/secret.docx", "/etc/passwd", "missing.docx", host_file, "doc.docx\0.txt", "a\nb.docx", 'say "/home/x" quoted.docx'):
        assert call("open_document", {"path": path})["error"]["code"] in ("E_SANDBOX", "E_VALIDATION", "E_NOT_FOUND", "E_IO"), path
    scratch_write = call("new_document", {"outPath": astra._scratch() + "/mine.docx"})
    assert scratch_write["ok"] is False and scratch_write["error"]["code"] == "E_SANDBOX"
    (tmp_path / "sub").mkdir()
    made = call("new_document", {"outPath": "sub/made.docx"})
    assert made["ok"] is True, made
    sid = made["result"]["sessionId"]
    saved = call("save_document", {"sessionId": sid})
    assert saved["ok"] is True, saved
    shown = made["result"].get("path") or saved["result"].get("path")
    assert shown.replace("\\", "/") == "sub/made.docx", (made, saved)  # the host's own separator
    call("close_document", {"sessionId": sid})
    again = call("open_document", {"path": shown})
    assert again["ok"] is True, again
    everything = "\n".join(seen)
    for secret in (str(tmp_path), astra._scratch()):
        assert secret not in everything
    assert "/tmp/" not in everything and "/home/" not in everything
    host.close()


def test_validate_raises_for_a_document_that_is_not_valid(astra, tmp_path):
    # Blind evaluation ISS-12: validate() said it raises, but returned {"valid": False} instead.
    doc = astra.create(markdown="Fine.\n")
    assert doc.validate()["validation"]["valid"] is True
    # Bytes that break the schema: an attribute value that is not a number.
    import zipfile

    broken = tmp_path / "broken.docx"
    source = tmp_path / "source.docx"
    doc.save(str(source))
    doc.close()
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(broken, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = data.replace(b"<w:body>", b'<w:body><w:p><w:pPr><w:spacing w:before="notanumber"/></w:pPr></w:p>', 1)
            zout.writestr(item, data)
    with astra.open(broken) as bad:
        with pytest.raises(ValidationError) as caught:
            bad.validate()
    assert caught.value.code == "E_VALIDATION" and "Office schema" in caught.value.message
    assert caught.value.details["validation"]["valid"] is False


def test_a_failed_batch_carries_the_operation_errors(astra):
    # Blind evaluation ISS-13: BatchError.details was None.
    doc = astra.create(markdown="Alpha\n")
    with pytest.raises(BatchError) as caught:
        doc.batch([{"action": "insert", "type": "paragraph", "anchor": "end", "text": "x"}, {"action": "replace", "target": "no-such-node", "text": "y"}])
    details = caught.value.details
    assert details and details["rollback_triggered"] is True
    assert details["operation_errors"][0]["operation_index"] == 1 and "no-such-node" in details["operation_errors"][0]["error"]
    doc.close()


def test_a_missing_file_is_not_found_and_names_the_real_path(astra):
    # Blind evaluation ISS-14: a missing file was E_IO with "[redacted-path]"; the developer needs the path.
    from attentionform_astra import NotFoundError

    with pytest.raises(NotFoundError) as caught:
        astra.open(astra.work / "missing.docx")
    assert caught.value.code == "E_NOT_FOUND"
    assert str(astra.work / "missing.docx") in caught.value.message


def test_document_limits_are_set_by_the_caller_and_a_refused_create_writes_no_file(tmp_path, command):
    # Blind evaluation ISS-15: the limits were fixed at 10 documents, the error named an internal type, and new_document wrote the file first.
    with Astra(roots=[str(tmp_path)], command=command, max_documents=2) as small:
        first = small.create(markdown="One\n")
        second = small.create(markdown="Two\n")
        first.add_paragraph("unsaved")
        second.add_paragraph("unsaved")
        target = tmp_path / "third.docx"
        with pytest.raises(AstraError) as caught:
            small.create(markdown="Three\n", path=target)
        assert caught.value.code == "E_QUOTA"
        assert "McpSessionStoreOptions" not in caught.value.message + caught.value.remedy
        assert "max_documents" in caught.value.remedy
        assert not target.exists()
    with pytest.raises(ValueError):
        Astra(max_documents=0)


def test_a_dry_run_batch_reports_and_changes_nothing(astra):
    # Blind evaluation ISS-29: dryRun worked in the TypeScript toolkit and was refused by MCP and Python.
    doc = astra.create(markdown="Alpha\n")
    target = doc.search("Alpha")["matches"][0]["id"]
    result = doc.batch([{"action": "replace", "target": target, "text": "Beta"}], dry_run=True)
    assert result["dry_run"] is True and result["preview"]
    assert doc.search("Beta")["total"] == 0 and doc.search("Alpha")["total"] == 1
    doc.close()


def test_a_program_with_no_folders_works_in_memory(command):
    # Blind evaluation ISS-31 (and ISS-17): roots=[] uses no host folder; bytes in, bytes out, and the model's tools name no file.
    with Astra(roots=[], command=command) as astra:
        made = astra.create(markdown="# Offer\n\nIn memory.\n", page={"size": "A4"})
        assert made.path is None
        data = made.to_bytes()
        assert data[:2] == b"PK"
        again = astra.open_bytes(data)
        assert "In memory" in again.inspect()
        again.replace_text("In memory", "Still in memory")
        assert again.stats()["words"] > 2
        report = again.sanitize(profile="recipient")
        assert report["ok"] is True
        assert b"Still in memory" in b"".join(_zip_parts(again.to_bytes()))
        with pytest.raises(AstraError) as caught:
            astra.open("anything.docx")
        assert caught.value.code == "E_SANDBOX"
        with pytest.raises(AstraError):
            again.save()  # no file yet
        tools = astra.agent_tools("full")
        names = {d["name"] for d in tools.definitions}
        assert {"open_document", "save_document", "import_document"}.isdisjoint(names)
        assert "outPath" not in json.dumps([d for d in tools.definitions if d["name"] in ("new_document", "export_document")])
        assert "pdf" not in json.dumps([d for d in tools.definitions if d["name"] == "export_document"])
        outcome = tools.call("new_document", {"template": "memo"})
        assert outcome["ok"] is True, outcome
        sid = outcome["result"]["sessionId"]
        assert tools.call("compose_document", {"sessionId": sid, "markdown": "Added by the model.\n"})["ok"] is True
        held = tools.document(sid)
        assert "Added by the model" in held.inspect()
        assert held.to_bytes()[:2] == b"PK"
        with pytest.raises(SessionError):
            tools.document("sess_nope")
        refused = tools.call("open_document", {"path": "x.docx"})
        assert refused["ok"] is False and refused["error"]["code"] == "E_VALIDATION"
        assert tools.call_json("inspect_document", "{not json")  # a text answer, with a remedy
        assert "remedy" in json.loads(tools.call_json("inspect_document", "{not json"))["error"]


def _zip_parts(data):
    import io
    import zipfile

    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        return [archive.read("word/document.xml")]


def test_tracked_changes_and_comments_have_their_own_calls(astra):
    # Blind evaluation ISS-16: inspect(include=[...]) returned only the text and dropped the rest without a word.
    doc = astra.create(markdown="Alpha text.\n")
    target = doc.search("Alpha")["matches"][0]["id"]
    doc.batch([{"action": "replace", "target": target, "text": "Beta text.", "trackChanges": True, "author": "Reviewer"}])
    assert "Reviewer" in json.dumps(doc.list_revisions())
    assert doc.list_comments() is not None
    assert "revisions" in doc.read(include=["revisions"])
    with pytest.raises(TypeError):
        doc.inspect(include=["revisions"])
    doc.close()


def test_every_tool_of_the_mcp_server_has_a_method_of_document():
    # Python is as complete as the tools (and as the TypeScript Document): a new tool fails this test until it has a method.
    import json as _json
    from importlib import resources

    from attentionform_astra import Astra, Document

    tools = {t["name"] for t in _json.loads(resources.files("attentionform_astra").joinpath("_tools.json").read_text(encoding="utf-8"))}
    methods = {
        "open_document": Astra.open,
        "new_document": Astra.create,
        "inspect_document": Document.inspect,
        "search_content": Document.search,
        "execute_batch": Document.batch,
        "save_document": Document.save,
        "close_document": Document.close,
        "compose_document": Document.compose,
        "export_document": Document.export,
        "visual_inspect": Document.visual_inspect,
        "get_document_history": Document.history,
        "preview_revert": Document.preview_revert,
        "revert_document": Document.revert,
        "redo_document": Document.redo,
        "export_original_document": Document.export_original,
        "restore_original_document": Document.restore_original,
        "validate_document": Document.validate,
        "get_stats": Document.stats,
        "sanitize_document": Document.sanitize,
        "normalize_document": Document.normalize,
        "import_document": Document.import_file,
        "describe_operation": Astra.describe_operation,
    }
    assert set(methods) == tools, f"tools without a method: {sorted(tools - set(methods))}; methods without a tool: {sorted(set(methods) - tools)}"
    assert all(callable(m) for m in methods.values()), [n for n, m in methods.items() if not callable(m)]


def test_history_revert_redo_the_original_and_import_work_on_a_document(astra):
    work = astra.work
    (work / "notes.md").write_text("## From a file\n\nImported text.\n", encoding="utf-8")
    doc = astra.create(path=str(work / "plan.docx"), markdown="# Plan\n\nFirst version.\n")
    doc.save()
    target = doc.search("First version")["matches"][0]["id"]
    doc.replace(target, "Second version.")
    doc.save()
    assert doc.history()["total_commits"] >= 2
    assert doc.preview_revert(steps=1)
    doc.revert(steps=1)
    assert "First version" in doc.to_markdown()
    doc.redo()
    assert "Second version" in doc.to_markdown()
    doc.import_file(str(work / "notes.md"), allowed_dir=str(work))
    assert "Imported text" in doc.to_markdown()
    exported = doc.export("markdown", out_path=str(work / "out.md"))
    assert (work / "out.md").exists() and exported["format"] in ("markdown", "md")
    assert doc.describe_operation("replace")["action"] == "replace"
    assert "telemetry" in doc.visual_inspect(with_visual=False)
    doc.close()


def test_agent_tools_document_has_the_file_of_the_session(astra):
    # REV-03: AgentTools.document() gave a Document with no path, so doc.save() raised E_STATE.
    work = astra.work
    tools = astra.agent_tools("full")
    made = tools.call("new_document", {"outPath": "hello.docx"})
    assert made["ok"], made
    sid = made["result"]["sessionId"]
    doc = tools.document(sid)
    assert doc.path == str(work / "hello.docx")
    assert tools.document(sid) is doc
    assert tools.call("compose_document", {"sessionId": sid, "markdown": "Written by the model.\n"})["ok"]
    doc.save()  # no E_STATE
    # The model saves under another name: the document follows.
    assert tools.call("save_document", {"sessionId": sid, "outPath": "other.docx"})["ok"]
    assert doc.path == str(work / "other.docx")
    # A copy leaves the file as it is.
    assert tools.call("save_document", {"sessionId": sid, "outPath": "copy.docx", "copy": True})["ok"]
    assert doc.path == str(work / "other.docx")
    # A session that the model opened has its file too.
    opened = tools.call("open_document", {"path": "other.docx"})
    assert opened["ok"], opened
    assert tools.document(opened["result"]["sessionId"]).path == str(work / "other.docx")
    # A document that the program adopted is the same object, with the file that the program gave it.
    mine = astra.create(path=str(work / "mine.docx"), markdown="Mine.\n")
    adopted = tools.adopt(mine)
    assert tools.document(adopted) is mine
    mine.save(str(work / "mine-moved.docx"))
    assert tools.document(adopted).path == str(work / "mine-moved.docx")
    # Closing by the model ends the session for the program too.
    assert tools.call("close_document", {"sessionId": sid})["ok"]
    with pytest.raises(Exception):
        tools.document(sid)


def test_agent_tools_with_no_folders_name_no_path(command):
    # REV-04: with roots=[] the full profile still offered export_original_document, visual_inspect.outputDir and compose_document.allowedDir.
    with Astra(roots=[], command=command) as astra:
        tools = astra.agent_tools("full")
        by_name = {t["name"]: t for t in tools.anthropic()}
        for gone in ("open_document", "save_document", "import_document", "export_original_document"):
            assert gone not in by_name
        fields = lambda n: set(by_name[n]["input_schema"]["properties"])  # noqa: E731
        assert "outputDir" not in fields("visual_inspect") and "withVisual" not in fields("visual_inspect")
        assert "allowedDir" not in fields("compose_document") and "allowedDir" not in fields("execute_batch")
        assert "allowedDir" not in by_name["compose_document"]["description"]
        made = tools.call("new_document", {})
        sid = made["result"]["sessionId"]
        refused = tools.call("visual_inspect", {"sessionId": sid, "withVisual": True})
        assert not refused["ok"] and refused["error"]["code"] == "E_SANDBOX"
        assert tools.call("visual_inspect", {"sessionId": sid})["ok"]


def test_agent_tools_edit_profile_lists_only_the_edit_actions(astra):
    # REV-05: the edit profile sent all 27 actions in the schemas of execute_batch and describe_operation.
    from attentionform_astra.agent import EDIT_ACTIONS

    tools = {t["name"]: t for t in astra.agent_tools("edit").anthropic()}
    batch = tools["execute_batch"]["input_schema"]["properties"]["operations"]["items"]
    assert batch["properties"]["action"]["enum"] == list(EDIT_ACTIONS)
    assert tools["describe_operation"]["input_schema"]["properties"]["action"]["enum"] == list(EDIT_ACTIONS)
    # The cheat sheet names no action that the profile refuses.
    for refused in ("coverPage", "watermark", "trackedChange", "pageBorder"):
        assert refused not in batch["description"]
    full = {t["name"]: t for t in astra.agent_tools("full").anthropic()}
    assert len(full["execute_batch"]["input_schema"]["properties"]["operations"]["items"]["properties"]["action"]["enum"]) > 20


def test_a_failed_batch_changes_nothing_in_either_order(astra):
    # A batch with sequential=False used to keep the edits before the failed operation (DOM-sync census, chaos soak).
    for sequential in (True, False):
        doc = astra.create(markdown="Alpha paragraph.\n\nGamma paragraph.\n")
        alpha = doc.search("Alpha")["matches"][0]["id"]
        gamma = doc.search("Gamma")["matches"][0]["id"]
        with pytest.raises(BatchError):
            doc.batch(
                [
                    {"action": "replace", "target": alpha, "text": "CHANGED alpha."},
                    {"action": "list", "operation": "continue", "target": gamma, "listType": "bullet"},
                ],
                sequential=sequential,
            )
        assert doc.search("CHANGED")["total"] == 0
        doc.close()


def test_create_with_markdown_lists_the_placeholders_left(astra):
    doc = astra.create(template="report", markdown="# Q3 Review\n\nRevenue grew.\n")
    remaining = doc.compose_result["placeholders_remaining"]
    texts = [p["text"] for p in remaining]
    assert "[Client or audience]" in texts and "[Report title]" not in texts
    date = next(p for p in remaining if p["text"] == "[Date]")
    doc.batch([{"action": "replace", "target": date["target"], "find": "[Date]", "text": "11 December 2026"}])
    again = doc.compose("More text.\n")
    assert "[Date]" not in [p["text"] for p in again.get("placeholders_remaining", [])]
    assert astra.create(markdown="Plain.\n").compose_result.get("placeholders_remaining") is None
    assert astra.create().compose_result is None
    doc.close()


def test_create_with_a_style_guide_gives_the_document_the_guide_look(astra, tmp_path):
    import io
    import zipfile

    guide = tmp_path / "brand.md"
    guide.write_text("# Style Guide: Brand\n\n## Typography\n- Font Family: Georgia\n- Heading Font: Palatino Linotype\n\n## Layout\n- Margin: narrow\n- Widow Control: false\n")
    doc = astra.create(template="report", style_guide=str(guide), path=str(tmp_path / "brand.docx"))
    with zipfile.ZipFile(io.BytesIO(doc.to_bytes())) as z:
        styles = z.read("word/styles.xml").decode()
        body = z.read("word/document.xml").decode()
    assert 'w:ascii="Georgia"' in styles
    assert 'w:ascii="Palatino Linotype"' in styles
    assert '<w:widowControl w:val="0"/>' in styles
    assert 'w:left="720"' in body
    doc.close()


def test_create_with_a_bundled_guide_name_and_with_a_wrong_one(astra):
    doc = astra.create(template="report", style_guide="corporate")
    doc.close()
    with pytest.raises(ValidationError) as err:
        astra.create(template="report", style_guide="report")
    assert "'report' is now 'corporate'" in str(err.value)


def test_create_from_a_word_file_keeps_its_design_and_only_reads_it(astra, tmp_path):
    import io
    import zipfile

    made = astra.create(template="report", path=str(tmp_path / "made.docx"))
    made.save()
    made.close()
    src = tmp_path / "company.dotx"
    with zipfile.ZipFile(tmp_path / "made.docx") as zin, zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"wordprocessingml.document.main+xml", b"wordprocessingml.template.main+xml")
            zout.writestr(item, data)
    before = src.read_bytes()
    doc = astra.create(template=str(src), markdown="# Notes\n\nAppended.\n", path=str(tmp_path / "new.docx"))
    with zipfile.ZipFile(io.BytesIO(doc.to_bytes())) as z:
        types = z.read("[Content_Types].xml").decode()
        body = z.read("word/document.xml").decode()
    assert "wordprocessingml.document.main+xml" in types
    assert "wordprocessingml.template.main+xml" not in types
    assert "Appended." in body and "Prepared for" in body
    assert src.read_bytes() == before
    doc.close()
    with pytest.raises(ValidationError) as err:
        astra.create(template="reprot")
    assert "did you mean 'report'" in str(err.value)


def test_a_word_file_template_needs_a_folder_and_stays_inside_the_roots(command, tmp_path):
    inside = tmp_path / "inside"
    inside.mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()
    with Astra(roots=[], command=command) as astra:
        with pytest.raises(AstraError) as err:
            astra.create(template=str(inside / "company.dotx"))
        assert err.value.code == "E_SANDBOX"
        # A built-in name needs no folder.
        astra.create(template="memo").close()
    made = inside / "company.docx"
    with Astra(roots=[str(inside)], command=command) as astra:
        astra.create(template="report", path=str(made)).save()
        astra.create(template=str(made)).close()
        stranger = outside / "other.docx"
        stranger.write_bytes(made.read_bytes())
        with pytest.raises(AstraError) as err:
            astra.create(template=str(stranger))
        assert err.value.code == "E_SANDBOX"


def test_create_from_a_markdown_template_fills_its_variables(astra):
    source = astra.work / "quarterly.md"
    source.write_text("---\ntemplate: report\nquarter: Q1\nclient:\n---\n\n## Summary\n\nFor {{client}} in {{quarter}}.\n", encoding="utf-8")
    doc = astra.create(template=str(source), variables={"quarter": "Q4"})
    with zipfile.ZipFile(io.BytesIO(doc.to_bytes())) as package:
        body = package.read("word/document.xml").decode("utf-8")
    assert "[Client or audience]" in body and "in Q4." in body
    assert any(p["text"] == "[Client or audience]" for p in doc.compose_result["placeholders_remaining"])
    with pytest.raises(ValueError):
        astra.create(template=str(source), markdown="x")


def test_style_guides_can_be_listed_and_read(command):
    assert [g["name"] for g in list_style_guides(command=command)] == ["corporate", "default", "legal", "technical"]
    guide = describe_style_guide("corporate", command=command)
    assert any(s["key"] == "Primary" and s["value"] == "#1E3A8A" for s in guide["settings"])
    with pytest.raises(ValidationError):
        describe_style_guide("no-such-guide", command=command)



def test_templates_can_be_listed(command):
    templates = {t["name"]: t for t in list_templates(command=command)}
    assert templates["blank"]["fields"] == []
    assert "title" in templates["report"]["fields"]


def test_a_template_recipe_is_a_list_of_operations(command):
    operations = template_recipe("memo", page_size="A4", command=command)
    assert operations[0]["action"] == "insert" and operations[0]["type"] == "table"
    assert all(isinstance(operation, dict) and "action" in operation for operation in operations)
    with pytest.raises(ValidationError):
        template_recipe("blank", command=command)


def test_latex_to_omml_needs_no_document(astra):
    omml = astra.latex_to_omml(r"\frac{a}{b}")
    assert omml.startswith("<m:oMath ") and "<m:f>" in omml
    assert astra.latex_to_omml("x^2", display=True).startswith("<m:oMathPara ")
    with pytest.raises(AstraError) as caught:
        astra.latex_to_omml(r"\oint x")
    assert "oint" in str(caught.value)


def test_inspect_reads_the_whole_of_a_long_document_unless_a_window_is_asked(astra):
    # The tool gives 50 rows at a time and `inspect()` returns text only, so a cut would go unnoticed.
    doc = astra.create(markdown="\n\n".join(f"Paragraph {i}." for i in range(1, 451)))
    assert texts(doc) == [f"Paragraph {i}." for i in range(1, 451)]
    assert doc.inspect().count("> fidelity:") == 1
    outline = doc.inspect(fidelity="outline")
    assert outline.count("> fidelity:") == 1
    assert [line for line in doc.inspect(limit=10).splitlines() if " | " in line and line.split(" | ")[1].isdigit()][-1].split(" | ")[5] == "Paragraph 10."
    assert len(doc.inspect(offset=440).splitlines()) < 20


def test_a_file_changed_outside_is_not_overwritten(astra):
    path = astra.work / "shared.docx"
    other = astra.work / "other.docx"
    astra.create(path=str(other), markdown="# Other\n\nwritten by another program\n").close()
    doc = astra.create(path=str(path), markdown="# Mine\n\nfirst\n")
    doc.save()
    doc.save()
    outside = other.read_bytes()
    path.write_bytes(outside)
    for write in (doc.save, lambda: doc.revert(steps=1)):
        with pytest.raises(AstraError) as refused:
            write()
        assert refused.value.code == "E_CONFLICT"
        assert path.read_bytes() == outside
    doc.save(overwrite=True)
    assert path.read_bytes() != outside
    doc.close()
