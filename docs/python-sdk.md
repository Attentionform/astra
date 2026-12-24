# Python SDK

`attentionform-astra` reads, edits, reviews and lays out Word (`.docx`) files from Python, and gives the same tools to an AI agent. It is a thin client: each call goes to the ASTra worker (`astra --stdio-worker`, see [Worker protocol](worker-protocol.md)), so Python and the other front ends (the command line, the MCP server, the TypeScript `Document`) run the same engine and give the same documents. Nothing is sent over a network.

## Install

```
pip install attentionform-astra
```

The wheel for your system installs `attentionform-astra` (the SDK and `astra` worker) and automatically installs the matching `attentionform-astra-validator` wheel, so there is no Node.js or .NET to install. Python is the SDK only and adds no `astra` command; install the command line, MCP server, and skill using the install script or npm. Wheels exist for Linux (glibc), macOS and Windows on x64 and arm64, for Python 3.10 and later. Alpine and other musl Linux systems are not supported. To use a program that you installed yourself, set `ASTRA_BIN` to it or pass `Astra(command=[...])`. The order is: `command`, then `ASTRA_BIN`, then the program in the wheel, then `astra` on `PATH`.

Saving to a file records history automatically in the `.astra` folder next to the file (in-memory documents keep no history). If the file changed on disk outside the session, `doc.save()` refuses with `E_CONFLICT` (`overwrite=True` replaces it). See [Saving, checking, and history](saving-and-history.md).

## The basics

```python
from attentionform_astra import Astra

with Astra(roots=["."]) as astra:
    with astra.open("report.docx") as doc:
        doc.replace_text("Q3", "Q4")
        doc.add_heading("Summary", level=2)
        doc.add_paragraph("Revenue grew.", style="Normal")
        print(doc.search("Revenue")["total"])
        doc.save()
```

- `Astra(roots=[...], workers=1, author=None, timeout=...)` starts the ASTra process. A document may be read from and written to the `roots` only; with no `roots` argument the current folder is the root, and with `roots=[]` no host folder is used at all (see **No folders** below). With `workers=N` the documents are spread over N processes, one after the other. Each process keeps at most `max_documents` documents open (default 10) of `max_memory_mb` in all (default 200). When it is full, opening a document closes the oldest one without unsaved edits (its session then gives `SessionError`); when every open document has unsaved edits, the open raises `AstraError` E_QUOTA and writes no file.
- `astra.open(path)` opens a file. `astra.create(template="blank", markdown=None, path=None, page=None, style_guide=None, strip_macros=False)` makes a new document (`template` is a built-in name or the path of a Word file `.docx`, `.dotx`, `.docm` or `.dotm` inside the `roots`: the document keeps the styles, margins and headers of the file, Markdown is appended after its content, the file is only read, and a file with macros is refused unless `strip_macros=True`), filled from Markdown when `markdown` is given (the Markdown replaces the placeholder of a template, as `astra create --from-md` does). `doc.compose_result` then holds the result of that conversion; its `placeholdersRemaining` lists what the Markdown did not fill (cover fields such as `[Date]`), each with a `text` and a `target` to fill with `doc.replace_text(text, new, target=target)`. `doc.compose(markdown)` returns the same field. Without `path` the document is in memory until `save(path)` (or `to_bytes()`); `page={"size": "A4", "orientation": "landscape", "margins": "20mm"}` sets the paper.
- `Document` has `inspect`, `search`, `batch`, `replace`, `replace_text`, `add_paragraph`, `add_heading`, `table`, `delete`, `compose`, `transaction`, `validate`, `sanitize`, `normalize`, `stats`, `save`, `to_bytes`, `to_pdf_bytes`, `to_pdf`, `to_markdown`, `to_html`, `export` (every option of `export_document`), `history`, `preview_revert`, `revert`, `redo`, `export_original`, `restore_original`, `visual_inspect`, `import_file` and `close`; `astra.describe_operation(action)` needs no document. Every one of the 22 MCP tools has a typed method (a test checks it), and `doc.call(tool, **params)` runs any of them with the parameters as the tool names them. Node ids come from `inspect` or from the `matches[].id` of `search`.
- `add_paragraph(text, style="Heading 2")` applies the style in the same batch, so the live view of the document (style labels, heading paths) is right at once.

## A batch is atomic

`doc.batch([...operations])` takes the operations that `astra batch --schema <action>` describes. When one fails, none is applied and `BatchError` is raised with the engine's `code`, `message` and `remedy`. A field that the schema does not know is refused, as it is by the MCP server.

```python
with doc.transaction() as tx:          # one batch, sent when the block ends; nothing is sent after an exception
    tx.add_heading("Summary", level=2)
    tx.add_paragraph("Revenue grew.")
```

In Python the transaction is **deferred**: `tx` collects the edits and `doc` does not change until the block ends, so a read inside the block shows the old text. In TypeScript, `doc.transaction(async (tx) => ...)` is **live**: each edit applies at once, and the document is restored if the callback throws. Both leave the document unchanged when the transaction fails.

The operations that `doc.batch()` takes are the 28 actions of `docs/mcp-specification.md` (`execute_batch`), and `astra batch --schema <action>` prints the fields of one. `dry_run=True` checks a batch without applying it: `doc.batch(ops, dry_run=True)`.

Keyword options and result keys are snake_case (`track_changes`, `case_sensitive`; `session_id`, `commit_id`, `total_commits`), in error `details` too. The dictionaries of raw operations, `doc.call(tool, ...)` and the agent tools keep the names of the protocol (`trackChanges`, `commitId`). `doc.search()` returns `matches`, each with an `id` to edit.

## When the process ends

If the ASTra process ends (it is killed, or it runs out of memory), a call that waits raises `WorkerCrashed`. The next call starts a new process. A document that was open in the old process raises `SessionError` ("its unsaved edits are gone"); open it again and repeat what was not saved. Save at the points that matter. A call can have a time limit (`timeout=`); `WorkerTimeout` says `maybe_applied` because the process may have finished the call after the limit.

Errors all derive from `AstraError` (`code`, `message`, `remedy`): `ValidationError`, `BatchError`, `SandboxError` (a path outside the roots), `NeedsChoiceError` (`sanitize` on a document with tracked changes, comments, macros or hidden text, without saying what to do), `NotFoundError`, `SessionError`, `WorkerCrashed`, `WorkerStartError`, `WorkerTimeout`.

## For an AI agent

```python
tools = astra.agent_tools("edit")        # "read", "edit" or "full"
response = client.messages.create(model=..., tools=tools.anthropic(), messages=[...])
for block in response.content:
    if block.type == "tool_use":
        outcome = tools.call(block.name, block.input)   # {"ok": True, "result": ...} or {"ok": False, "error": {...}}
```

The profiles match the TypeScript `createAgentToolkit` (`@attentionform/astra-engine/agent`): `read` offers `open_document`, `inspect_document`, `search_content` and `close_document`; `edit` adds `new_document`, `execute_batch` (only `insert`, `replace`, `delete`, `style`), `describe_operation`, `validate_document` and `save_document`. `tests/parity/agent-tools.json` is the shared list; a test in each language reads it. `full` is `edit` plus the rest of the tools: all 22 tools of the MCP server in both languages, with the same descriptions, parameters and answers (the TypeScript toolkit runs the tool layer in its own process; Python runs it in the worker).

The `operations` of `execute_batch` are published in the short form with `additionalProperties: true` (see `docs/mcp-specification.md`), so call the OpenAI API with `strict` off for that tool; the call is still checked against the full schema.

`tools.openai()` gives the schemas for the OpenAI API and `tools.call_json(name, arguments_text)` runs a call whose arguments are text. The schemas are those of the MCP server (`schemas/mcp`), kept in the package as `_tools.json` and checked against them by `python/scripts/sync_schemas.py --check`. A relative path from the model is taken from the first root that holds it (the first root for a new file); a path outside the roots, or in the private scratch folder of `Astra`, is refused. The model never sees where the roots are: a path in a result is relative to them and works when sent back, and every absolute path in an error becomes `[redacted-path]`.

## Templates and style guides

The module functions below need no `Astra` (import them from `attentionform_astra`). `list_templates()` gives the built-in templates, each with one sentence, the fields that `fill` takes and the number of passages to write. `list_style_guides()` gives the bundled guides, each with one sentence. `describe_style_guide("corporate")` (or a `.md` path) gives every key that a guide can set, what it changes and the value that this guide sets. A name or a path goes to `create(style_guide=...)`. `template_recipe("memo", page_size="A4")` gives the operations that draw a template on a blank document of that page, as a list that `Document.batch` takes.

## No folders

A backend that serves many users should not give a document a place on disk that another user could name. `Astra(roots=[])` uses no host folder: `astra.create(...)` makes a document in memory, `astra.open_bytes(data)` opens the bytes of a `.docx` (an upload, a database row), and `doc.to_bytes()` gives the result back. `astra.open(path)` and `doc.save(path)` raise `E_SANDBOX`. The bytes pass through a private temporary file that is deleted as soon as the program has read it; the document then lives in memory only, with no file and no history. `astra.agent_tools(...)` then offers no tool that names a file (`open_document`, `save_document`, `import_document` and `export_original_document` are left out, `new_document` and `export_document` lose `outPath`, and there is no PDF); the program hands the model a document with `tools.adopt(doc)` and reads the result with `tools.document(session_id).to_bytes()`.

## Async

`AsyncAstra` and `AsyncDocument` have the same methods with `await`, with the same type hints; the calls run in an executor, so the program that awaits them keeps running. `async with doc.transaction() as tx:` collects edits and sends them as one atomic batch when the block ends (`tx.result` holds the answer; an exception in the block sends nothing). A test checks that every public method of `Document` exists on `AsyncDocument`.

## Same documents as the other front ends

`tests/parity/cases.json` holds cases that are language neutral: Markdown in, steps, the rows of the document out. `tests/unit/parity-fixtures.test.ts` (TypeScript) and `python/tests/test_parity.py` (Python) both run every case and compare the same rows. The cases cover edits, tracked changes (accept and reject), search scopes, a table, and a batch that must fail and change nothing.

## Building the wheels

`python/scripts/build_wheel.py --target linux-x64 --astra <astra> --validator <ooxml-validator> [--extra <file>]` builds the wheel of one system from the files of its release archive (see [Releasing](releasing.md)); `--target none` builds a wheel with no program. The CI job `python` in `standalone.yml` builds each wheel from the archive of its system, installs it into an empty Python environment (3.10 to 3.14 on Linux, macOS and Windows) and runs `python/tests` from there. The Release workflow uploads them; see [Releasing](releasing.md).
