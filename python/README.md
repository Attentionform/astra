# attentionform-astra

> **ASTra** — Let AI edit Word files. See what changed, and undo it.
> By default, a change that would add a schema error to the file is not saved.
>
> - **Not a screen editor.** Page images and PDFs need Word (Windows) or LibreOffice. A schema check is not a layout check.
> - **History (undo):** automatic for file saves in the assistant (MCP) and Python; opt-in in the terminal (`astra history <file> --init`) and TypeScript `Document` (`history: true`).
> - **License:** Business Source License 1.1 (`BUSL-1.1`, source-available, not open source). Free for individuals working alone, schools, qualifying non-profits, public bodies, small organizations (under USD 250,000 gross revenue and at most 10 people), and products under USD 250,000 gross revenue; competing offerings require a commercial license. Each version converts to Apache-2.0 four years after release.
> - **Links:** [Docs](https://github.com/Attentionform/astra/blob/main/docs/README.md) · [For companies](https://github.com/Attentionform/astra/blob/main/docs/companies.md) · [Discord](https://discord.gg/N66TCBb6WM)

ASTra for Python (SDK only; adds no `astra` command). Read, edit, review and lay out Word (`.docx`) files from Python, and give the same tools to an AI agent. Nothing is sent over a network, and there is no Node.js or .NET to install: a platform wheel carries the ASTra program and its validator.

```python
from attentionform_astra import Astra

with Astra(roots=["."]) as astra:
    with astra.open("report.docx") as doc:
        doc.replace_text("Q3", "Q4")
        with doc.transaction() as tx:          # one atomic batch at the end of the block
            tx.add_heading("Summary", level=2)
            tx.add_paragraph("Revenue grew.")
        print(doc.search("Revenue")["total"])
        doc.save()
```

- `Astra(roots=[...])` runs the ASTra process. Documents may be read from and written to the `roots` only (the current folder when none are given; `roots=[]` uses no host folder: `create`, `open_bytes` and `to_bytes` work in memory).
- `astra.open(path)` and `astra.create(template=..., markdown=...)` give a `Document`: `inspect`, `search`, `batch`, `replace`, `replace_text`, `add_paragraph`, `add_heading`, `table`, `delete`, `compose`, `transaction`, `validate`, `normalize`, `save`, `to_bytes`, `to_pdf`, `to_markdown`, `export`, `history`, `revert`, `redo`, `export_original`, `restore_original`, `visual_inspect`, `import_file`, `close`. Every tool of the MCP server has a typed method. `inspect()` returns the whole document; give it `offset`, `limit` or `around_node` for a part.
- `astra.create(template="quarterly.md", variables={"quarter": "Q4"})` fills a Markdown template: front matter names the base, the guide and variables with defaults; the body uses them as `{{name}}`.
- A batch is atomic: when one operation fails, none is applied and `BatchError` is raised, with the engine's code, message and remedy.
- If the ASTra process ends, a waiting call raises `WorkerCrashed`; the next call starts a new process, and a document that was open in the old one raises `SessionError` that says its unsaved edits are gone. Save often.
- `AsyncAstra` is the same with `await`.

## For an AI agent

```python
tools = astra.agent_tools("edit")        # "read", "edit" or "full"
response = client.messages.create(model=..., tools=tools.anthropic(), messages=[...])
for block in response.content:
    if block.type == "tool_use":
        outcome = tools.call(block.name, block.input)   # {"ok": True, "result": ...} or {"ok": False, "error": {...}}
```

`tools.openai()` gives the schemas for the OpenAI API, and `tools.call_json(name, arguments_text)` runs a call whose arguments are text. The schemas are those of the MCP server, the same that the TypeScript package serves. A relative path from the model is taken from the first root that holds it, and a path outside the roots (or in the private scratch folder) is refused. The model never sees where the roots are: paths in results are relative, and absolute paths in errors are redacted.

## Word math from LaTeX

`astra.latex_to_omml(r"\frac{a}{b}")` returns the OMML of one formula as XML text, with no document; `display=True` gives an `m:oMathPara`. To put a formula into a document, use the `equation` operation.

## Install

`pip install attentionform-astra` installs the wheel for your system (Linux glibc, macOS and Windows; x64 and arm64) and automatically installs the matching `attentionform-astra-validator` wheel. Alpine and other musl Linux systems are not supported. Python is the SDK only and adds no `astra` command; install the command line, MCP server, and skill using the install script or npm. To use a program that you installed yourself, set `ASTRA_BIN` to it, or pass `Astra(command=[...])`.

Saving to a file records history automatically in the `.astra` folder next to the file (in-memory documents keep no history). If the file changed on disk since it was opened or last saved, `doc.save()` refuses with `E_CONFLICT` (`overwrite=True` replaces it).

License: see `LICENSE` and `LICENSING.md` of the ASTra project. Hosting ASTra for other people is a competing offering and needs its own license.
