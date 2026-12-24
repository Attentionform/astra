# Saving, checking, and history

How ASTra protects documents when saving, checks them against the Office Open XML schema, detects outside edits, and records history so you can undo changes.

## Check before save

By default, ASTra checks a document against the Office Open XML schema before writing it to disk. This applies to:

- the command line (unless `--no-validate`),
- the AI assistant (MCP server),
- Python (`Astra` / `Document`),
- TypeScript `Document`.

The low-level `DocxParser.rezip()` checks package integrity (repeated paragraph IDs, XML external entities, macros) but does **not** run the Office Open XML schema validator. Call `validateDocxBuffer()` before writing when using `DocxParser` directly, or use `Document`.

### How pre-existing errors are handled

Some Word files already contain schema errors when opened. When ASTra opens a file, it records the count of each error signature:

`part | error id | unindexed xPath`

Content-model errors on the same element (`Sch_UnexpectedElementContent`, `Sch_InvalidElementContent`, `Sch_IncompleteElementContent`) share one id (`Sch_ElementContent`).

- **Default mode:** a save is allowed when no error signature has a higher count than when the file was opened. If the edit introduces a new error, the save fails with `E_VALIDATION` and nothing is written.
- **Cancellation caveat:** because the comparison counts errors per signature, fixing one old error and adding another error with the same signature in the same save cancels out.
- **Strict mode:** pass `--strict` (CLI), `strict: true` (MCP / Python), `--strict-validation` / `ASTRA_STRICT_VALIDATION=1` (server), or `strictValidation: true` (TypeScript `Document`) to refuse every validator error, including pre-existing ones.
- **Not a layout check:** passing the schema check means the file follows the Open XML rules for the chosen Office version (default `Office2019`; change with `--office-version` or `ASTRA_OFFICE_VERSION`). It does not guarantee how Word draws the page.

## Conflict check (`E_CONFLICT`)

When a document is opened from a file, ASTra records its SHA-256 fingerprint (`lastWrittenSha256`) and updates it after each ASTra write. Before writing to the session's own file, `save_document`, `revert_document`, `redo_document`, `restore_original_document`, TypeScript `Document.save`, and Python `doc.save()` compare the file on disk with that fingerprint:

- If the file changed outside ASTra, nothing is written and the call fails with `E_CONFLICT`.
- To continue, reopen the file to work on the new content, save to a different path (`outPath`), or pass `overwrite: true` (`overwrite=True` in Python) to replace the file. With history enabled, `overwrite: true` records the replaced version first so it is one step back.
- A missing file is written normally. Saving to a different path is unchanged.
- **No file lock:** ASTra does not lock the `.docx` file on disk. A change made in the instant between the check and the write is not detected. Give each document one writer at a time.

## History (undo) defaults

ASTra stores history inside a `.astra` folder next to the document (or under `ASTRA_HISTORY_DIR` when set), using an embedded Git format. Git does not need to be installed.

| Way in | Default for file saves | How to enable |
| --- | --- | --- |
| AI assistant (MCP) | **On** | Automatic when saving to a file. |
| Python SDK (`Astra`) | **On** | Automatic when saving to a file. |
| Terminal (`astra`) | **Off** | Run `astra history <file> --init` (alias `--track`) before editing. |
| TypeScript `Document` | **Off** | Pass `{ history: true }` to `Document.open` or `Document.create`. |
| In-memory / low-level `DocxParser` | **None** | Save to a file with history enabled. |

## Viewing, reverting, and redoing

History is append-only: reverting writes a new commit rather than deleting history.

- **Terminal:** `astra history <file>`, `astra preview-revert <file> --steps 1`, `astra revert <file> --steps 1`, `astra redo <file>`.
- **MCP / Python:** `get_document_history`, `preview_revert`, `revert_document`, `redo_document` (Python: `history()`, `preview_revert()`, `revert()`, `redo()`).
- **TypeScript `Document`:** `doc.history()`, `doc.previewRevert()`, `doc.revert()`, `doc.redo()`.

After a revert, node IDs may change. Inspect or search again before editing.

After another program changes a file, `astra revert` and `astra redo` refuse and write nothing. Run `astra history <file> --record` to record the file as it is now, then revert. A revert made before that can no longer be redone.

The same holds for `revert_document`, `redo_document` and the libraries: when the file holds changes that no saved version has, also one that was opened again after another program wrote it, they fail with `E_CONFLICT`. With `overwrite: true` the file as it is now is saved as a version first.

A command that writes a file keeps its permissions.

## Exact original recovery

When a history is created on a document that already exists on disk, ASTra saves the exact original bytes and verifies their SHA-256 checksum on recovery.

- **Terminal:** `astra history <file> --export-original original.docx` writes the exact original to a new file (`--force` overwrites an existing destination). `astra history <file> --restore-original` replaces the working file after checking it matches history.
- **MCP / Python / TypeScript:** `export_original_document` / `restore_original_document` (`export_original()` / `restore_original()`, `exportOriginal()` / `restoreOriginal()`).

Normal saves, `revert`, and `redo` may reserialize the `.docx` archive; only original recovery guarantees identical original bytes.

## Retention and privacy warning

The `.astra` folder keeps earlier versions of the document and, when captured, the exact original bytes. **Sanitizing a document cleans only the working file — it does not remove sensitive text from `.astra` history or the captured original.** If earlier content must not remain on disk, remove the `.astra` folder (or store history in a controlled directory via `ASTRA_HISTORY_DIR`).

History size limits default to 1,000 commits (`ASTRA_HISTORY_MAX_COMMITS`) and 500 MB per document (`ASTRA_HISTORY_MAX_SIDECAR_BYTES`). When a limit is reached, recording fails with `E_QUOTA`.
