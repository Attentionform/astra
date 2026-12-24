# Errors and settings

Reference for engine error codes, Python exceptions, `astra.json` project defaults, and environment variables.

## Error codes

Handle failures by `code`, not by message text. Every coded error carries a `code`, a `message`, and a `remedy`.

| Code | Meaning | Default remedy |
| --- | --- | --- |
| `E_VALIDATION` | Invalid input, schema error, unknown field, or unreadable package. | Re-inspect the document, fix the input, and retry. |
| `E_SESSION` | Unknown, closed, or expired session ID. | Open the document first to get an active session. |
| `E_QUOTA` | Batch, history, session, or regex time limit reached. | Split batches (max 500 operations), close unused sessions, or simplify regexes. |
| `E_IO` | File missing, unreadable, or unwritable. | Check the path and permissions and retry. |
| `E_CONFLICT` | File changed on disk outside the session, existing destination without `force`, a revert or redo that would drop changes history does not hold, or busy/locked history. | Reopen the file, save to another path, or pass `overwrite: true` / `force: true`. |
| `E_NOT_FOUND` | Missing node ID, comment ID, path, or empty redo stack. | Verify the ID or path exists and retry. |
| `E_SANDBOX` | Path is outside allowed folders (or crosses a symlink boundary), network loading was asked for and not allowed, or the session folder is not yours alone. | Keep the path inside `--allowed-dir` / `roots`. |
| `E_LIMIT` | Archive uncompressed size or compression ratio limit exceeded, or a size limit of the HTTP server (such as `--max-xml-mb`). | Raise `ASTRA_MAX_RATIO` / `ASTRA_MAX_UNCOMPRESSED_BYTES` or use a smaller file. |
| `E_SECURITY` | Blocked content (XXE, unsafe relationship, references that cannot be checked before a render). | Remove the blocked content or handle the file in a sandbox. |
| `E_STATE` | Operation invalid in the current state (for example, saving an in-memory document without a path). | Check live vs saved state and retry. |
| `E_DEPENDENCY` | Missing optional dependency (LibreOffice, Word on Windows, Poppler) or unsupported call environment. | Install the missing tool (`astra doctor` reports what is missing) and retry. |
| `E_NEEDS_CHOICE` | Sanitize needs to know what to do with tracked changes, comments, macros or hidden text. Nothing changed. | Say `profile: "recipient"`, or `revisions`, `comments`, `macros`, `hiddenText`. |
| `E_RENDER` | LibreOffice or Word failed or did not finish while drawing. Nothing was written. | Retry, repair the document in Word, or export to HTML. |
| `E_TIMEOUT` | A request did not finish in time; the work may still complete. | Read the document before you repeat an edit. |
| `E_BUSY` | The HTTP server is at its limit of concurrent requests. | Try again in a moment. |
| `E_USAGE` | The command line was used wrongly (exit code 2). | Run the command with `--help`. |
| `E_AUTH` | Missing, invalid, or throttled server bearer token. | Provide a valid token (`--token-file` or `ASTRA_SERVER_TOKEN`) and retry. |

HTTP server mode (`astra serve --http`) maps these codes to HTTP status codes; see [Server mode](server-mode.md).

### Python exceptions

In `attentionform_astra`, errors derive from `AstraError(code, message, remedy, details, maybe_applied)`:

| Exception | Codes |
| --- | --- |
| `ValidationError` | `E_VALIDATION` |
| `BatchError` (subclass of `ValidationError`) | `E_VALIDATION` from a failed batch (nothing applied) |
| `NotFoundError` | `E_NOT_FOUND` |
| `SandboxError` | `E_SANDBOX` |
| `SessionError` | `E_SESSION`, `E_STATE` |
| `NeedsChoiceError` | `E_NEEDS_CHOICE` |
| `RenderError` | `E_RENDER` |
| `WorkerTimeout` | `E_TIMEOUT` (`maybe_applied` may be `True`) |
| `WorkerCrashed` | Worker process exited unexpectedly (unsaved edits lost) |
| `WorkerStartError` | Worker program could not start |

## Project defaults (`astra.json`)

The command line looks for `astra.json` in the working folder and walks up parent folders, stopping before the home folder. Files owned by another user are skipped. Explicit flags always win over `astra.json`.

Only the command line reads `astra.json`. It never widens allowed folders (`allowedDir` / `allowedDirs` keys are refused). Paths inside `astra.json` must stay within the folder containing `astra.json`.

| Key | Flag equivalent | Notes |
| --- | --- | --- |
| `styleGuide` | `--style-guide` | Bundled guide name or relative `.md` path inside the config folder. |
| `template` | `--template` | Built-in template name, or `.docx`/`.dotx`/`.docm`/`.dotm`/`.md` path inside the config folder. |
| `author` | `--author` | Default author for tracked changes and comments (max 128 characters). |
| `pageSize` | `--page-size` | Paper name or `WxH[unit]` size. |
| `orientation` | `--landscape` / `--portrait` | `portrait` or `landscape`. |
| `margins` | `--margins` | Margin length or comma-separated sides. |

Run `astra config show` to see which file and values apply in the current folder.

## Environment variables

Command-line flags and explicit API options override these environment variables.

| Variable | Meaning |
| --- | --- |
| `ASTRA_OFFICE_VERSION` | Schema version for validation (`Office2007`..`Office2021`, `Microsoft365`; default `Office2019`). |
| `ASTRA_STRICT_VALIDATION` | Set to `1` to refuse all validator errors on save (MCP/server). |
| `ASTRA_OPEN_VALIDATION_TIMEOUT_MS` | Wait time for validation on `open_document` in ms (default `5000`; `0` skips). |
| `ASTRA_AUTHOR` | Default author for tracked changes and comments when an operation omits one. |
| `ASTRA_EXTRA_DOC_ROOTS` | Delimiter-separated allowed folders for MCP/worker (replaces defaults; ignored by HTTP server requests). |
| `ASTRA_HISTORY_DIR` | Store `.astra` history folders under this directory instead of beside each document. |
| `ASTRA_HISTORY_MAX_COMMITS` | Max commits per document history (default `1000`, max `100000`). |
| `ASTRA_HISTORY_MAX_SIDECAR_BYTES` | Max bytes per document history folder (default `500 MB`, max `5 GB`). |
| `ASTRA_REDO_MAX_DEPTH` | Max entries on the session redo stack. |
| `ASTRA_REDO_MAX_BYTES` | Max bytes on the session redo stack. |
| `ASTRA_MAX_RATIO` | Max zip decompression ratio (default `100`). |
| `ASTRA_MAX_UNCOMPRESSED_BYTES` | Max total uncompressed archive bytes (default `200 MB`). |
| `ASTRA_RENDERER` | PDF renderer choice: `auto`, `word` (Windows only), or `libreoffice`. |
| `ASTRA_PDF_TO_IMAGE` | Rasterizer choice: `auto`, `windows`, or `poppler`. |
| `ASTRA_ALLOW_NETWORK_REFERENCES` | Set to `1` to let renderers load network references. The MCP server refuses `allowNetworkReferences: true` without it. Ignored by the HTTP server unless `--allow-network-references` is set. |
| `ASTRA_SHOW_MARKUP` | Set to `1` to draw tracked changes and comments in renders. |
| `ASTRA_REPRODUCIBLE` / `SOURCE_DATE_EPOCH` | Pin timestamps, IDs, and properties for byte-identical output. |
| `ASTRA_NO_REPRODUCIBLE` | Set to `1` to force real dates and IDs even when reproducible variables are set. |
| `ASTRA_TMPDIR` | Private temporary directory for render/PDF failure scratch copies. |
| `ASTRA_DEBUG` | Set to `1` (or pass `--verbose`) to include raw stack traces in error text. |
| `ASTRA_BIN` | Python SDK override: path or command name for the `astra` binary. |
| `OOXML_VALIDATOR_CLI` | Explicit path to the native `ooxml-validator` binary. |
| `ASTRA_SERVER_TOKEN` | Bearer token for `astra serve --http` (min 24 characters). |
| `ASTRA_PORT` | Listen port for `astra serve --http` and the container health check (default `8787`). |
| `ASTRA_SESSION_DIR` / `ASTRA_SESSION_IDLE_MS` | Directory and idle timeout for `astra session` background daemon. |
| `ASTRA_VISUAL_NO_FALLBACK_DIRS` | Set to `1` to disable fallback search directories for renderers. |
| `ASTRA_ALLOW_CLIENT_SESSION_IDS` | Allow caller-chosen session IDs in session store. |
| `ASTRA_UPDATE_CHECK` | Set to `off` to stop the daily check for a newer version. |
| `ASTRA_DOWNLOAD_BASE` | Another release address for the install scripts and `astra update`. |
| `ASTRA_INSTALL_DIR` / `ASTRA_VERSION` | Folder and version for the install scripts. |
| `ASTRA_SERVER_SECOND_TOKEN` | A second server token, for changing the token. |
| `ASTRA_KEEP_FAILED_TEMP` | Set to `1` to keep the temporary copy of a failed export for a bug report. |
