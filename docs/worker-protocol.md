# ASTra worker protocol (version 1)

`astra --stdio-worker` runs ASTra as a long-lived process that a program other than an MCP client can drive: a Python or .NET host, a test harness, an editor plug-in. It serves the same tools as the MCP server (`astra mcp`), with the same parameters and results. Parsed documents stay in memory between requests, so a request pays no start-up cost.

```
astra --stdio-worker [--allowed-dir <dir>]... [--max-documents <n>] [--max-memory-mb <n>] [--show-paths]
```

The worker reads **one JSON object per line** on standard input and writes **one JSON object per line** on standard output. Lines end with `\n` and use UTF-8. Standard output carries protocol lines only; logs go to standard error. The worker exits with code 0 when standard input ends or after a `shutdown` request, and closes every open document first.

`--allowed-dir` names the folders that documents and result files may use, as for the MCP server (also `ASTRA_EXTRA_DOC_ROOTS`). `--max-documents` (default 10) and `--max-memory-mb` (default 200) limit the documents open at once. When the worker is full, an open closes the oldest document without unsaved edits; when every one has unsaved edits, the open fails with `E_QUOTA`, and `new_document` fails before it writes the file. `--show-paths` puts real host paths in error messages instead of `[redacted-path]`, for a client that is a program on the same machine rather than a model. Any other option is refused with exit code 2.

## Start

The first line is always the `ready` message:

```json
{"type":"ready","protocol":1,"server":"astra-worker","version":"0.6.0","pid":4242,
 "tools":["open_document","inspect_document","..."],
 "limits":{"maxLineBytes":67108864,"defaultTimeoutMs":120000,"maxInlineBytes":4194304,"maxInFlight":16}}
```

`protocol` is the version of this document. It rises only when a message changes in a way that an older client cannot read. A client may check it with `hello` (below). `limits` are the values in force for this worker.

## Requests and responses

A request:

```json
{"id":"7","method":"execute_batch","params":{"sessionId":"sess_...","operations":[...]},"timeoutMs":30000,"resultPath":"/work/out.json"}
```

One field of `inspect_document` belongs to this protocol and is not part of the MCP tool: `"everyRow": true` answers with the whole document at once, however long it is. The Python `doc.inspect()` uses it.

| Field | Meaning |
|---|---|
| `id` | String or number, chosen by the client. Required. It comes back in the response exactly as sent, with the same type. The number `8` and the string `"8"` are two different ids. Reusing the id of a request that has not finished is refused. `cancel` names a request by an id of the same type. |
| `method` | A tool name or a control method (below). Required. |
| `params` | An object: the parameters of the tool, as for the MCP tool of that name. Omitted means `{}`. |
| `timeoutMs` | Optional time limit for this request, from the moment the worker has read it, including any wait for its turn. Default `defaultTimeoutMs`. |
| `resultPath` | Optional absolute path inside an allowed folder. Symbolic links are resolved first: a link inside an allowed folder that leads out of it is refused with `E_SANDBOX`. The result is written there and the response names the file. |
| `onlyRoots` | Optional list of folders. The request then reaches these folders and no other (only those inside what the worker allows; an empty list: no file at all). The Python SDK sends it for an agent's calls. |

A response always has `"type":"response"` and the request's `id` (`null` when the line could not be read), and one of two forms:

```json
{"type":"response","id":"7","ok":true,"result":{...}}
{"type":"response","id":"7","ok":false,"error":{"code":"E_VALIDATION","message":"...","remedy":"..."}}
```

`result` is exactly what the MCP tool returns. When the tool answers `ok:false`, the worker gives its `code`, `message` and `remedy` as `error`, and the rest of the tool's answer as `error.details` (for a failed batch: `operationErrors`, each with its `operationIndex`, `error` and `hint`, and `rollbackTriggered`).

Responses may arrive in a different order from the requests. Requests that name the same `sessionId` run one after another in the order they were sent; requests for different sessions, and requests with no session (`open_document`, `new_document`), run together, at most `maxInFlight` at a time.

## Control methods

| Method | Params | Result |
|---|---|---|
| `hello` | `{"protocol":[1]}` — the versions the client speaks | `{"protocol":1}`, or `E_VERSION` when none match |
| `ping` | none | `{"pong":true}` |
| `tools` | none | `{"tools":[...]}` |
| `cancel` | `{"id":"<id of the request>"}` | `{"cancelled":true}` when the request was still running or waiting, else `false` |
| `open_bytes` | `{"path":"<staged .docx inside an allowed folder>","author":"...","stripMacros":false}` | `{"ok":true,"sessionId":"...","revision":1,"validation":{...}}`: the file is read once into a session with no path and no history, and the client may delete it. Not a tool |
| `sanitize_copy` | `{"path":"<staged .docx>","outPath":"<file to write>", ...the choices of sanitize_document}` | `{"ok":true,"report":{...}}`: a cleaned copy of a file, written without opening a session. Not a tool |
| `shutdown` | none | `{"closing":true}`; requests already accepted finish, then the worker closes the documents and exits |

## Errors

Every error has a `code`, a `message` and, where there is one, a `remedy`. Tool errors keep the codes of the MCP server (`E_VALIDATION`, `E_NOT_FOUND`, `E_SANDBOX`, `E_IO`, `E_LIMIT`, ...). The worker adds:

| Code | When |
|---|---|
| `E_PROTOCOL` | The line is not JSON, lacks `id` or `method`, has a `params` that is not an object, is longer than `maxLineBytes` (the line is skipped and the worker goes on), or reuses a running id |
| `E_METHOD` | The method is neither a control method nor a tool |
| `E_VALIDATION` | The parameters do not match the tool's schema |
| `E_VERSION` | `hello` named no protocol that this worker speaks |
| `E_TIMEOUT` | The time limit passed before the response |
| `E_CANCELLED` | The client cancelled the request |
| `E_SANDBOX` | `resultPath` is outside the allowed folders |
| `E_SHUTTING_DOWN` | A request came after `shutdown` or the end of input |
| `E_INTERNAL` | An unexpected failure; `message` has the first line only |

`E_TIMEOUT` and `E_CANCELLED` carry `maybeApplied`. It is `false` when the request had not started, so nothing was done. It is `true` when the work had started: it **cannot be stopped midway and may still complete**, so read the document again before retrying. The worker still holds the document's turn until that work ends, so a retry never runs alongside it.

## Time limits

Each request has a limit (`timeoutMs`, else the default of 120 s, at most 24 h). The limit includes the wait for a free slot. There is no limit on the worker itself: it lives until the client ends it.

## Large payloads

Do not put a large file inside a line. Documents go by path (`path`, `outPath`, `filePath` in the tool parameters, inside an allowed folder). A result larger than `maxInlineBytes` is written to a file in a private folder (mode 0600) and the response is

```json
{"type":"response","id":7,"ok":true,"resultPath":"/tmp/astra-worker-.../result-1-n_7.json","bytes":5242880}
```

The client reads and deletes the file. With `resultPath` in the request, the result always goes to that file. A line longer than `maxLineBytes` is answered with `E_PROTOCOL` and skipped.

## Example session

```
> {"id":"1","method":"hello","params":{"protocol":[1]}}
< {"type":"response","id":"1","ok":true,"result":{"protocol":1}}
> {"id":"2","method":"open_document","params":{"path":"/work/report.docx"}}
< {"type":"response","id":"2","ok":true,"result":{"ok":true,"sessionId":"sess_..."}}
> {"id":"3","method":"execute_batch","params":{"sessionId":"sess_...","operations":[{"action":"replace","target":"3FC95CAC","find":"Q3","text":"Q4"}]}}
< {"type":"response","id":"3","ok":true,"result":{"ok":true,"appliedCount":1}}
> {"id":"4","method":"save_document","params":{"sessionId":"sess_..."}}
< {"type":"response","id":"4","ok":true,"result":{"ok":true}}
> {"id":"5","method":"shutdown"}
< {"type":"response","id":"5","ok":true,"result":{"closing":true}}
```

## Stability

Within protocol 1, new tools, new fields in results and new error codes may appear; a client ignores what it does not know. Changing the meaning of a message, removing a field, or changing the framing raises `protocol`. `tests/unit/stdio-worker.test.ts` runs this document's behaviour against the implementation in `packages/mcp-server/src/worker.ts`.
