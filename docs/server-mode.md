# Server mode

`astra serve --http` serves the ASTra tools over HTTP, so that a web or mobile app can use a document engine that it cannot run itself. The tools are the ones of the [MCP server](mcp-specification.md), with the same parameters and the same answers. A Docker image holds the program with LibreOffice and fonts for rendering.

**Licence boundary.** Running this server for your own app and your own users' documents inside a product with substantial features of its own is covered by the licence terms in [LICENSING.md](../LICENSING.md). Hosting ASTra for other people, or exposing a thin API or MCP wrapper over it, is a competing offering and needs its own licence. Read the licence before you put this server on a network.

## Start it

```bash
(umask 077 && openssl rand -hex 32 > token)
astra serve --http --token-file token          # http://127.0.0.1:8787
```

The token comes from `--token-file` or the environment variable `ASTRA_SERVER_TOKEN`, and has at least 24 characters (not blank or one repeated character). On Linux and macOS the server warns when other users can read the token file; keep it yours alone (`chmod 600`). It is never taken from an option, so it does not show in a process list. Without a valid token the server does not start.

To change the token with no request refused, give the server the new one as a second token (`--second-token-file` or `ASTRA_SERVER_SECOND_TOKEN`), restart it, move your callers to the new token, then make it the only one. Both work while both are given.

With `--cors-origin` the server warns at the start: a token that a web page holds can be read by whoever opens the page.

Once it listens, the server writes its address to standard error (`astra: serving http://127.0.0.1:8787 …`), not to standard output; with `--port 0`, read the port from that line.

The server speaks plain HTTP and listens on `127.0.0.1`. To reach it from another machine, use `--host`, and put a proxy with TLS in front of it. Do not expose the plain port.

| Option | Default | Meaning |
|---|---|---|
| `--host <addr>` | `127.0.0.1` | The address to listen on. |
| `--port <n>` | `ASTRA_PORT`, else `8787` | The port; `0` picks a free one. |
| `--token-file <file>` | | The file that holds the token. |
| `--second-token-file <file>` | | A second token that is taken as well, for changing the token. |
| `--work-dir <dir>` | a new private folder | Where the session folders go. |
| `--max-upload-mb <n>` | `25` | The largest uploaded document or file. |
| `--max-xml-mb <n>` | `32` | The most XML one document may unpack to; all open documents together may hold four times this. A larger upload gets 413, one that does not fit gets 429. Reading XML takes many times its size in memory. |
| `--max-sessions <n>` | `32` | Open documents; the next upload gets 429. |
| `--max-concurrent <n>` | `8` | Requests that run at once; the next gets 503 with `Retry-After`. |
| `--timeout-ms <n>` | `120000` | The longest request. |
| `--session-idle-ms <n>` | `900000` | A session that nobody uses for this long is closed and deleted. |
| `--cors-origin <origin>` | none | One origin that browsers may call from. |
| `--allow-network-references` | off | Let a renderer load what a document names on the network. |

## The interface

Every request but `/healthz` carries `Authorization: Bearer <token>`. Bodies and answers are JSON, except for files.

| Request | What it does |
|---|---|
| `GET /healthz` | `{"ok":true}`. No token. |
| `GET /v1/tools` | The tool names. |
| `POST /v1/documents` | The body is a `.docx`. Opens it and answers as `open_document` does, with the `sessionId`. |
| `POST /v1/tools/<tool>` | The body is the JSON parameters of the MCP tool; the answer is its result. |
| `POST /v1/tools/new_document` | Makes a new document in a session of its own and answers with its `sessionId`, as an upload does. Give `template` and `page`; the server names the file, so `outPath` and `sessionId` are refused. |
| `GET /v1/documents/<sessionId>/file` | Saves the document and returns it. |
| `PUT /v1/documents/<sessionId>/files/<name>` | Uploads a file (an image for an operation) into the session. |
| `GET /v1/documents/<sessionId>/files/<name>` | Downloads a file that a tool wrote (an export, a render). |
| `DELETE /v1/documents/<sessionId>` | Closes the session and deletes its files. |

An error has the form `{"ok":false,"code":"E_…","message":"…","remedy":"…"}`. The status follows the code: 400 `E_VALIDATION`, 401 `E_AUTH`, 403 `E_SANDBOX`, 404 `E_NOT_FOUND` and `E_SESSION`, 409 `E_STATE`, `E_CONFLICT` and `E_NEEDS_CHOICE`, 413 `E_LIMIT`, 429 `E_QUOTA`, 502 `E_RENDER` (LibreOffice or Word failed or did not finish), 503 `E_BUSY`, 504 `E_TIMEOUT`. After a 504 the work may still complete, so read the document before you repeat an edit.

```bash
curl -H "Authorization: Bearer $TOKEN" --data-binary @in.docx http://127.0.0.1:8787/v1/documents
# {"ok":true,"sessionId":"sess_…", …}
curl -H "Authorization: Bearer $TOKEN" -H 'Content-Type: application/json' \
  -d '{"sessionId":"sess_…","operations":[{"action":"insert","type":"paragraph","text":"Hello","anchor":"end"}]}' \
  http://127.0.0.1:8787/v1/tools/execute_batch
curl -H "Authorization: Bearer $TOKEN" -o out.docx http://127.0.0.1:8787/v1/documents/sess_…/file
```

The tools `open_document` and `import_document` read a file of the server by path, so they are not served: a client opens a document by uploading it.

## What the server does for safety

- **Authentication is required.** A wrong or missing token gets 401. The token is compared in constant time. An address that sends ten wrong tokens in a minute gets 429 for further wrong tokens until the minute ends. A valid token is always served, so one caller behind a shared proxy cannot lock out the others. This limit only quiets a caller that keeps sending wrong tokens; the defence against guessing is a long random token, and per-client rate limiting belongs at your TLS proxy.
- **One token reaches every session.** The token is a credential between your own backend and this server, never for a browser or an end user. Your backend signs in your users, keeps which `sessionId` belongs to whom, and calls this server for them. Where one customer must be strictly apart from another, run one server for each.
- **One private folder for each session.** On Linux and macOS, the work folder and session folders are locked to mode `0700` and files to mode `0600`. On Windows, the server cannot set or verify NTFS folder permissions (ACLs) for `--work-dir` or `--token-file`: make sure those paths grant access only to the account running the server, or run the server in the Linux container. Two sessions never share a folder, and closing a session, or an idle session expiring, deletes the folder.
- **A client names files, never places.** A parameter that names a file or folder of the server (`path`, `allowedDir`, `filePath`, `inPath`) is refused with 403 `E_SANDBOX`. `new_document` accepts only built-in template names over HTTP, never a file path. An inherited `ASTRA_EXTRA_DOC_ROOTS` is ignored for HTTP requests. An output name (`outPath`) must be a plain file name, such as `export.pdf`, and is written in the session folder; a path there is answered with 400 `E_VALIDATION`. `visual_inspect` writes its page images in the session folder (its `outputDir` is refused with 400); each image it names downloads with `GET /v1/documents/<sessionId>/files/<name>`. Images for an operation are uploaded first and named by that plain name. Error messages hide host paths, and answers never contain a folder of the server.
- **Limits.** Upload size (also when the length is not declared), JSON size, request time, concurrent requests, open sessions, the bytes in a session folder, and the XML that documents unpack to (`--max-xml-mb`). Archives are checked at open for size and compression ratio, so a zip bomb is refused and leaves nothing behind. Regular-expression searches have a time budget. Limit options must be whole numbers above 0 (only `--port` may be `0`).

If one regular-expression search runs too long, the server stops that search and reports a timeout. Other searches continue normally.
- **Timeouts and background work.** If a request passes `--timeout-ms`, the server answers 504 while the running work finishes, keeps its concurrency slot (and session slot for opens/creates) taken until it finishes, and cleans up any session it created afterward. Stopping a slow LibreOffice render in the middle (cancelling its child processes) is not yet supported by the server.
- **No network loading.** `allowNetworkReferences: true` is refused unless the operator started the server with `--allow-network-references`. Without that flag, an inherited `ASTRA_ALLOW_NETWORK_REFERENCES` environment variable is cleared and ignored.
- **Browsers.** No cross-origin call is allowed unless `--cors-origin` names one exact `http://` or `https://` origin (`*`, `null`, and paths are refused), and `Access-Control-Allow-Origin` is sent only when a request's `Origin` matches it (or is absent).
- **Memory and temporary files.** `maxSessionBytes` (200 MiB) and the session store's byte cap measure compressed `.docx` files on disk, not unpacked memory, AST trees, or LibreOffice render memory. On render or PDF failures, the engine may keep a copy of the document temporarily under `$ASTRA_TMPDIR` or, when unset, the system temporary folder (up to 20 items, 50 MiB, 24 hours), outside the session folder, and deleting the session does not remove it. Keep that folder on a private temporary folder or size-limited `tmpfs`; if you set `$ASTRA_TMPDIR`, point it at a directory owned by the server user. A failed export or render deletes its temporary copy of the document; `ASTRA_KEEP_FAILED_TEMP=1` keeps it for a bug report.

The tests (`tests/unit/http-server.test.ts`) run these against a listening server: path traversal, oversized and streamed bodies, a zip bomb, an XML external entity and an entity expansion, a catastrophic pattern, parallel requests, session and size limits, idle expiry and the throttle.

## Serving your own users

The server is a part of your backend. A browser or a mobile app talks to your backend, and your backend talks to the server:

1. Your backend signs the user in.
2. It uploads the user's document (`POST /v1/documents`) and keeps the `sessionId` with that user.
3. For each request of the user it checks that the `sessionId` is theirs, then calls the tool.
4. It downloads the saved file, stores it where your documents live, and closes the session (`DELETE`).

The server keeps nothing for later: a session lives in one server process, and ends when it is closed, idle too long, or the server stops. Keep the document itself in your own storage, and upload it again when you need it.

**Sizing.** Four numbers bound one server: `--max-sessions` (open documents, 32), `--max-concurrent` (requests at work at once, 8), `--max-upload-mb` (25) and `--max-xml-mb` (32). Edits and reads are quick; PDF export and page images start LibreOffice and take the most memory and processor time, so lower `--max-concurrent` when most requests render. A document takes much more memory unpacked than its file size. Measure with your own documents before you set the limits, and treat 429 (`E_QUOTA`, too many open documents) and 503 (`E_BUSY`, with `Retry-After`) as signals to wait or to add a server.

**More than one server.** A `sessionId` is known only to the server that made it. Send every request for a session to the same server, for example by keeping the server's address beside the `sessionId`. One server for each customer keeps customers strictly apart.

**Temporary files.** Set `$ASTRA_TMPDIR` to a private, size-limited folder that only the server user can read; see "Memory and temporary files" above for what is written there.

## Docker

The image holds the program, its validator, LibreOffice, Poppler and fonts, and runs as user 10001. CI builds it from the Linux release archive and drives it over HTTP (`scripts/docker-smoke.mjs`). To build it yourself, run this from a clone of the repository.

```bash
tar -xzf astra-<version>-linux-x64.tar.gz
docker build -f docker/Dockerfile -t astra-server astra-<version>-linux-x64
export ASTRA_SERVER_TOKEN="$(openssl rand -hex 32)"
docker run --rm -p 127.0.0.1:8787:8787 \
  -e ASTRA_SERVER_TOKEN \
  --read-only \
  --tmpfs /work:uid=10001,mode=0700,size=512m \
  --tmpfs /tmp:uid=10001,mode=0700,size=256m \
  --tmpfs /home/astra:uid=10001,mode=0700,size=64m \
  --cap-drop ALL --security-opt no-new-privileges --memory 2g --pids-limit 256 \
  astra-server
```

A variable set this way shows in `docker inspect`. Where that matters, mount the token as a secret that the container's user (uid 10001) can read, and add `--host 0.0.0.0 --work-dir /work --token-file <path>` after the image name. Temporary render files go under `/tmp`; the command above mounts it as a private, size-limited tmpfs. It uses `tini` as PID 1 to reap killed child processes (such as `soffice.bin`). The base image in `docker/Dockerfile` is pinned by digest; update it when you take a newer Debian. The default container command binds `0.0.0.0` so Docker port publishing works; always publish it on loopback (`-p 127.0.0.1:8787:8787`) behind a TLS proxy rather than exposing plain HTTP.

To serve on another port, set `-e ASTRA_PORT=<n>` (and publish that port): the server and the image's health check both read it. A `--port` option added to the command would move the server but not the health check, and Docker would mark the container unhealthy.

The memory and process limits belong to the container: set them with `--memory` and `--pids-limit` to what your load needs. Because `--max-sessions` and `--max-upload-mb` count compressed `.docx` bytes rather than unpacked RAM, lower `--max-sessions` (or raise `--memory`) when serving large documents or heavy renders under `--memory 2g`.
