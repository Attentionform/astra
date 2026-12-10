# Server mode

`astra serve --http` serves the ASTra tools over HTTP, so that a web or mobile app can use a document engine that it cannot run itself. The tools are the ones of the [MCP server](mcp-specification.md), with the same parameters and the same answers. A Docker image holds the program with LibreOffice and fonts for rendering.

**Licence boundary.** Running this server for your own app and your own users' documents inside a product with substantial features of its own is covered by the licence terms in [LICENSING.md](../LICENSING.md). Hosting ASTra for other people, or exposing a thin API or MCP wrapper over it, is a competing offering and needs its own licence. Read the licence before you put this server on a network.

## Start it

```bash
openssl rand -hex 32 > token
astra serve --http --token-file token          # http://127.0.0.1:8787
```

The token comes from `--token-file` or the environment variable `ASTRA_SERVER_TOKEN`, and has at least 24 characters. It is never taken from an option, so it does not show in a process list. Without a token the server does not start.

The server speaks plain HTTP and listens on `127.0.0.1`. To reach it from another machine, use `--host`, and put a proxy with TLS in front of it. Do not expose the plain port.

| Option | Default | Meaning |
|---|---|---|
| `--host <addr>` | `127.0.0.1` | The address to listen on. |
| `--port <n>` | `ASTRA_PORT`, else `8787` | The port; `0` picks a free one. |
| `--token-file <file>` | | The file that holds the token. |
| `--work-dir <dir>` | a new private folder | Where the session folders go. |
| `--max-upload-mb <n>` | `25` | The largest uploaded document or file. |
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

An error has the form `{"ok":false,"code":"E_…","message":"…","remedy":"…"}`. The status follows the code: 400 `E_VALIDATION`, 401 `E_AUTH`, 403 `E_SANDBOX`, 404 `E_NOT_FOUND` and `E_SESSION`, 409 `E_STATE` and `E_CONFLICT`, 413 `E_LIMIT`, 429 `E_QUOTA`, 503 `E_BUSY`, 504 `E_TIMEOUT`. After a 504 the work may still complete, so read the document before you repeat an edit.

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

- **Authentication is required.** A wrong or missing token gets 401. The token is compared in constant time. An address that sends ten wrong tokens in a minute is refused for the rest of that minute.
- **One private folder for each session.** A document and the files of its session live in a folder that only the server process can enter. Two sessions never share a folder, and closing a session, or an idle session expiring, deletes the folder.
- **A client names files, never places.** A parameter that is a path (`path`, `allowedDir`, `filePath`, `inPath`) is refused with 403. An output name (`outPath`) must be a plain file name, such as `export.pdf`, and is written in the session folder. `visual_inspect` writes its page images in the session folder (its `outputDir` is refused); each image it names downloads with `GET /v1/documents/<sessionId>/files/<name>`. Images for an operation are uploaded first and named by that plain name. The answers never contain a folder of the server.
- **Limits.** Upload size (also when the length is not declared), JSON size, request time, concurrent requests, open sessions, and the bytes in a session folder. Archives are checked at open for size and compression ratio, so a zip bomb is refused and leaves nothing behind. Regular-expression searches have a time budget.
- **No network loading.** `allowNetworkReferences: true` is refused unless the operator started the server with `--allow-network-references`.
- **Browsers.** No cross-origin call is allowed unless `--cors-origin` names one origin.

The tests (`tests/unit/http-server.test.ts`) run these against a listening server: path traversal, oversized and streamed bodies, a zip bomb, an XML external entity and an entity expansion, a catastrophic pattern, parallel requests, session and size limits, idle expiry and the throttle.

## Docker

The image holds the program, its validator, LibreOffice, Poppler and fonts, and runs as user 10001. CI builds it from the Linux release archive and drives it over HTTP (`scripts/docker-smoke.mjs`).

```bash
tar -xzf astra-<version>-linux-x64.tar.gz
docker build -f docker/Dockerfile -t astra-server astra-<version>-linux-x64
docker run --rm -p 127.0.0.1:8787:8787 \
  -e ASTRA_SERVER_TOKEN="$(openssl rand -hex 32)" \
  --read-only --tmpfs /work:uid=10001,mode=0700 --tmpfs /tmp --tmpfs /home/astra:uid=10001 \
  --cap-drop ALL --security-opt no-new-privileges --memory 2g --pids-limit 256 \
  astra-server
```

To serve on another port, set `-e ASTRA_PORT=<n>` (and publish that port): the server and the image's health check both read it. A `--port` option added to the command would move the server but not the health check, and Docker would mark the container unhealthy.

The memory and process limits belong to the container: set them with `--memory` and `--pids-limit` to what your load needs. A render of a large document uses much more memory than an edit.
