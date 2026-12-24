# OEM and multi-tenant embedding

How to embed ASTra inside your own SaaS product, internal platform, or AI agent backend — covering both SDK layers (TypeScript and Python), HTTP server mode, tenant isolation, limits, and licensing.

## Pick your integration architecture

| Pattern | Best for | Pros | Watchouts |
| --- | --- | --- | --- |
| **TypeScript in-process** (`@attentionform/astra-engine` + `/agent`) | Node.js backends, agent platforms, serverless/container workers | Lowest latency, zero extra process, direct `Buffer` APIs, `createAgentToolkit` with `roots: []` | Requires Node.js 22.19+; validator still runs as a child executable |
| **Python SDK worker pool** (`attentionform-astra`) | Python/FastAPI/Celery backends, AI frameworks | Bundled binary + validator wheels (no Node/.NET install), sync & async APIs, matching `AgentTools` | Runs an `astra --stdio-worker` subprocess; tune `workers`, `max_documents`, and `max_memory_mb`; no Alpine/musl |
| **HTTP server container** (`astra serve --http`, Docker) | Polyglot backends, strict OS/container isolation, web/mobile clients | One hardened container (`tini`, bearer token, per-session `0700` dirs, LibreOffice + Poppler included) | Network hop + upload/download overhead; you manage horizontal scaling and auth in front of it |

All three paths run the same engine, the same 22 MCP tools, and the same 28 batch operations.

## Multi-tenant buffer-only mode (`roots: []`)

In a multi-tenant product, never expose a shared host directory to AI models or untrusted requests.

### TypeScript (`Document` + `createAgentToolkit`)

Pass `roots: []` (or omit `roots`). Tools that read or write host paths (`open_document`, `save_document`, `import_document`, `export_original_document`) are removed from the tool list, `export_document` drops `outPath` and PDF output, and `compose_document` accepts data URLs only.

```typescript
import { Document } from '@attentionform/astra-engine';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';

async function runTenantEdit(uploadBytes: Buffer, promptRun: (kit: ReturnType<typeof createAgentToolkit>, sessionId: string) => Promise<void>) {
  const kit = createAgentToolkit({
    roots: [],
    profile: 'full',       // or 'edit' to allow only insert, replace, delete, style
    author: 'Contract AI',
    maxSessions: 8,
    maxMemoryMb: 200,
  });

  try {
    const doc = await Document.open(uploadBytes, { author: 'Contract AI' });
    const sessionId = kit.adopt(doc);     // share this in-memory doc with the agent
    await promptRun(kit, sessionId);      // model calls kit.call(name, input)
    return await doc.toBuffer();          // validated before bytes leave memory
  } finally {
    await kit.closeAll();
  }
}
```

### Python (`Astra(roots=[])` + `AgentTools`)

```python
from attentionform_astra import Astra

def run_tenant_edit(upload_bytes: bytes, run_model) -> bytes:
    with Astra(roots=[], max_documents=8, max_memory_mb=200) as astra:
        doc = astra.open_bytes(upload_bytes, author="Contract AI")
        tools = astra.agent_tools("full")   # or "edit"
        session_id = tools.adopt(doc)
        run_model(tools, session_id)        # model calls tools.call(name, args)
        return tools.document(session_id).to_bytes()
```

**Important implementation note:** in Python, `open_bytes()` currently writes through a private temporary folder owned by that `Astra` instance (deleted when `Astra` closes). Create one `Astra` instance per tenant boundary (or recycle short-lived instances) rather than assuming zero disk touch, and never pass `path` parameters from end users.

## Isolation, limits, and operational checklist

1. **One writer per document:** ASTra checks `E_CONFLICT` with a SHA-256 fingerprint before writing, without holding an OS file lock. Coordinate concurrent edits to the same stored document in your database/object store (for example optimistic locking or a queue).
2. **Enforce session and memory quotas:** set `maxSessions`/`maxMemoryMb` (TypeScript) or `max_documents`/`max_memory_mb` (Python). When full, clean sessions may be evicted; if every open session has unsaved edits, ASTra refuses new opens with `E_QUOTA`.
3. **Never forward raw paths or host errors:** `createAgentToolkit` and `AgentTools` already redact absolute paths in error messages to `[redacted-path]`. Keep `roots: []` in multi-tenant APIs so tenants cannot probe each other's directories.
4. **Sanitize before external delivery:** strip metadata, revisions, comments, and EXIF when exporting final deliverables. Remember `.astra` history folders (if enabled for file-based flows) retain pre-sanitize content.
5. **HTTP server hardening:** run behind TLS, pass a strong `ASTRA_SERVER_TOKEN` (24+ chars), pin the container image, keep `--read-only` with bounded tmpfs mounts, and delete sessions promptly (`DELETE /v1/documents/{sessionId}`). See [Server mode](server-mode.md).
6. **Platform & signing notes:** Linux glibc 2.31+ (`manylinux_2_28`), macOS 13+, Windows 10+ on x64/arm64. Alpine/musl is not supported. Standalone binaries are currently unsigned — prefer npm, PyPI, or the container image in locked-down production environments.

## Licensing for embedded products (`BUSL-1.1`)

- **Free while product revenue is under USD 250,000:** embedding ASTra inside a product or service with substantial functionality of its own is free under Small Product Use (regardless of company headcount). Your staff's internal use is judged separately.
- **Embedded license above USD 250,000:** priced by the yearly revenue of the product/edition that includes ASTra, starting at USD 2,000/year. One Embedded license also covers up to 49 staff for internal use.
- **Competing offerings always require a commercial license:** hosting ASTra as a standalone service, exposing a thin API or MCP wrapper around ASTra's operations, or shipping an editor whose value is mainly ASTra requires a commercial license at any revenue.
- **End-to-end integration help:** if you want help wiring ASTra into your tech stack, building custom templates and document automation pipelines, deploying on your infrastructure, and handing over a production-ready setup, ask about **Enterprise solutions** (scoped and quoted by project separately from licenses and support plans).

See [For companies](companies.md), [LICENSING.md](../LICENSING.md), and [Pricing](https://attentionform.com/pricing).
