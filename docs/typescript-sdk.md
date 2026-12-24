# TypeScript SDK & Agent Toolkit

`@attentionform/astra-engine` runs the ASTra engine directly inside Node.js (22.19 or newer) with no subprocess, no Word installation, and no network calls. It serves two audiences through five supported entry points:

- **Application developers:** `Document` (high-level checked editing, history, conflicts, exports) plus the lower-level `DocxParser` / `OperationEngine` APIs.
- **AI-agent builders:** `@attentionform/astra-engine/agent` (`createAgentToolkit`), exposing the same 22 tools, schemas, validation, and folder sandboxing as the MCP server with no transport layer.

## Supported entry points

| Import | Purpose |
| --- | --- |
| `@attentionform/astra-engine` | High-level `Document`, `AstraError`, `BatchError`, `DocxParser`, `OperationEngine`, `parseBatch`, `composeDocument`, `ToonGenerator`, validation, sanitizing, rendering, style guides, and original recovery. |
| `@attentionform/astra-engine/agent` | `createAgentToolkit` for AI agents (`read`, `edit`, and `full` profiles, OpenAI/Anthropic schemas, sandboxed `roots`, `roots: []` in-memory mode, path redaction). |
| `@attentionform/astra-engine/history` | Git-format history helpers (`getHistory`, `checkoutCommit`, `trackedPredicateFor`). |
| `@attentionform/astra-engine/ooxml` | Package repair (`normalizePackage`, `previewNormalizations`). |
| `@attentionform/astra-engine/search` | Document-wide search (`searchDocument`). |

Do not import from `@attentionform/astra-engine/internal`; it has no stability promise.

## Developer side: `Document`

Use `Document` for application code. It serializes calls on one open file, applies every batch atomically, checks the Office Open XML schema before writing, detects external file edits (`E_CONFLICT`), and records history when opted in.

```bash
npm install @attentionform/astra-engine
```

```typescript
import { Document, AstraError, BatchError } from '@attentionform/astra-engine';

const doc = await Document.open('contract.docx', {
  history: true,          // off by default on Document; pass true to record saves in .astra/
  author: 'Review bot',   // default author for tracked changes and comments
});

await doc.replaceText('Acme Corp', 'Globex Inc', { all: true, trackChanges: true });
await doc.addHeading('Schedule A', { level: 1 });
await doc.table([['Onboarding', '$4,000']], { headers: ['Item', 'Price'] });

// Live atomic transaction: edits apply immediately; restored if the callback throws.
await doc.transaction(async (tx) => {
  await tx.addParagraph('Approved for signature.');
  await tx.replaceText('DRAFT', 'FINAL');
});

const hits = await doc.search('Globex');
const check = await doc.validate();       // { valid, savable, errors, preExistingErrors, introducedErrors }
if (!check.savable) throw new Error('Schema errors would be introduced.');

try {
  await doc.save();                       // checked against the schema and disk fingerprint first
} catch (err) {
  if (err instanceof AstraError && err.code === 'E_CONFLICT') {
    // Another process modified contract.docx after open.
    // Reopen, save to another path via doc.save('copy.docx'), or pass { overwrite: true }.
    console.error(err.remedy);
  } else if (err instanceof BatchError) {
    console.error(err.code, err.message, err.remedy);
  }
  throw err;
} finally {
  await doc.close();
}
```

### Creating and working in memory

Pass a `Buffer` or `Uint8Array` to `Document.open(bytes)` (no file path is held), or omit a path in `Document.create()`:

```typescript
const doc = await Document.create({
  template: 'report',
  page: { size: 'A4', margins: '20mm' },
  markdown: '# Quarterly Report\n\nSummary text.\n',
});

const output: Buffer = await doc.toBuffer(); // validated before returning bytes
await doc.close();
```

### Key `Document` methods

| Area | Methods |
| --- | --- |
| Read & search | `read(options)`, `inspect({ fidelity })`, `search(query, options)`, `listRevisions()`, `listComments()`, `stats()` |
| Edit | `replaceText`, `replace`, `addParagraph`, `addHeading`, `table`, `delete`, `batch`, `transaction`, `compose`, `importFile` |
| Check & clean | `validate()`, `lintStyle()`, `normalize()`, `sanitize(choices)` *(changes this document)*, `sanitizedCopy(choices)` *(returns a clean `{ buffer, report }` copy)* |
| Export & render | `toBuffer()`, `save(target?, { overwrite? })`, `toMarkdown()`, `toHtml()`, `toPdf()`, `export(options)`, `visualInspect(options)` |
| History & recovery | `history()`, `previewRevert()`, `revert()`, `redo()`, `exportOriginal(outPath)`, `restoreOriginal()` *(requires `history: true`)* |
| Schema discovery | `Document.describeOperation(action)` |

### History defaults & conflicts

- `Document` keeps **no history** unless opened/created with `{ history: true }`.
- `Document.save()` refuses to overwrite an externally modified file (`E_CONFLICT`) without holding an OS file lock. Pass `{ overwrite: true }` to replace (with `history: true`, the replaced version is committed first).
- Use the lower-level `DocxParser` + `OperationEngine` only when you need custom AST manipulation or direct `rezip()` control. Remember `parser.rezip()` does **not** run the Open XML schema validator — call `validateDocxBuffer(buf)` before writing.

## AI-agent side: `createAgentToolkit`

`@attentionform/astra-engine/agent` gives any agent framework (Anthropic, OpenAI, Vercel AI SDK, LangGraph, or custom) the exact 22 MCP tools without running an MCP server.

```typescript
import Anthropic from '@anthropic-ai/sdk';
import { createAgentToolkit } from '@attentionform/astra-engine/agent';

const kit = createAgentToolkit({
  roots: ['/srv/contracts'],  // only folders the agent may touch; pass [] for buffer-only mode
  profile: 'edit',            // 'read' | 'edit' | 'full'
  author: 'Review bot',
  maxSessions: 8,             // default 8; oldest clean session evicted if full, else E_QUOTA
  maxMemoryMb: 200,           // default 200 MiB
});

const client = new Anthropic();
const messages: Anthropic.MessageParam[] = [
  { role: 'user', content: 'In nda.docx, change governing law to Delaware as a tracked change.' },
];

for (;;) {
  const reply = await client.messages.create({
    model: 'claude-sonnet-5-5',
    max_tokens: 4096,
    tools: kit.asAnthropicTools(),
    messages,
  });
  messages.push({ role: 'assistant', content: reply.content });
  const calls = reply.content.filter((b): b is Anthropic.ToolUseBlock => b.type === 'tool_use');
  if (calls.length === 0) break;
  const results = await Promise.all(
    calls.map(async (c) => ({
      type: 'tool_result' as const,
      tool_use_id: c.id,
      content: JSON.stringify(await kit.call(c.name, c.input)),
    })),
  );
  messages.push({ role: 'user', content: results });
}

await kit.closeAll();
```

### Profiles and guarantees

- **`read`:** `open_document`, `inspect_document`, `search_content`, `close_document`.
- **`edit` (default):** adds `new_document`, `execute_batch` (`insert`, `replace`, `delete`, `style` only), `describe_operation`, `validate_document`, `save_document`.
- **`full`:** all 22 MCP tools and all 28 batch actions (tables, charts, headers/footers, comments, tracked changes, history, sanitize, export, visual inspection).
- **`call(name, args)` never throws:** returns `{ ok: true, result }` or `{ ok: false, error: { code, message, remedy } }` so the model can self-correct.
- **OpenAI format:** use `kit.asOpenAITools()` (note `execute_batch` uses compact schema with `additionalProperties: true`, so disable `strict` mode for that tool).
- **Host-path redaction:** absolute paths inside errors are replaced with `[redacted-path]`; paths returned to the model are relative to `roots`.
- **Sharing a document with your app:** call `const sessionId = kit.adopt(doc)` to hand an opened/in-memory `Document` to the agent, and `kit.document(sessionId)` to read or persist the updated `Document` afterwards.

## Next steps

- [OEM & multi-tenant embedding](oem-embedding.md): compare Node in-process, Python worker pool, and HTTP/Docker server mode.
- [Python SDK and agent tools](python-sdk.md): matching `Astra`, `AsyncAstra`, `Document`, and `AgentTools` APIs.
- [Saving, checking, and history](saving-and-history.md): validation baseline, `E_CONFLICT`, and retention notes.
