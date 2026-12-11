/**
 * The tools of the MCP server as methods of a `Document`: history, preview, revert, redo, the exact original, visual inspection and the import of a file.
 *
 * A `Document` that your code holds is put in a private session store (sharing its parser, tree, engine and edit counters, see `Document.sessionParts`),
 * and the method runs the same handler that the tool of that name runs. So `doc.revert()` does what `revert_document` does, and what the agent toolkit
 * and the Python SDK do. This is the code of your own program, so a path is not held to the folders that a model is held to: the folder of the document
 * and the folders of the paths in the call are allowed.
 */
import * as path from 'node:path';
import { AstraError } from '../api/document';
import type { Document } from '../api/document';
import { extraRootsSetting, withExtraRoots } from '../sandbox/extra-roots';
import { createMcpSessionStore, type DocHandle, type McpSessionStore } from './lib/session-store';
import { describeValidationFailure, toolErrorBody, toolTable } from './tool-table';

interface Held {
  store: McpSessionStore;
  handle: DocHandle;
}

const held = new WeakMap<Document, Held>();

function sessionOf(doc: Document): Held {
  let session = held.get(doc);
  if (!session) {
    const store = createMcpSessionStore({ maxDocs: 1 });
    session = { store, handle: store.adoptDocument(doc.sessionParts()) };
    held.set(doc, session);
  }
  // The document may have been saved elsewhere since: the history of a file is the one next to it.
  session.handle.filePath = doc.path ?? 'memory.docx';
  // What the last write to the file was, by this document or by a tool: the tools refuse a file that changed since.
  session.handle.lastWrittenSha256 = doc.sessionParts().state.lastWrittenSha256 ?? session.handle.lastWrittenSha256;
  return session;
}

/** The folders that a call may use besides the default ones: those of the document and of the paths in the call. */
function foldersOf(doc: Document, params: Record<string, unknown>): string[] {
  const dirs = new Set<string>();
  if (doc.path) dirs.add(path.dirname(doc.path));
  for (const key of ['outPath', 'outputDir', 'path', 'allowedDir']) {
    const value = params[key];
    if (typeof value !== 'string' || value === '') continue;
    const absolute = path.resolve(value);
    dirs.add(key === 'outputDir' || key === 'allowedDir' ? absolute : path.dirname(absolute));
  }
  return [...dirs];
}

/** Runs the tool `name` on the document and returns its result without `ok` and `sessionId`. Throws `AstraError` when the tool says it failed. */
export async function runDocumentTool(doc: Document, name: string, params: Record<string, unknown> = {}): Promise<Record<string, unknown>> {
  const tool = toolTable()[name];
  if (!tool) throw new AstraError('E_VALIDATION', `There is no tool "${name}".`, 'Use the name of one of the 22 tools.');
  const { store, handle } = sessionOf(doc);
  const parsed = tool.schema.safeParse({ ...params, sessionId: handle.sessionId });
  if (!parsed.success) {
    const why = describeValidationFailure(name, parsed.error.issues, params);
    throw new AstraError('E_VALIDATION', why.message, why.remedy);
  }
  const dirs = foldersOf(doc, params);
  const raw = await withExtraRoots([...extraRootsSetting().split(path.delimiter).filter(Boolean), ...dirs], path.delimiter, () => tool.handler(store, parsed.data));
  // A tool that wrote the file (a revert, a restore) tells the document, so that its next save and the next tool agree on what the file holds.
  if (handle.lastWrittenSha256 !== undefined) doc.sessionParts().state.lastWrittenSha256 = handle.lastWrittenSha256;
  if (typeof raw === 'object' && raw !== null && (raw as { ok?: unknown }).ok === false) {
    const error = toolErrorBody(raw as Record<string, unknown>);
    throw new AstraError(error.code as ConstructorParameters<typeof AstraError>[0], error.message, error.remedy);
  }
  const rest = { ...(raw as Record<string, unknown>) };
  delete rest['ok'];
  delete rest['sessionId'];
  return rest;
}
