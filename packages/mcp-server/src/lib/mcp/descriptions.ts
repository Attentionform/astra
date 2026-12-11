// MS-Q2b PART1_QUALITY Q2.2: verbatim split from lib/mcp-tool-adapter.ts (lines 756-921).
// Zero logic edits.
import type { Lean6ToolName, GitHistoryToolName, ParityToolName } from './tool-names';
import { AUDIT_RETENTION_NOTE, CHANGED_VALUES_MAX, CHANGED_VALUE_TEXT_MAX } from './diff';
import { piiCoverageSentence } from '@attentionform/astra-engine/internal';

// ── Shared description blocks (ECMA essentials + workflow + examples) ────────
export const MCP_ECMA_ESSENTIALS =
  'ECMA-376 essentials: colors are hex without # (e.g. 4F46E5, never #4F46E5); ' +
  'font sizes are half-points in w:sz (e.g. 28 = 14pt, 22 = 11pt); ' +
  'spacing/margins/cellMar use twips dxa (twentieths of a point, e.g. 240 = 12pt, 180 = 9pt); ' +
  'borders use eighths-of-a-point sz (e.g. 32 = 4pt left accent).';

export const MCP_WORKFLOW =
  'Workflow: open_document -> inspect_document -> search_content -> execute_batch -> save_document -> close_document. ' +
  'Always inspect first, batch second, save third.';

export const MCP_ENVELOPE_NOTE = '';

/**
 * The shared blocks are repeated in only the tools an agent starts from: the workflow line in open_document,
 * execute_batch and save_document (compose_document carries its own), the unit rules in execute_batch alone.
 * Every other tool leaves them out, so the catalogue does not pay for the same sentences in each description.
 */
function withSharedDocs(body: string, shared: { workflow?: boolean; ecma?: boolean } = {}): string {
  const parts = [body.trimEnd()];
  if (shared.ecma) parts.push(MCP_ECMA_ESSENTIALS);
  if (shared.workflow) parts.push(MCP_WORKFLOW);
  if (MCP_ENVELOPE_NOTE) parts.push(MCP_ENVELOPE_NOTE);
  return parts.join(' ');
}

export const LEAN6_DESCRIPTIONS: Record<Lean6ToolName, string> = {
  open_document: withSharedDocs(
    'Open a .docx file and return a sessionId, which every later call needs. At most 10 documents are open at once (200 MB, 30 min idle): ' +
      'opening one more closes the oldest clean one, listed in `evicted`. ' +
      'Returns {ok:true,sessionId,revision,summary,evicted,validation}; the summary is compact (palette, counts, header/footer text, chart ids), and summaryOnly:false gives the full one. ' +
      'validation is {status:"valid"}, or {status:"invalid",preExistingErrors,...} when the file already has validator errors (an edit that adds none can still be saved), ' +
      '"timed-out" or "skipped"; the check waits validationTimeoutMs (default 5000, 0 skips it) and never refuses the open. ' +
      'A file with macros is refused unless allowMacros:true (keep them) or stripMacros:true (remove them). ' +
      'Example {"path":"report.docx"} -> {"ok":true,"sessionId":"sess_abc","revision":1,"evicted":[]}.',
    { workflow: true }
  ),
  inspect_document: withSharedDocs(
    'Read a session as TOON text: one row per node with its id, style and text, and the style palette {availableStyles,brandColors,primaryFont} (use palette names exactly, never invent a style). ' +
      'It shows the live state, including unsaved edits; `dirty:true` means unsaved edits, `revision` counts the edits. ' +
      'fidelity: outline (headings only, plus counts {headings,nodes,tables,images,words}), compact, standard (default) or full (needs sectionId). ' +
      'Large documents return a window {totalNodes,returnedNodes,offset,limit,hasMore,nextOffset,toonText}: page with offset and limit (1-200, default 50), or zoom with aroundNode and window (1-20); maxTokens (200-8000) cuts on a row boundary. ' +
      'Work in three steps: inspect (compact) for the overview, search_content for the node id, then aroundNode for the neighbourhood. ' +
      'include:["comments","revisions"] adds review records, paged with reviewOffset and reviewLimit (max 50); commentId or revisionId gives one in full. ' +
      'The result also has document properties `metadata` {title,creator,subject,...}. ' +
      'Node ids are used as they are shown: paragraphs 8-hex (3F2A9C1B), tables t_001, sections sec_root, sec_2. A paragraph id that ends in _dup shares an id with another: saving is refused until the repeat is deleted and its text inserted again. ' +
      'A table prints one row per table, its cells as rNcM (r1c1 value | r1c2 value; merged spans marked (spanN)); all row and column numbers are 1-based (r3c2 and {rowIndex:3,colIndex:2} are the same cell). A chart prints as [Chart column] Title | cats: Q1,Q2 | ARR: 10,25. ' +
      'A cell is addressed "<tableId>:r<row>c<col>" (add ":p<n>" for one paragraph of a cell) by replace, style, namedStyle, clearFormat, hyperlink, bookmark and comment; other table actions take the table id. A merged cover marked hidden-cover is not editable: address the cell that starts the merge. ' +
      'Flags: [TBL] table [IMG] image [EQ] equation [CITE] citation [CMT] comment [TRK] tracked [LNK] link [BKMK] bookmark [L#] list level [+ADDED]/[~MODIFIED] diff; standard adds [B] [I] [C:hex] [SZ:half-points] [J:just] [N:num] [HDR]/[ZEBRA] [CH:type]. ' +
      'Tabs and breaks print as \\t, \\n, \\f: keep them in the text of an operation, or the edit removes them. ' +
      'Example {"sessionId":"sess_abc","fidelity":"compact"}.'
  ),
  search_content: withSharedDocs(
    'Search the whole document: body, table cells, headers, footers, notes, charts, equations; scope:"comments" or "all" adds comments. ' +
      'Returns {total,matches:[{id,cell?,part,kind,headingPath,preview,match:{start,end},revision?}],nextOffset?}: one hit per paragraph or cell, 50 per page (limit up to 200; offset or nextOffset for more). ' +
      '`id` is the node to target; a table hit has `cell` (t_001:r3c1), which replace, style, namedStyle, clearFormat, hyperlink, bookmark and comment take as a target. Header and footer hits have a paragraphId instead of id. ' +
      'section:"Delivery" keeps hits below that heading. Tracked deletions are left out unless includeDeleted:true. ' +
      'Literal and case-insensitive by default (caseSensitive:true); regex:true takes a JavaScript pattern (up to 200 characters, stopped after about 500 ms with E_QUOTA). ' +
      'Example {"sessionId":"sess_abc","query":"Hi"} -> {"total":1,"matches":[{"id":"3F2A9C1B"}]}.'
  ),
  execute_batch: withSharedDocs(
    'Apply 1 to 500 operations as one atomic batch: when one fails, none is applied. A single edit is a one-item batch. Targets are node ids from inspect_document or search_content. ' +
      'Call describe_operation({action}) for the fields of an action. dryRun:true checks the batch and returns {dryRun:true,preview} (the nodes it would change) without changing the document or its revision. ' +
      'Returns {ok:true,appliedCount,revision,skippedIds,createdNodeIds,results:[{index,action,createdNodeIds}],revisionsPending}; createdNodeIds are the new node ids in document order, usable as anchors in the next batch without inspecting again. ' +
      'On failure {ok:false,code,message,remedy} with operationErrors (the index of the failing operation). ' +
      'Tracked edits return revisionIds; what Word cannot track (comment, bookmark, style, properties) returns notTracked. trackedChange accept or reject selects by ids (any id of a change selects the whole change, as Word does), by author, or by target (only the revisions inside that node); it reports revisionResolution, and revisionsUnresolved with revisionsRemedy when some remain. ' +
      'Comment operations include resolve, unresolve and delete, and take an id as 3 or comment:3. ' +
      'insert, equation, footnote and chart accept a client `id`; other operations reject it. ' +
      'style with `match` makes a word-level span: it styles only that text (run splitting; matchAll for every occurrence, matchCase:false to ignore case); an absent match fails with E_NOT_FOUND. replace with `find` (plus occurrence or all) changes only that text; the target may be a cell, a table id or "document". ' +
      'An edit clears the redo stack (redoCleared:true with redoClearedWarning). maxSteps limits the steps. ' +
      'Images: {action:"image",operation:"insert",anchor,fileData} (base64) or {...,filePath} (read from allowedDir, else the folder of the open document). width and height are integers in EMU (914400 per inch, 12700 per point, 9525 per pixel at 96 dpi); give one and the other follows the aspect ratio. ' +
      'Callout themes: indigo|emerald|amber|slate|rose. styleGuide (bundled name or .md path) skins this batch only; compose_document with styleGuide changes the session guide, which cannot be removed. ' +
      'Layout: {action:"section",operation:"setColumns",columns (1-12),spacing,separator}, {action:"section",operation:"split"|"merge"}, {action:"pageSetup",paperSize:"A4"|"Letter"|"Legal"|"A3"|"A5"|"B5"|"148x210mm"|{width,height},orientation,margins:"25mm"|{top,bottom,left,right,header,footer,gutter},gutterPosition,mirrorMargins,columns,sectionIndex|target} (lengths in twips or "25mm", "1in"; sectionIndex counts from 1, or target is a paragraph id in the section; omit both for all sections). ' +
      'Section break: {action:"insert",type:"sectionBreak",anchor,position,breakType:"nextPage"|"continuous"|"evenPage"|"oddPage"|"nextColumn"}. ' +
      'Header and footer: {action:"headerFooter",operation:"set",targetType:"header"|"footer",text,alignment,sectionIndex}; {PAGE} and {NUMPAGES} in text become live fields. ' +
      'Equation: {action:"equation",operation:"insert"|"replace",latex,mode:"auto"|"latex"|"plain"}; mode:"plain" keeps the text as written. Tables from insert type:"table" repeat the header row across pages. ' +
      'Example {"sessionId":"s1","operations":[{"action":"replace","target":"p_001","text":"Hi"}]} -> {"ok":true,"appliedCount":1,"revision":2}.',
    { workflow: true, ecma: true }
  ),
  save_document: withSharedDocs(
    'Validate the document, then write it to its file (or to outPath: later saves go there too; copy:true with outPath writes a copy and leaves the session and its history as they are). ' +
      'A document made in memory needs an outPath. A save never adds a validation error: when the edit introduces one, it is refused with E_VALIDATION (errorCount and the first 10 errors[{description,xPath}]; validate_document lists all) and the file stays as it was. ' +
      'A file that already had errors is saved when the edit adds none; the answer then has validation:{ok:false,tolerated:true,preExistingErrors,introducedErrors:0}. strict:true (or --strict-validation) refuses every validator error. ' +
      'Each save is a history commit: message (a single line, up to 500 characters) and author (up to 100 characters, default ASTra Agent) name it. ' +
      'Paragraphs that share a paraId are given new ids (listed in `normalized`; revert_document returns the earlier state); strict refuses such a document. ' +
      'An empty or template title (such as "Report") is set from the cover title or the first heading and reported as titleSetFrom; a title already set is kept. ' +
      'Returns {ok:true,path,revision,dirty:false,validation,revisionsPending,changedValues:[{nodeId,before,after}] (at most ' +
      `${CHANGED_VALUES_MAX} entries, each side up to ${CHANGED_VALUE_TEXT_MAX} characters),styleWarnings?}; styleWarnings are advice and never block. ` +
      'Example {"sessionId":"sess_abc"} -> {"ok":true,"path":"report.docx"}. Save after execute_batch, then close.',
    { workflow: true }
  ),
  close_document: withSharedDocs(
    'Close a session and free its memory. Returns {ok:true,sessionId,dirty,discardedRevisions,warning?}: closing with unsaved edits warns and drops them, so save first when they matter. ' +
      'An idle session (30 min) closes by itself; open the file again to continue. ' +
      'Example {"sessionId":"sess_abc"}.'
  ),
};

export const GIT_HISTORY_DESCRIPTIONS: Record<GitHistoryToolName, string> = {
  export_original_document:
    'Write the exact original file, as it was when ASTra first opened it, to outPath (overwrite:true to replace a file). The checksum is verified and the live session is not changed. ' +
    'The active document cannot be the target (use restore_original_document). A document made in memory, and an old history, may have no original. ' +
    'The original can hold content that a later sanitize removed; history keeps it until the history store is deleted.',
  restore_original_document:
    'Replace the working file with the exact original and record it as a new history commit. Unsaved edits refuse unless discard:true. ' +
    'It refuses when the file was changed outside ASTra or does not match the saved history; close other programs that edit the file first. ' +
    'The session reloads under its opening policy. revert_document and redo_document restore document state, not necessarily the original bytes, and the next save may normalize the file again. Use export_original_document to recover to another path.',

  get_document_history: withSharedDocs(
    'List the saved history of a session, newest first (read-only). Paginate with limit (1-100, default 20) and offset. ' +
      'Returns {ok:true,sessionId,currentCommit,totalCommits,history:[{oid,message,author,timestampMs,opCount,affectedNodeIds}]}. ' +
      'Use an oid with preview_revert or revert_document to go back to that saved state. ' +
      'Example {"sessionId":"sess_abc","limit":10}.'
  ),
  preview_revert: withSharedDocs(
    'Show what revert_document would restore, without changing anything. ' +
      'Target one commit with steps:N (N saved commits back from the head; 1 is the previous one) or commitOid (40 hex characters), not both. ' +
      'Returns {ok:true,targetOid,targetMessage,stepsBack,affectedFiles,changedValues:[{nodeId,before,after}],dirty,dirtyHandling,totalCommits} ' +
      '(changedValues are bounded and say when they pair by position, not identity). Preview first when unsaved edits would be discarded. ' +
      'Example {"sessionId":"sess_abc","steps":1}.'
  ),
  revert_document: withSharedDocs(
    'Restore an earlier SAVED state as a new head commit (history only grows). ' +
      'Target one commit with steps:N (N saved commits back; 1 is the previous one) or commitOid, not both. ' +
      'Unsaved edits refuse with E_CONFLICT unless discardUnsaved:true; what was discarded is returned as {wasDirty,discardedNodeCount,discardedNodeIds}. ' +
      'author and reason (or message) go into the commit subject. The state before is kept for redo_document. ' +
      'Node ids die on a revert: inspect or search again before editing. ' +
      'To undo one edit in the middle: preview_revert, revert to the older state, find the new ids, apply the later edits again with execute_batch, save_document. ' +
      'Returns {ok:true,revertedToCommit,revision,dirty:false,discardedUnsaved,commitOid,commitMessage}. Example {"sessionId":"sess_abc","steps":1}.'
  ),
  redo_document: withSharedDocs(
    'Re-apply the state that the last revert_document undid, as a new head commit. ' +
      'An empty stack fails with E_NOT_FOUND and atLatestState:true; a new execute_batch edit clears the stack and each redo uses one entry. ' +
      'author and reason are optional, as in revert_document. Returns {ok:true,revision,dirty:false,changedValues}. Example {"sessionId":"sess_abc"}.'
  ),
};

/**
 * export_audit_trail description (handler-only: NOT a registered MCP tool, so
 * the 12-tool pin is unaffected). Carries the HOLD retention note verbatim.
 */
export const EXPORT_AUDIT_TRAIL_DESCRIPTION: string = withSharedDocs(
  'Export the full audit trail for a session: every saved commit (newest first) with author, ms-precision ' +
    'timestamps, op counts, affected node ids, and a sha256 packageHash over the committed document.xml per ' +
    'revision (each hash recomputed via read-only checkout, so verifiers can reproduce it). ' +
    'Returns {ok:true,sessionId,documentPath,totalCommits,currentCommit,trail:[{oid,message,author,timestampMs,opCount,affectedNodeIds,resultingHeadOid,packageHash}],retentionNote}. ' +
    AUDIT_RETENTION_NOTE
);

export const PARITY_DESCRIPTIONS: Record<ParityToolName, string> = {
  // Not tied to a session, so it does not carry the shared session text.
  describe_operation:
    'Every field of one execute_batch action, with its type, limits, which fields are required, and examples. ' +
      'Call it before the first use of an action you do not know, then send the operation to execute_batch. ' +
      'Reads no document and needs no session. Example {"action":"table"} -> {"ok":true,"action":"table","operations":["updateCell",...],"schema":{...},"examples":{...}}.',
  validate_document: withSharedDocs(
    'Check the document with the validator that save_document uses, before anything is written. Read-only: the revision, the dirty flag, the disk and the history are untouched. ' +
      'Returns {ok:true,sessionId,revision,dirty,validation:{valid,errorCount,errors:[{description,xPath}]}} (the first 10 errors). ' +
      'The verdict is for the document as a save would write it; when the save would also repair something, pendingNormalizations lists the repairs. ' +
      'Example {"sessionId":"sess_abc"}.'
  ),
  get_stats: withSharedDocs(
    'Count words, paragraphs, tables, callouts and images, and estimate the pages. Read-only, and far cheaper than inspect_document when only counts are needed. ' +
      'Returns {ok:true,sessionId,revision,dirty,words,paragraphs,tables,callouts,images,pages,pageTerms}. ' +
      'pages is an estimate: max(1, ceil(words/450 + 0.45 per table or callout + 0.5 per image + 1 per page break)); pageTerms gives those four terms in pages. ' +
      'A callout (a "> [!NOTE]" alert, or a callout operation) counts in callouts, not in tables. visual_inspect gives the page count of a real render. ' +
      'Example {"sessionId":"sess_abc"} -> {"ok":true,"words":42,"paragraphs":5}.'
  ),
  sanitize_document: withSharedDocs(
    'Scrub the open document. By default it removes revision ids, authorship, embedded EXIF and hidden personal data, and keeps tracked changes (with the text of tracked deletions) and comments. ' +
      'acceptAllRevisions:true accepts all tracked changes (deleted text is removed; refused with E_VALIDATION when revision markup cannot be resolved) and stripComments:true removes comments. The CLI presets turn both on; this tool does not. ' +
      'Options: zeroRetention, purgeRSIDs, purgeAuthors, purgeExif, purgePII, acceptAllRevisions, stripComments, replacementAuthor, allowMacros, stripMacros (not both). Omitted options take the defaults. Body text is kept. ' +
      `${piiCoverageSentence()} ` +
      'Returns {ok:true,sessionId,revision,dirty,removedRSIDs,purgedAuthors,strippedExifBytes,purgedPII,bodyPII,piiCoverage,acceptedRevisions,strippedComments,strippedMacros,filesTouched,...} and redoCleared when a redo chain is dropped. Save after. ' +
      'Example {"sessionId":"sess_abc","stripMacros":true}.'
  ),
  normalize_document: withSharedDocs(
    'Repair the open document as CLI normalize does: verified tag renames, allowed default values and schema-order sorts, then known validator error kinds one rule at a time (a rule that adds an error or changes the visible text is dropped and listed in rolledBack). ' +
      'When the package is still invalid afterwards, the session is restored and the call fails with E_VALIDATION. ' +
      'Returns {ok:true,sessionId,revision,dirty,normalized,remaining,rolledBack,validation} (remaining counts the validator errors left; -1 when the validator did not run) and redoCleared when a redo chain is dropped. Save after. ' +
      'Example {"sessionId":"sess_abc"}.'
  ),
  import_document: withSharedDocs(
    'Read a Markdown file (.md, .markdown or .txt) into the OPEN session, as compose_document does for an inline string, with the same checks and result. ' +
      'It needs a sessionId: make a document first with new_document, or open one. .html refuses with E_VALIDATION (convert to Markdown first) and .docx too (use open_document). ' +
      'The path must be inside an allowed folder (E_SANDBOX), exist (E_IO) and be within the size limit (E_LIMIT). ' +
      'allowedDir (image references), template and styleGuide work as in compose_document; dollarMath:true treats $...$ as inline math. ' +
      'Example {"sessionId":"sess_abc","path":"notes.md"}.'
  ),
};
