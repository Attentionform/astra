// E9 hot paths of the accuracy branch: edits on paragraphs that hold tabs and fields (a table of contents of
// 2000 lines), edits of cells in a table of 2000 cells, tracked edits, accept all and reject all, and the size
// of the MCP tool list. The documents are built here, so the experiment does not depend on the corpus. Each case
// uses one server process, warmed once, and N rounds; raw samples are written, nothing is dropped.
//
// Edits change only the first word of a line, so they succeed on the published package as well, which cannot
// edit the last word of a contents line without losing its field.
import fs from 'node:fs';
import path from 'node:path';
import AdmZip from 'adm-zip';
import { connect } from '../lib/mcp.mjs';
import { freshDir, jsonl, fullOutline } from '../lib/exp.mjs';

const out = jsonl('e9_hot_paths');
const N = Number(process.env.E9_N || 7);
const EDITS = Number(process.env.E9_EDITS || 200);

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const t = (s) => `<w:t xml:space="preserve">${s}</w:t>`;
const run = (c) => `<w:r>${c}</w:r>`;
const field = (code, result) =>
  run('<w:fldChar w:fldCharType="begin"/>') + run(`<w:instrText xml:space="preserve">${code}</w:instrText>`) +
  run('<w:fldChar w:fldCharType="separate"/>') + run(t(result)) + run('<w:fldChar w:fldCharType="end"/>');

function pack(file, body) {
  const zip = new AdmZip();
  const add = (name, text) => zip.addFile(name, Buffer.from(text, 'utf8'));
  const ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  add('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  add('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${ns}/officeDocument" Target="word/document.xml"/></Relationships>`);
  add('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${ns}/styles" Target="styles.xml"/></Relationships>`);
  add('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style></w:styles>`);
  add('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  zip.writeZip(file);
}

const WORDS = ['Alpha', 'Beta', 'Gamma', 'Delta', 'Omega', 'Sigma', 'Kappa', 'Theta'];
const contents = (lines) => Array.from({ length: lines }, (_, i) =>
  `<w:p><w:pPr><w:pStyle w:val="TOC1"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs></w:pPr>` +
  `<w:hyperlink w:anchor="_Toc${i}" w:history="1">${run(t(`${WORDS[i % 8]} ${i + 1} review of section ${i + 1}`))}${run('<w:tab/>')}${field(` PAGEREF _Toc${i} \\h `, String(i + 1))}</w:hyperlink></w:p>`).join('');
const grid = (rows, cols) =>
  `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1872"/>'.repeat(cols)}</w:tblGrid>` +
  Array.from({ length: rows }, (_, r) => `<w:tr>${Array.from({ length: cols }, (_, c) => `<w:tc><w:p>${run(t(`${WORDS[(r + c) % 8]} ${r + 1}.${c + 1} value`))}</w:p></w:tc>`).join('')}</w:tr>`).join('') +
  '</w:tbl><w:p/>';

const unescape = (s) => s.replace(/\\t/g, '\t');
const firstWordSwapped = (text) => text.replace(/^\S+/, 'Revised');

const dir0 = freshDir('e9-src');
const SRC = { toc: path.join(dir0, 'toc-2000.docx'), table: path.join(dir0, 'table-2000.docx') };
pack(SRC.toc, contents(2000));
pack(SRC.table, grid(400, 5));

{
  const s = await connect(freshDir('e9-tools'));
  const tools = await s.client.listTools();
  out({ case: 'tool-list', tools: tools.tools.length, chars: JSON.stringify(tools).length });
  await s.close();
}

for (const kind of ['toc', 'table']) {
  const dir = freshDir('e9-' + kind);
  const s = await connect(dir);
  const open = async (file) => {
    const o = await s.call('open_document', { path: file, validationTimeoutMs: 0 });
    if (!o.json?.ok) throw new Error(`open failed: ${o.text.slice(0, 200)}`);
    return o;
  };
  const warm = path.join(dir, 'warm.docx'); fs.copyFileSync(SRC[kind], warm);
  const w = await open(warm); await s.call('close_document', { sessionId: w.json.sessionId });
  for (let round = 0; round < N; round++) {
    const file = path.join(dir, `d${round}.docx`); fs.copyFileSync(SRC[kind], file);
    const rec = { case: kind, round };
    try {
      const o = await open(file); rec.open_ms = o.ms;
      const sid = o.json.sessionId;
      const t0 = process.hrtime.bigint();
      const outline = await fullOutline(s, sid);
      rec.inspect_all_ms = Number(process.hrtime.bigint() - t0) / 1e6;
      let ops;
      if (kind === 'toc') {
        const rows = outline.filter((r) => r.style === 'TOC1').slice(0, EDITS);
        ops = (extra) => rows.map((r) => ({ action: 'replace', target: r.id, text: firstWordSwapped(unescape(r.text)), ...extra }));
      } else {
        const table = outline.find((r) => r.style.startsWith('table:'));
        const cells = Array.from({ length: EDITS }, (_, k) => ({ row: 1 + Math.floor(k / 5), col: 1 + (k % 5) }));
        ops = (extra) => cells.map((c, k) => ({ action: 'table', operation: 'updateCell', target: table.id, ...c, text: `Revised ${k}`, ...extra }));
      }
      const se = await s.call('search_content', { sessionId: sid, query: 'review' }); rec.search_ms = se.ms;
      const timed = async (name, operations) => {
        const r = await s.call('execute_batch', { sessionId: sid, operations });
        rec[name + '_ms'] = r.ms; rec[name + '_ok'] = !!r.json?.ok;
        if (!r.json?.ok) rec[name + '_error'] = r.text.slice(0, 200);
      };
      await timed('edit_tracked', ops({ trackChanges: true }));
      await timed('reject_all', [{ action: 'trackedChange', operation: 'rejectAll' }]);
      await timed('edit_tracked_again', ops({ trackChanges: true }));
      await timed('accept_all', [{ action: 'trackedChange', operation: 'acceptAll' }]);
      await timed('edit_untracked', ops({ trackChanges: false }));
      const sv = await s.call('save_document', { sessionId: sid, message: 'e9' }); rec.save_ms = sv.ms; rec.save_ok = !!sv.json?.ok;
      await s.call('close_document', { sessionId: sid });
    } catch (e) { rec.error = String(e).slice(0, 200); }
    out(rec);
  }
  console.log(kind, 'done');
  await s.close();
}
