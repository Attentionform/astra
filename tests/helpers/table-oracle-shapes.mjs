// Table layouts, the operations to run on them, and a reader that turns a table into a comparable shape.
// Used by the Word oracle (scratch run) and by tests/unit/table-merge-split.test.ts, which compares ASTra with the
// shapes Word produced for the same layouts (tests/fixtures/word-table-oracle.json).
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const { DOMParser } = require('@xmldom/xmldom');

export function tableXml(widths, rows, tblW) {
  const total = widths.reduce((a, b) => a + b, 0);
  const para = (t) => `<w:p>${t === '' ? '' : `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`}</w:p>`;
  let xml = `<w:tbl><w:tblPr><w:tblW w:w="${tblW ?? total}" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  for (const row of rows) {
    xml += '<w:tr>';
    let col = 0;
    for (const raw of row) {
      const c = typeof raw === 'string' ? { t: raw } : raw;
      const span = c.span ?? 1;
      const w = widths.slice(col, col + span).reduce((a, b) => a + b, 0);
      col += span;
      const paras = c.paras ?? [c.t ?? ''];
      xml += `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${c.v ? `<w:vMerge${c.v === 'restart' ? ' w:val="restart"' : ''}/>` : ''}</w:tcPr>${paras.map(para).join('')}</w:tc>`;
    }
    xml += '</w:tr>';
  }
  return xml + '</w:tbl><w:p/>';
}

const kids = (n, tag) => Array.from(n.childNodes).filter((c) => c.nodeType === 1 && (!tag || c.tagName === tag));
const through = (n, tag) => kids(n).flatMap((c) => (c.tagName === tag ? [c] : ['w:sdt', 'w:sdtContent', 'w:customXml'].includes(c.tagName) ? through(c, tag) : []));

export function canonical(documentXml) {
  const doc = new DOMParser().parseFromString(documentXml, 'text/xml');
  const tbl = doc.getElementsByTagName('w:tbl')[0];
  if (!tbl) return null;
  const grid = kids(kids(tbl, 'w:tblGrid')[0] ?? tbl, 'w:gridCol').map((g) => Number(g.getAttribute('w:w')));
  const rows = through(tbl, 'w:tr').map((tr) => {
    const trPr = kids(tr, 'w:trPr')[0];
    const gb = trPr && kids(trPr, 'w:gridBefore')[0];
    let col = gb ? Number(gb.getAttribute('w:val')) : 0;
    return through(tr, 'w:tc').map((tc) => {
      const pr = kids(tc, 'w:tcPr')[0];
      const gs = pr && kids(pr, 'w:gridSpan')[0];
      const vm = pr && kids(pr, 'w:vMerge')[0];
      const tw = pr && kids(pr, 'w:tcW')[0];
      const span = gs ? Number(gs.getAttribute('w:val')) : 1;
      const paras = kids(tc, 'w:p').map((p) => Array.from(p.getElementsByTagName('w:t')).map((t) => t.textContent).join(''));
      const cell = { t: paras.join('¶'), c: col, s: span, w: tw ? Number(tw.getAttribute('w:w')) : null };
      if (vm) cell.v = vm.getAttribute('w:val') === 'restart' ? 'restart' : 'continue';
      col += span;
      return cell;
    });
  });
  return { grid, rows };
}

export function sameShape(a, b, tolerance = 2) {
  if (!a || !b) return a === b;
  if (a.grid.length !== b.grid.length) return false;
  if (a.grid.some((w, i) => Math.abs(w - b.grid[i]) > tolerance)) return false;
  if (a.rows.length !== b.rows.length) return false;
  return a.rows.every((r, i) => r.length === b.rows[i].length && r.every((x, j) => {
    const y = b.rows[i][j];
    return x.t === y.t && x.c === y.c && x.s === y.s && (x.v ?? null) === (y.v ?? null) && (x.w === null || y.w === null || Math.abs(x.w - y.w) <= tolerance);
  }));
}


export function show(c) {
  if (!c) return '(no table)';
  const rows = c.rows.map((r) => r.map((x) => `${x.t || '·'}[${x.c}${x.s > 1 ? '+' + x.s : ''}${x.v ? (x.v === 'restart' ? '↓' : '|') : ''} w${x.w}]`).join(' ')).join('\n    ');
  return `grid ${JSON.stringify(c.grid)}\n    ${rows}`;
}

/** Every top-level table of a document.xml string as rows of cells { t, c, s, v }: text, first grid column, span, vertical merge. */
export function tablesOf(documentXml) {
  const doc = new DOMParser().parseFromString(documentXml, 'text/xml');
  const nested = (el) => { for (let n = el.parentNode; n; n = n.parentNode) if (n.tagName === 'w:tbl') return true; return false; };
  return Array.from(doc.getElementsByTagName('w:tbl')).filter((t) => !nested(t)).map((tbl) =>
    through(tbl, 'w:tr').map((tr) => {
      const trPr = kids(tr, 'w:trPr')[0];
      const gb = trPr && kids(trPr, 'w:gridBefore')[0];
      let col = gb ? Number(gb.getAttribute('w:val')) : 0;
      return through(tr, 'w:tc').map((tc) => {
        const pr = kids(tc, 'w:tcPr')[0];
        const gs = pr && kids(pr, 'w:gridSpan')[0];
        const vm = pr && kids(pr, 'w:vMerge')[0];
        const span = gs ? Number(gs.getAttribute('w:val')) : 1;
        const paras = kids(tc, 'w:p').map((p) => Array.from(p.getElementsByTagName('w:t')).map((t) => t.textContent).join(''));
        const cell = { t: paras.join('¶'), c: col, s: span };
        if (vm) cell.v = vm.getAttribute('w:val') === 'restart' ? 'restart' : 'continue';
        col += span;
        return cell;
      });
    }));
}
