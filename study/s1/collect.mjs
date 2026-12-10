// S1 page-estimate study, collection step. Runs on a GitHub runner, one shard of the pool per job.
//
// For each document of the shard: download it from the public docx corpus, record the SHA-256 of its bytes, parse it
// with the engine built from this branch, and record
//   - the engine's three current page estimates (pages~, the TOC node map, the page map),
//   - Word's own layout at the last save, where Word left it in the file (docProps/app.xml <Pages>, and the
//     w:lastRenderedPageBreak markers Word writes where a page ended),
//   - LibreOffice's layout: the PDF page count, and the page and height on the page of each block, found by matching
//     the block's text in the PDF,
//   - the layout properties of every block (font size and family, line spacing, paragraph spacing, indents, widths,
//     table rows and cells, images, breaks, sections), so a better estimate can be fitted without rendering again.
// No document text leaves the runner: the output holds ids, numbers, and font and application names only.
//
// Usage: node study/s1/collect.mjs <shard> <shards> <outDir> [limit]
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import zlib from 'node:zlib';
import crypto from 'node:crypto';
import { spawn, execFile, execFileSync, fork } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const [shard, shards, outDir, limitArg] = [Number(process.argv[2] ?? 0), Number(process.argv[3] ?? 1), process.argv[4] ?? 'out', process.argv[5]];
const ENGINE = path.resolve(process.env.S1_ENGINE ?? 'packages/engine/dist');
const require = createRequire(path.join(ENGINE, 'index.js'));
const engine = require(path.join(ENGINE, 'index.js'));
const internal = require(path.join(ENGINE, 'internal.js'));
const { DOMParser } = require('@xmldom/xmldom');
const { DocxParser, computeDocStats } = engine;
const { buildPageMap } = internal;

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RENDER = process.env.S1_RENDER !== '0';
const LOCAL_DOCS = process.env.S1_LOCAL_DOCS; // a folder of <id>.docx, for a dry run without downloading
const WORKERS = Number(process.env.S1_WORKERS ?? Math.max(1, Math.min(4, os.cpus().length)));
const MAX_BLOCKS = 6000;
const MAX_ROWS = 400;
// Each document is read in a child process with a time and memory limit: one document that loops or runs out of
// memory is recorded as timed_out or crashed, and the shard goes on.
const CHILD = process.env.S1_CHILD === '1';
const DOC_TIMEOUT_MS = Number(process.env.S1_DOC_TIMEOUT_MS ?? 360000);
const CHILD_HEAP_MB = Number(process.env.S1_CHILD_HEAP_MB ?? 2560);
// LibreOffice is not bound by the heap limit. One document made it take all the runner's memory, and the runner shut
// down with the rows unsaved. When free memory falls below this, the worker using the most is stopped and its
// document recorded as out_of_memory.
const MIN_FREE_MB = Number(process.env.S1_MIN_FREE_MB ?? 1536);

const pool = JSON.parse(fs.readFileSync(process.env.S1_POOL ?? path.join(path.dirname(new URL(import.meta.url).pathname), 'pool.json'), 'utf8'));
let mine = pool.filter((_, i) => i % shards === shard);
if (limitArg) mine = mine.slice(0, Number(limitArg));
fs.mkdirSync(outDir, { recursive: true });

// ---------- small XML helpers ----------
const kids = (el) => { const out = []; if (!el) return out; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out.push(c); return out; };
const ln = (el) => el.localName || String(el.tagName).replace(/^.*:/, '');
const child = (el, name) => (el ? kids(el).find((c) => ln(c) === name) ?? null : null);
const wa = (el, name) => { if (!el) return null; const v = el.getAttributeNS?.(W, name) || el.getAttribute(`w:${name}`); return v === '' || v === undefined ? null : v; };
const num = (v) => { if (v === null || v === undefined) return null; const n = Number(v); return Number.isFinite(n) ? n : null; };
const toggle = (el) => { if (!el) return null; const v = wa(el, 'val'); return v === null || !['0', 'false', 'off', 'none'].includes(String(v).toLowerCase()); };
const descendants = (el, name, out = []) => { for (const c of kids(el)) { if (ln(c) === name) out.push(c); descendants(c, name, out); } return out; };
const parseXml = (s) => (s ? new DOMParser({ errorHandler: { warning() {}, error() {}, fatalError() {} } }).parseFromString(s, 'text/xml') : null);
const r2 = (x) => Math.round(x * 100) / 100;

// ---------- styles, theme, numbering ----------
function makeResolver(stylesDoc, themeDoc, numberingDoc) {
  const theme = {};
  if (themeDoc) {
    for (const kind of ['majorFont', 'minorFont']) {
      const f = descendants(themeDoc.documentElement, kind)[0];
      const latin = f ? kids(f).find((c) => ln(c) === 'latin') : null;
      const ea = f ? kids(f).find((c) => ln(c) === 'ea') : null;
      theme[kind] = { latin: latin?.getAttribute('typeface') || null, ea: ea?.getAttribute('typeface') || null };
    }
  }
  const styles = new Map();
  let defaultPara = null; let defaultTable = null; let defRPr = null; let defPPr = null;
  if (stylesDoc) {
    const root = stylesDoc.documentElement;
    const dd = child(root, 'docDefaults');
    defRPr = child(child(dd, 'rPrDefault'), 'rPr');
    defPPr = child(child(dd, 'pPrDefault'), 'pPr');
    for (const s of kids(root).filter((c) => ln(c) === 'style')) {
      const id = wa(s, 'styleId'); if (!id) continue;
      const type = wa(s, 'type');
      const rec = { id, type, basedOn: wa(child(s, 'basedOn'), 'val'), pPr: child(s, 'pPr'), rPr: child(s, 'rPr'), name: wa(child(s, 'name'), 'val') };
      styles.set(id, rec);
      const def = s.getAttributeNS?.(W, 'default') || s.getAttribute('w:default');
      if (def === '1' || def === 'true' || def === 'on') {
        if (type === 'paragraph') defaultPara = id; else if (type === 'table') defaultTable = id;
      }
    }
  }
  const chain = (id) => { const out = []; const seen = new Set(); let cur = id; while (cur && styles.has(cur) && !seen.has(cur)) { seen.add(cur); out.unshift(styles.get(cur)); cur = styles.get(cur).basedOn; } return out; };
  // numbering: numId -> ilvl -> pPr
  const numLvl = new Map();
  if (numberingDoc) {
    const root = numberingDoc.documentElement;
    const abs = new Map();
    for (const a of kids(root).filter((c) => ln(c) === 'abstractNum')) {
      const lv = new Map();
      for (const l of kids(a).filter((c) => ln(c) === 'lvl')) lv.set(Number(wa(l, 'ilvl') ?? 0), child(l, 'pPr'));
      abs.set(wa(a, 'abstractNumId'), lv);
    }
    for (const n of kids(root).filter((c) => ln(c) === 'num')) {
      const lv = new Map(abs.get(wa(child(n, 'abstractNumId'), 'val')) ?? []);
      for (const o of kids(n).filter((c) => ln(c) === 'lvlOverride')) { const l = child(o, 'lvl'); if (l && child(l, 'pPr')) lv.set(Number(wa(o, 'ilvl') ?? 0), child(l, 'pPr')); }
      numLvl.set(wa(n, 'numId'), lv);
    }
  }
  const themeFont = (v) => { if (!v) return null; const major = /^major/.test(v); const ea = /EastAsia/.test(v); const t = theme[major ? 'majorFont' : 'minorFont']; return t ? (ea ? t.ea : t.latin) : null; };

  // Paragraph properties: later layers win, property by property.
  function paraProps(pPr, tableStyleId) {
    const styleId = wa(child(pPr, 'pStyle'), 'val') ?? defaultPara;
    const layers = [defPPr];
    if (tableStyleId) for (const s of chain(tableStyleId)) layers.push(s.pPr);
    const pchain = chain(styleId);
    for (const s of pchain) layers.push(s.pPr);
    const out = { styleId, spacing: {}, ind: {}, flags: {}, outline: null, numId: null, ilvl: 0 };
    const apply = (p) => {
      if (!p) return;
      const sp = child(p, 'spacing');
      if (sp) for (const a of ['before', 'after', 'line', 'lineRule', 'beforeAutospacing', 'afterAutospacing', 'beforeLines', 'afterLines']) { const v = wa(sp, a); if (v !== null) out.spacing[a] = v; }
      const ind = child(p, 'ind');
      if (ind) for (const [a, k] of [['left', 'left'], ['start', 'left'], ['right', 'right'], ['end', 'right'], ['firstLine', 'firstLine'], ['hanging', 'hanging'], ['leftChars', 'leftChars'], ['firstLineChars', 'firstLineChars']]) { const v = wa(ind, a); if (v !== null) { out.ind[k] = v; if (k === 'firstLine') delete out.ind.hanging; if (k === 'hanging') delete out.ind.firstLine; } }
      for (const f of ['contextualSpacing', 'keepNext', 'keepLines', 'pageBreakBefore', 'widowControl', 'snapToGrid', 'suppressAutoHyphens']) { const e = child(p, f); if (e) out.flags[f] = toggle(e); }
      const ol = child(p, 'outlineLvl'); if (ol) out.outline = num(wa(ol, 'val'));
      const np = child(p, 'numPr');
      if (np) { const id = wa(child(np, 'numId'), 'val'); if (id !== null) out.numId = id; const il = wa(child(np, 'ilvl'), 'val'); if (il !== null) out.ilvl = Number(il); }
    };
    for (const l of layers) apply(l);
    // Numbering indents sit between the style and the direct formatting.
    if (out.numId && out.numId !== '0') {
      const ind = child(numLvl.get(out.numId)?.get(out.ilvl) ?? null, 'ind');
      if (ind) for (const [a, k] of [['left', 'left'], ['start', 'left'], ['hanging', 'hanging'], ['firstLine', 'firstLine']]) { const v = wa(ind, a); if (v !== null) out.ind[k] = v; }
    }
    apply(pPr);
    // Heading level: an outline level on the style chain or the paragraph, or a built-in heading style name.
    if (out.outline === null) { for (const s of pchain) { const m = /^heading (\d)$/i.exec(s.name ?? ''); if (m) out.outline = Number(m[1]) - 1; } }
    out.isList = !!(out.numId && out.numId !== '0');
    out.styleDepth = pchain.length;
    return out;
  }
  // Run properties: docDefaults < table style < paragraph style < character style < direct.
  function runProps(rPr, paraStyleId, tableStyleId) {
    const layers = [defRPr];
    if (tableStyleId) for (const s of chain(tableStyleId)) layers.push(s.rPr);
    for (const s of chain(paraStyleId)) layers.push(s.rPr);
    const cs = wa(child(rPr, 'rStyle'), 'val'); if (cs) for (const s of chain(cs)) layers.push(s.rPr);
    layers.push(rPr);
    const out = { sz: 20, font: null, eaFont: null, b: false, caps: false, smallCaps: false, vanish: false, spacing: 0, scale: 100 };
    let ascii = null, asciiTheme = null, ea = null, eaTheme = null;
    for (const l of layers) {
      if (!l) continue;
      const sz = num(wa(child(l, 'sz'), 'val')); if (sz) out.sz = sz;
      const f = child(l, 'rFonts');
      if (f) { const a = wa(f, 'ascii') ?? wa(f, 'hAnsi'); const at = wa(f, 'asciiTheme') ?? wa(f, 'hAnsiTheme'); if (at) { asciiTheme = at; ascii = null; } if (a) { ascii = a; if (!wa(f, 'asciiTheme')) asciiTheme = null; } const e = wa(f, 'eastAsia'); const et = wa(f, 'eastAsiaTheme'); if (et) { eaTheme = et; ea = null; } if (e) { ea = e; eaTheme = null; } }
      for (const [k, t] of [['b', 'b'], ['caps', 'caps'], ['smallCaps', 'smallCaps'], ['vanish', 'vanish']]) { const e = child(l, t); if (e) out[k] = toggle(e); }
      const spc = num(wa(child(l, 'spacing'), 'val')); if (spc !== null) out.spacing = spc;
      const w = num(wa(child(l, 'w'), 'val')); if (w) out.scale = w;
    }
    out.font = asciiTheme ? themeFont(asciiTheme) ?? ascii : ascii;
    out.eaFont = eaTheme ? themeFont(eaTheme) ?? ea : ea;
    return out;
  }
  const tableStyleOf = (tbl) => wa(child(child(tbl, 'tblPr'), 'tblStyle'), 'val') ?? defaultTable;
  return { paraProps, runProps, tableStyleOf, defaultPara, styles };
}

// ---------- paragraph content ----------
const CJK = /[ᄀ-ᇿ⺀-鿿가-힯豈-﫿＀-￯]/;
const EMU_PER_TWIP = 635;

function drawingSize(d) {
  // w:drawing -> wp:inline | wp:anchor with wp:extent cx/cy (EMU)
  const holder = kids(d).find((c) => ln(c) === 'inline' || ln(c) === 'anchor');
  if (!holder) return null;
  const ext = child(holder, 'extent');
  const h = Math.round(Number(ext?.getAttribute('cy') ?? 0) / EMU_PER_TWIP);
  const w = Math.round(Number(ext?.getAttribute('cx') ?? 0) / EMU_PER_TWIP);
  if (ln(holder) === 'inline') return { h, w, inline: 1, wrap: 0, txbx: descendants(holder, 'txbx').length > 0 ? 1 : 0 };
  const wrapEl = kids(holder).find((c) => /^wrap/.test(ln(c)));
  const wrap = { wrapNone: 1, wrapSquare: 2, wrapTight: 3, wrapThrough: 4, wrapTopAndBottom: 5 }[wrapEl ? ln(wrapEl) : 'wrapNone'] ?? 1;
  const behind = holder.getAttribute('behindDoc') === '1' ? 1 : 0;
  return { h, w, inline: 0, wrap, behind, txbx: descendants(holder, 'txbx').length > 0 ? 1 : 0 };
}
function vmlSize(el) {
  // w:pict / w:object: the first v:shape / v:rect style "width:..pt;height:..pt"
  for (const s of descendants(el, 'shape').concat(descendants(el, 'rect'), descendants(el, 'roundrect'))) {
    const st = s.getAttribute('style') || '';
    const hm = /height:\s*([\d.]+)(pt|in|px)?/.exec(st); const wm = /width:\s*([\d.]+)(pt|in|px)?/.exec(st);
    const tw = (m) => (m ? Number(m[1]) * ({ pt: 20, in: 1440, px: 15 }[m[2] ?? 'pt'] ?? 20) : 0);
    const abs = /position:\s*absolute/.test(st);
    return { h: Math.round(tw(hm)), w: Math.round(tw(wm)), inline: abs ? 0 : 1, wrap: abs ? 1 : 0, txbx: descendants(s, 'textbox').length > 0 ? 1 : 0, vml: 1 };
  }
  return null;
}

// Walk the runs of a paragraph in document order. Text boxes and deleted text are kept apart.
function paragraphContent(p, R, pp, tableStyleId, fnChars) {
  const c = { ch: 0, cj: 0, words: 0, tabs: 0, lb: 0, pbLead: 0, pbIn: 0, cb: 0, mkLead: 0, mkIn: 0, imgs: [], fn: 0, fnn: 0, del: 0, ins: 0, van: 0, sizes: new Map(), fonts: new Map(), bold: 0, caps: 0, text: '' };
  const visit = (el, ctx) => {
    for (const k of kids(el)) {
      const n = ln(k);
      if (n === 'pPr' || n === 'rPr' || n === 'bookmarkStart' || n === 'bookmarkEnd' || n === 'proofErr' || n === 'commentRangeStart' || n === 'commentRangeEnd' || n === 'permStart' || n === 'permEnd') continue;
      if (n === 'del' || n === 'moveFrom') { visit(k, { ...ctx, del: true }); continue; }
      if (n === 'ins' || n === 'moveTo') { visit(k, { ...ctx, ins: true }); continue; }
      if (n === 'AlternateContent') { const ch = kids(k).find((x) => ln(x) === 'Choice') ?? kids(k).find((x) => ln(x) === 'Fallback'); if (ch) visit(ch, ctx); continue; }
      if (n === 'r') { run(k, ctx); continue; }
      if (n === 'txbxContent') continue;
      visit(k, ctx); // hyperlink, smartTag, sdt, sdtContent, fldSimple, customXml, ...
    }
  };
  const run = (r, ctx) => {
    const rp = R.runProps(child(r, 'rPr'), pp.styleId, tableStyleId);
    for (const k of kids(r)) {
      const n = ln(k);
      if (n === 't' || n === 'delText') {
        const t = k.textContent || '';
        if (ctx.del || n === 'delText') { c.del += t.length; continue; }
        if (rp.vanish) { c.van += t.length; continue; }
        if (ctx.ins) c.ins += t.length;
        let cj = 0; for (const ch of t) if (CJK.test(ch)) cj++;
        c.cj += cj; c.ch += t.length - cj;
        c.text += t;
        c.sizes.set(rp.sz, (c.sizes.get(rp.sz) ?? 0) + t.length);
        const f = rp.font ?? '?'; c.fonts.set(f, (c.fonts.get(f) ?? 0) + t.length);
        if (rp.b) c.bold += t.length; if (rp.caps || rp.smallCaps) c.caps += t.length;
      } else if (n === 'tab' || n === 'ptab') { c.tabs++; c.text += ' '; }
      else if (n === 'br' || n === 'cr') {
        const type = wa(k, 'type');
        if (type === 'page') { if (c.ch + c.cj === 0) c.pbLead++; else c.pbIn++; }
        else if (type === 'column') c.cb++;
        else { c.lb++; c.text += ' '; }
      } else if (n === 'lastRenderedPageBreak') { if (c.ch + c.cj === 0) c.mkLead++; else c.mkIn++; }
      else if (n === 'sym' || n === 'noBreakHyphen') { c.ch++; }
      else if (n === 'footnoteReference' || n === 'endnoteReference') { c.fnn++; if (n === 'footnoteReference') c.fn += fnChars.get(wa(k, 'id')) ?? 0; }
      else if (n === 'drawing') { const s = drawingSize(k); if (s) c.imgs.push(s); }
      else if (n === 'pict' || n === 'object') { const s = vmlSize(k); if (s) c.imgs.push(s); }
      else if (n === 'AlternateContent') { const ch = kids(k).find((x) => ln(x) === 'Choice') ?? kids(k).find((x) => ln(x) === 'Fallback'); if (ch) for (const d of kids(ch)) { if (ln(d) === 'drawing') { const s = drawingSize(d); if (s) c.imgs.push(s); } else if (ln(d) === 'pict') { const s = vmlSize(d); if (s) c.imgs.push(s); } } }
    }
  };
  visit(p, {});
  c.words = c.text.split(/\s+/).filter(Boolean).length;
  return c;
}
const dominant = (m, fallback) => { let best = fallback, bn = -1; for (const [k, v] of m) if (v > bn) { best = k; bn = v; } return best; };

// ---------- sections ----------
function sectionOf(sp) {
  const pg = child(sp, 'pgSz'), mar = child(sp, 'pgMar'), cols = child(sp, 'cols'), grid = child(sp, 'docGrid');
  const refs = (name) => Object.fromEntries(kids(sp).filter((c) => ln(c) === name).map((c) => [wa(c, 'type') ?? 'default', c.getAttribute('r:id')]));
  return {
    t: wa(child(sp, 'type'), 'val') ?? 'nextPage',
    pw: num(wa(pg, 'w')), ph: num(wa(pg, 'h')), orient: wa(pg, 'orient'),
    mt: num(wa(mar, 'top')), mb: num(wa(mar, 'bottom')), ml: num(wa(mar, 'left')), mr: num(wa(mar, 'right')),
    hd: num(wa(mar, 'header')), fd: num(wa(mar, 'footer')), gu: num(wa(mar, 'gutter')),
    cols: num(wa(cols, 'num')) ?? 1, csp: num(wa(cols, 'space')), ceq: wa(cols, 'equalWidth'), cw: cols ? kids(cols).filter((c) => ln(c) === 'col').map((c) => num(wa(c, 'w'))) : [],
    dg: wa(grid, 'type'), lp: num(wa(grid, 'linePitch')), tp: child(sp, 'titlePg') ? (toggle(child(sp, 'titlePg')) ? 1 : 0) : 0,
    hdr: refs('headerReference'), ftr: refs('footerReference'),
  };
}

// ---------- one document ----------
function blockList(body) {
  const out = [];
  const walk = (el, depth) => {
    for (const k of kids(el)) {
      const n = ln(k);
      if (n === 'p' || n === 'tbl') out.push(k);
      else if (n === 'sdt') walk(child(k, 'sdtContent') ?? k, depth + 1);
      else if (n === 'customXml' || n === 'smartTag' || n === 'ins' || n === 'moveTo') walk(k, depth + 1);
      else if (n === 'AlternateContent') { const ch = kids(k).find((x) => ln(x) === 'Choice') ?? kids(k).find((x) => ln(x) === 'Fallback'); if (ch) walk(ch, depth + 1); }
    }
  };
  walk(body, 0);
  return out;
}

function features(parser, ast, buf) {
  const zip = parser.getZipAdapter();
  const read = (p) => { try { return zip.readTextOrNull(p); } catch { return null; } };
  const firstNode = ast.sections.flatMap((s) => s.nodes).find((n) => n.xml);
  const doc = firstNode?.xml?.ownerDocument ?? parseXml(read('word/document.xml'));
  const body = descendants(doc.documentElement, 'body')[0];
  const stylesDoc = parser.getStylesDom?.() ?? parseXml(read('word/styles.xml'));
  const R = makeResolver(stylesDoc, parseXml(read('word/theme/theme1.xml')), parseXml(read('word/numbering.xml')));
  const fnChars = new Map();
  const fdoc = parseXml(read('word/footnotes.xml'));
  if (fdoc) for (const f of kids(fdoc.documentElement)) { if (ln(f) !== 'footnote') continue; fnChars.set(wa(f, 'id'), descendants(f, 't').reduce((a, t) => a + (t.textContent || '').length, 0)); }
  // Sections in order: each paragraph-level sectPr ends one; the body's own sectPr is the last.
  const blocks = blockList(body);
  const sects = [];
  for (const b of blocks) if (ln(b) === 'p') { const sp = child(child(b, 'pPr'), 'sectPr'); if (sp) sects.push(sectionOf(sp)); }
  const bodySp = child(body, 'sectPr'); sects.push(bodySp ? sectionOf(bodySp) : { t: 'nextPage', pw: 12240, ph: 15840, mt: 1440, mb: 1440, ml: 1440, mr: 1440, cols: 1, hdr: {}, ftr: {} });
  // Header and footer parts, by relationship id.
  const rels = parseXml(read('word/_rels/document.xml.rels'));
  const relTarget = new Map(); if (rels) for (const r of kids(rels.documentElement)) relTarget.set(r.getAttribute('Id'), r.getAttribute('Target'));
  const hf = {};
  for (const s of sects) for (const id of [...Object.values(s.hdr), ...Object.values(s.ftr)]) {
    if (!id || hf[id]) continue;
    const target = relTarget.get(id); if (!target) continue;
    const x = parseXml(read(`word/${target.replace(/^\/?word\//, '')}`)); if (!x) continue;
    const ps = descendants(x.documentElement, 'p');
    let ch = 0, maxSz = 0, imgH = 0, floatH = 0, lb = 0;
    for (const p of ps) { const pp = R.paraProps(child(p, 'pPr'), null); const c = paragraphContent(p, R, pp, null, fnChars); ch += c.ch + c.cj; lb += c.lb; maxSz = Math.max(maxSz, dominant(c.sizes, 0)); for (const im of c.imgs) { if (im.inline) imgH = Math.max(imgH, im.h); else floatH = Math.max(floatH, im.h); } }
    hf[id] = { paras: ps.length, ch, lb, sz: maxSz, imgH, floatH, tbl: descendants(x.documentElement, 'tbl').length };
  }
  // Engine node ids by element, for the per-block estimates.
  const idOf = new Map(); for (const s of ast.sections) for (const n of s.nodes) if (n.xml) idOf.set(n.xml, n.id);
  const fonts = []; const fontIx = (f) => { let i = fonts.indexOf(f); if (i < 0) { fonts.push(f); i = fonts.length - 1; } return i; };
  const styleIds = []; const styleIx = (s) => { let i = styleIds.indexOf(s); if (i < 0) { styleIds.push(s); i = styleIds.length - 1; } return i; };

  function paraRecord(p, si, tableStyleId) {
    const pp = R.paraProps(child(p, 'pPr'), tableStyleId);
    const c = paragraphContent(p, R, pp, tableStyleId, fnChars);
    const mark = R.runProps(child(child(p, 'pPr'), 'rPr'), pp.styleId, tableStyleId);
    const sp = pp.spacing, ind = pp.ind;
    const total = c.ch + c.cj || 1;
    const rec = {
      k: 'p', s: si, ch: c.ch, cj: c.cj, w: c.words, tb: c.tabs, lb: c.lb,
      sz: dominant(c.sizes, mark.sz), szx: c.sizes.size ? Math.max(...c.sizes.keys()) : mark.sz, mk: mark.sz,
      f: fontIx(dominant(c.fonts, mark.font ?? '?')), bo: r2(c.bold / total), cap: r2(c.caps / total),
      lr: sp.lineRule ?? 'auto', ln: num(sp.line), sb: num(sp.before), sa: num(sp.after), sba: ['1', 'true', 'on'].includes(String(sp.beforeAutospacing)) ? 1 : 0, saa: ['1', 'true', 'on'].includes(String(sp.afterAutospacing)) ? 1 : 0,
      sbl: num(sp.beforeLines), sal: num(sp.afterLines),
      cs: pp.flags.contextualSpacing ? 1 : 0, st: styleIx(pp.styleId ?? ''),
      il: num(ind.left), ir: num(ind.right), ifl: num(ind.firstLine), ih: num(ind.hanging), ilc: num(ind.leftChars),
      li: pp.isList ? 1 : 0, lvl: pp.ilvl, ol: pp.outline ?? -1,
      pbb: pp.flags.pageBreakBefore ? 1 : 0, kn: pp.flags.keepNext ? 1 : 0, kl: pp.flags.keepLines ? 1 : 0, wc: pp.flags.widowControl === false ? 0 : 1, sg: pp.flags.snapToGrid === false ? 0 : 1,
      mkLead: c.mkLead, mkIn: c.mkIn, pbLead: c.pbLead, pbIn: c.pbIn, cb: c.cb,
      img: c.imgs.map((m) => [m.h, m.w, m.inline, m.wrap, m.behind ?? 0, m.txbx, m.vml ?? 0]),
      fn: c.fn, fnn: c.fnn, del: c.del, ins: c.ins, van: c.van,
    };
    const ownSect = child(child(p, 'pPr'), 'sectPr'); if (ownSect) rec.sect = 1;
    return { rec, text: c.text };
  }

  const out = []; const texts = [];
  let si = 0; let truncated = 0; let mkSeen = 0;
  for (const b of blocks) {
    if (out.length >= MAX_BLOCKS) { truncated = 1; break; }
    if (ln(b) === 'p') {
      const { rec, text } = paraRecord(b, si, null);
      const id = idOf.get(b); rec.id = id ?? null;
      out.push(rec); texts.push(text); mkSeen += rec.mkLead + rec.mkIn;
      if (rec.sect) si = Math.min(si + 1, sects.length - 1);
    } else {
      const ts = R.tableStyleOf(b);
      const tblPr = child(b, 'tblPr');
      const grid = kids(child(b, 'tblGrid')).map((g) => num(wa(g, 'w')) ?? 0);
      const mar = child(tblPr, 'tblCellMar');
      const rows = []; let mkLead = 0, mkRows = 0, firstText = '', nested = 0;
      for (const tr of kids(b).filter((c) => ln(c) === 'tr')) {
        if (rows.length >= MAX_ROWS) { truncated = 1; break; }
        const trPr = child(tr, 'trPr'); const trH = child(trPr, 'trHeight');
        const cells = []; let col = 0; let rowMk = 0;
        for (const tc of kids(tr).filter((c) => ln(c) === 'tc' || ln(c) === 'sdt')) {
          const cell = ln(tc) === 'sdt' ? child(child(tc, 'sdtContent'), 'tc') ?? tc : tc;
          const tcPr = child(cell, 'tcPr'); const span = num(wa(child(tcPr, 'gridSpan'), 'val')) ?? 1;
          const gw = grid.slice(col, col + span).reduce((a, x) => a + x, 0); col += span;
          const tcw = child(tcPr, 'tcW'); const tw = wa(tcw, 'type') === 'dxa' ? num(wa(tcw, 'w')) : null;
          const vm = child(tcPr, 'vMerge'); const vcont = vm && wa(vm, 'val') !== 'restart' ? 1 : 0;
          let ch = 0, paras = 0, lb = 0, spc = 0, imgH = 0, szs = new Map(), lr = null, lnv = null, fnt = null, cellMk = 0;
          for (const p of descendants(cell, 'p')) {
            const { rec, text } = paraRecord(p, si, ts);
            paras++; ch += rec.ch + rec.cj; lb += rec.lb; spc += (rec.sb ?? 0) + (rec.sa ?? 0); szs.set(rec.sz, (szs.get(rec.sz) ?? 0) + rec.ch + 1);
            for (const im of rec.img) if (im[2]) imgH += im[0];
            if (lr === null) { lr = rec.lr; lnv = rec.ln; fnt = rec.f; }
            // Word writes a marker in every cell of a row that a page ends in, so a row counts once (its busiest cell).
            // A marker before the first text of the table moves the start of the table to the next page.
            if (rows.length === 0 && cells.length === 0 && paras === 1) mkLead = rec.mkLead;
            cellMk += rec.mkLead + rec.mkIn;
            if (!firstText && text.trim().length >= 3) firstText = text;
          }
          nested += descendants(cell, 'tbl').length; rowMk = Math.max(rowMk, cellMk);
          cells.push([ch, tw ?? gw, paras, dominant(szs, 20), vcont, lb, imgH, spc, lr === 'auto' ? 0 : lr === 'exact' ? 2 : 1, lnv, fnt]);
        }
        mkRows += rowMk;
        rows.push([num(wa(trH, 'val')), wa(trH, 'hRule') === 'exact' ? 2 : trH ? 1 : 0, child(trPr, 'cantSplit') ? 1 : 0, child(trPr, 'tblHeader') ? 1 : 0, cells]);
      }
      const tblW = child(tblPr, 'tblW');
      const rec = { k: 't', s: si, id: idOf.get(b) ?? null, rows, grid: grid.reduce((a, x) => a + x, 0), ncol: grid.length, tw: num(wa(tblW, 'w')), twt: wa(tblW, 'type'), cm: mar ? ['left', 'right', 'top', 'bottom'].map((s) => num(wa(child(mar, s) ?? child(mar, s === 'left' ? 'start' : s === 'right' ? 'end' : s), 'w'))) : null, nested, mkLead, mkIn: Math.max(0, mkRows - mkLead), flt: child(tblPr, 'tblpPr') ? 1 : 0 };
      out.push(rec); texts.push(firstText); mkSeen += rec.mkLead + rec.mkIn;
    }
  }
  const settings = parseXml(read('word/settings.xml'));
  const sroot = settings?.documentElement;
  const compat = sroot ? descendants(sroot, 'compatSetting').find((c) => wa(c, 'name') === 'compatibilityMode') : null;
  const appX = parseXml(read('docProps/app.xml'));
  const appVal = (n) => { const e = appX ? descendants(appX.documentElement, n)[0] : null; return e ? e.textContent : null; };
  const rawDoc = read('word/document.xml') ?? '';
  return {
    blocks: out, texts, sects, hf, fonts, nStyles: styleIds.length, truncated,
    compat: compat ? num(wa(compat, 'val')) : null,
    autoHyph: sroot && child(sroot, 'autoHyphenation') ? (toggle(child(sroot, 'autoHyphenation')) ? 1 : 0) : 0,
    defTab: sroot ? num(wa(child(sroot, 'defaultTabStop'), 'val')) : null,
    evenOdd: sroot && child(sroot, 'evenAndOddHeaders') ? 1 : 0,
    trackRevisions: sroot && child(sroot, 'trackRevisions') ? 1 : 0,
    app: { name: appVal('Application'), ver: appVal('AppVersion'), pages: num(appVal('Pages')), words: num(appVal('Words')), lines: num(appVal('Lines')), paras: num(appVal('Paragraphs')), chars: num(appVal('Characters')) },
    markers: { engineDom: mkSeen, raw: (rawDoc.match(/<w:lastRenderedPageBreak\b/g) ?? []).length, rawPageBreaks: (rawDoc.match(/<w:br\b[^>]*w:type="page"/g) ?? []).length },
  };
}

// ---------- LibreOffice ----------
const execP = (cmd, args, opts = {}) => new Promise((resolve) => execFile(cmd, args, { maxBuffer: 512 * 1024 * 1024, encoding: 'utf8', ...opts }, (err, stdout, stderr) => resolve({ err, stdout, stderr })));
function soffice(worker, file, dir) {
  return new Promise((resolve) => {
    const p = spawn('soffice', [`-env:UserInstallation=file:///tmp/s1-lo-${worker}`, '--headless', '--norestore', '--nolockcheck', '--convert-to', 'pdf', '--outdir', dir, file], { stdio: ['ignore', 'pipe', 'pipe'] });
    let log = ''; p.stdout.on('data', (d) => (log += d)); p.stderr.on('data', (d) => (log += d));
    const timer = setTimeout(() => { p.kill('SIGKILL'); resolve({ timedOut: true, log }); }, 240000);
    p.on('close', () => { clearTimeout(timer); resolve({ timedOut: false, log }); });
  });
}
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const decode = (s) => s.replace(/&(#x?[0-9a-f]+|\w+);/gi, (m, e) => (e[0] === '#' ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : Number(e.slice(1))) : ENT[e] ?? m));
const norm = (s) => s.normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');

async function layoutFromPdf(pdf) {
  const info = await execP('pdfinfo', [pdf]);
  const pages = Number(/Pages:\s+(\d+)/.exec(info.stdout ?? '')?.[1]);
  const size = /Page size:\s+([\d.]+) x ([\d.]+)/.exec(info.stdout ?? '');
  const bb = await execP('pdftotext', ['-bbox', pdf, '-']);
  const words = []; // [page, x, y, norm]
  let page = 0; const bottoms = [];
  const re = /<page\b[^>]*>|<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="[\d.]+" yMax="([\d.]+)">([^<]*)<\/word>/g;
  let m;
  while ((m = re.exec(bb.stdout ?? ''))) {
    if (m[0].startsWith('<page')) { page++; bottoms.push(0); continue; }
    const t = norm(decode(m[4])); if (!t) continue;
    words.push([page, Number(m[1]), Number(m[2]), t]);
    bottoms[page - 1] = Math.max(bottoms[page - 1], Number(m[3]));
  }
  return { pages, pw: size ? Number(size[1]) : null, ph: size ? Number(size[2]) : null, words, bottoms: bottoms.map((b) => Math.round(b)) };
}

// Find each block's text in the PDF: the page and the height of its first word. Text whose opening occurs once in
// the PDF is an anchor; the anchors that keep document order (the longest increasing chain) are trusted, and every
// other block is searched for only between the trusted anchors around it. One wrong early match cannot derail the rest.
function matchBlocks(texts, words) {
  let S = ''; const starts = [];
  for (const w of words) { starts.push(S.length); S += w[3]; }
  const wordAt = (pos) => { let lo = 0, hi = starts.length - 1; while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (starts[mid] <= pos) lo = mid; else hi = mid - 1; } return words[lo]; };
  const keys = texts.map((t) => norm(t || '').slice(0, 40));
  const unique = [];
  keys.forEach((k, i) => {
    if (k.length < 12) return;
    const first = S.indexOf(k);
    if (first >= 0 && S.indexOf(k, first + 1) < 0) unique.push([i, first]);
  });
  // longest chain of anchors increasing in both block order and position
  const n = unique.length; const tails = []; const prev = new Array(n).fill(-1); const tailIx = [];
  for (let j = 0; j < n; j++) {
    const pos = unique[j][1];
    let lo = 0, hi = tails.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (tails[mid] < pos) lo = mid + 1; else hi = mid; }
    tails[lo] = pos; tailIx[lo] = j; prev[j] = lo > 0 ? tailIx[lo - 1] : -1;
  }
  const pos = new Array(texts.length).fill(-1);
  for (let j = tails.length ? tailIx[tails.length - 1] : -1; j >= 0; j = prev[j]) pos[unique[j][0]] = unique[j][1];
  // fill the gaps: search each remaining block between the anchors around it, in order
  let left = 0; let rightIx = 0;
  const anchorsAfter = []; for (let i = texts.length - 1, next = S.length; i >= 0; i--) { anchorsAfter[i] = next; if (pos[i] >= 0) next = pos[i]; }
  for (let i = 0; i < texts.length; i++) {
    if (pos[i] >= 0) { left = pos[i] + Math.min(keys[i].length, 1); continue; }
    const k = keys[i]; if (k.length < 6) continue;
    const at = S.indexOf(k, left);
    if (at >= 0 && at < anchorsAfter[i]) { pos[i] = at; left = at + 1; }
  }
  let matched = 0;
  const res = pos.map((p) => { if (p < 0) return null; matched++; const w = wordAt(p); return [w[0], Math.round(w[2] * 10) / 10, Math.round(w[1])]; });
  return { res, matched, anchors: tails.length };
}

// ---------- main ----------
async function fetchDoc(id) {
  if (LOCAL_DOCS) { const f = path.join(LOCAL_DOCS, `${id}.docx`); return fs.existsSync(f) ? fs.readFileSync(f) : null; }
  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const ac = new AbortController(); const to = setTimeout(() => ac.abort(), 60000);
      const res = await fetch(`https://docxcorp.us/documents/${id}.docx`, { signal: ac.signal });
      clearTimeout(to);
      if (res.ok) return Buffer.from(await res.arrayBuffer());
      if (res.status === 404) return null;
    } catch { /* retry */ }
    await new Promise((r) => setTimeout(r, 2000 * (attempt + 1)));
  }
  return null;
}

async function one(p, worker) {
  const row = { id: p.id, bucket: p.bucket, lang: p.lang, type: p.type, metaWords: p.words, outcome: 'ok' };
  const t0 = Date.now();
  const buf = await fetchDoc(p.id);
  if (!buf) return { ...row, outcome: 'fetch_failed' };
  // The corpus id is not the hash of the served bytes (checked: 0 of 40); the hash is kept so a rerun can tell
  // whether the corpus served the same file.
  row.sha256 = crypto.createHash('sha256').update(buf).digest('hex');
  row.bytes = buf.length;
  let feat;
  try {
    // Macros are kept, never run: the study only reads the file.
    const parser = new DocxParser(buf, { allowMacros: true });
    const ast = await parser.getAST();
    const stats = computeDocStats(ast);
    row.e0 = stats.pages; row.e0terms = Object.fromEntries(Object.entries(stats.pageTerms).map(([k, v]) => [k, r2(v)])); row.words = stats.words;
    let summary = null; try { summary = parser.getStructuralSummary(); } catch { /* none */ }
    const e1 = summary?.nodePages ?? {}; row.e1t = summary?.totalPages ?? Math.max(1, ...Object.values(e1));
    const pm = buildPageMap(ast); row.e2t = pm.totalPages;
    feat = features(parser, ast, buf);
    for (const b of feat.blocks) { if (b.id) { b.e1 = e1[b.id] ?? null; b.e2 = pm.nodePages[b.id] ?? null; } delete b.id; }
  } catch (e) { return { ...row, outcome: 'parse_failed', detail: String(e?.message ?? e).slice(0, 160) }; }
  row.parseMs = Date.now() - t0;
  const { texts, ...rest } = feat;
  Object.assign(row, rest);
  if (RENDER) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), `s1-${worker}-`));
    try {
      const file = path.join(dir, `${p.id}.docx`); fs.writeFileSync(file, buf);
      const t1 = Date.now();
      const r = await soffice(worker, file, dir);
      row.renderMs = Date.now() - t1;
      const pdf = path.join(dir, `${p.id}.pdf`);
      if (r.timedOut) row.lo = { outcome: 'timed_out' };
      else if (!fs.existsSync(pdf)) row.lo = { outcome: 'render_failed', detail: r.log.replace(/\s+/g, ' ').replace(/\/tmp\/\S+/g, '').slice(0, 120) };
      else {
        const lay = await layoutFromPdf(pdf);
        const { res, matched, anchors } = matchBlocks(texts, lay.words);
        row.lo = { outcome: 'rendered', pages: lay.pages, pw: lay.pw, ph: lay.ph, bottoms: lay.bottoms, words: lay.words.length, matched, anchors };
        row.blocks.forEach((b, i) => { b.lo = res[i]; });
      }
    } finally { fs.rmSync(dir, { recursive: true, force: true }); }
  }
  return row;
}

/** The reading process of each busy worker, and why it was stopped, if it was. */
const busy = new Map();
const stopWorker = (w, why) => {
  const job = busy.get(w);
  if (!job || job.stopped) return;
  job.stopped = why;
  job.child.kill('SIGKILL');
  // LibreOffice runs as a process of its own; stop this worker's copy too.
  execFile('pkill', ['-9', '-f', `s1-lo-${w}`], () => undefined);
};
/** Memory of each busy worker in kB: its reading process, everything below it, and its LibreOffice. */
function workerMemory() {
  const procs = execFileSync('ps', ['-eo', 'pid=,ppid=,rss=,args='], { encoding: 'utf8' }).split('\n').filter(Boolean).map((line) => {
    const m = /^\s*(\d+)\s+(\d+)\s+(\d+)\s+(.*)$/.exec(line);
    return m ? { pid: Number(m[1]), ppid: Number(m[2]), rss: Number(m[3]), args: m[4] } : null;
  }).filter(Boolean);
  const below = new Map();
  for (const proc of procs) below.set(proc.ppid, [...(below.get(proc.ppid) ?? []), proc]);
  const out = new Map();
  for (const [w, job] of busy) {
    const seen = new Set();
    const stack = [job.child.pid];
    while (stack.length) { const pid = stack.pop(); if (seen.has(pid)) continue; seen.add(pid); for (const c of below.get(pid) ?? []) stack.push(c.pid); }
    for (const proc of procs) if (proc.args.includes(`s1-lo-${w}`)) seen.add(proc.pid);
    out.set(w, procs.filter((proc) => seen.has(proc.pid)).reduce((sum, proc) => sum + proc.rss, 0));
  }
  return out;
}
function guardMemory() {
  let free;
  try { free = Number(/MemAvailable:\s+(\d+)/.exec(fs.readFileSync('/proc/meminfo', 'utf8'))?.[1]) / 1024; } catch { return; }
  if (!(free < MIN_FREE_MB) || !busy.size) return;
  const used = [...workerMemory()].sort((a, b) => b[1] - a[1]);
  if (used.length) {
    console.log(`shard ${shard}: ${Math.round(free)} MB free; stopping worker ${used[0][0]} (${Math.round(used[0][1] / 1024)} MB)`);
    stopWorker(used[0][0], `out_of_memory`);
  }
}

function inChild(p, w) {
  return new Promise((resolve) => {
    const c = fork(fileURLToPath(import.meta.url), process.argv.slice(2), {
      env: { ...process.env, S1_CHILD: '1' }, execArgv: [`--max-old-space-size=${CHILD_HEAP_MB}`], stdio: ['ignore', 'inherit', 'inherit', 'ipc'],
    });
    const job = { child: c, stopped: '' };
    busy.set(w, job);
    let settled = false;
    const finish = (row) => { if (settled) return; settled = true; clearTimeout(timer); busy.delete(w); resolve(row); };
    const timer = setTimeout(() => stopWorker(w, 'timed_out'), DOC_TIMEOUT_MS);
    c.on('message', (row) => { finish(row); c.kill(); });
    c.on('exit', (code, signal) => finish(
      job.stopped === 'timed_out' ? { id: p.id, bucket: p.bucket, outcome: 'timed_out', detail: `no result in ${DOC_TIMEOUT_MS / 1000} s` }
      : job.stopped === 'out_of_memory' ? { id: p.id, bucket: p.bucket, outcome: 'out_of_memory', detail: `stopped when the runner had less than ${MIN_FREE_MB} MB free` }
      : { id: p.id, bucket: p.bucket, outcome: 'crashed', detail: `the reading process stopped (${code ?? signal})` }));
    c.send({ p, w });
  });
}

if (CHILD) {
  process.once('message', async ({ p, w }) => {
    let row;
    try { row = await one(p, w); } catch (e) { row = { id: p.id, bucket: p.bucket, outcome: 'crashed', detail: String(e?.message ?? e).slice(0, 160) }; }
    process.send(row, () => process.exit(0));
  });
} else {
  // Each row is written when its document is done, so a shard that is stopped keeps what it collected.
  const outFile = path.join(outDir, `shard-${String(shard).padStart(3, '0')}.jsonl`);
  fs.writeFileSync(outFile, '');
  let next = 0, done = 0;
  const counts = {};
  const worker = async (w) => {
    while (next < mine.length) {
      const p = mine[next++];
      const row = await inChild(p, w);
      const key = row.outcome === 'ok' ? `ok/${row.lo?.outcome ?? 'not_rendered'}` : row.outcome;
      counts[key] = (counts[key] ?? 0) + 1;
      fs.appendFileSync(outFile, JSON.stringify(row) + '\n');
      if (++done % 10 === 0) console.log(`shard ${shard}: ${done}/${mine.length}`, JSON.stringify(counts));
    }
  };
  const guard = setInterval(guardMemory, 500);
  await Promise.all(Array.from({ length: WORKERS }, (_, w) => worker(w)));
  clearInterval(guard);
  fs.writeFileSync(outFile + '.gz', zlib.gzipSync(fs.readFileSync(outFile)));
  fs.rmSync(outFile);
  console.log(`shard ${shard} done: ${mine.length} documents`, JSON.stringify(counts));
}
