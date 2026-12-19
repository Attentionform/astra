// The layouts and operations of the Word oracle for merging and splitting cells. `doc` is a layout (widths and rows);
// `word` is the PowerShell that does the same in Word; `astra` is the operation list. Word's answers are in
// tests/fixtures/word-table-oracle.json, produced by scratch/m2-table-oracle (Word 16.0, 2026-12-09).
const make = (widths, rows) => ({ widths, rows });
export const W4 = [1500, 2500, 2000, 3000];
const grid = (n, widths = W4, mod) => Array.from({ length: n }, (_, i) => Array.from({ length: widths.length }, (_, j) => (mod && mod(i, j)) ?? `r${i + 1}c${j + 1}`));

const m = (fromRow, fromCol, toRow, toCol) => [{ action: 'table', operation: 'mergeCells', target: 'table:1', fromRow, fromCol, toRow, toCol }];
const wm = (r1, c1, r2, c2) => `$t.Cell(${r1},${c1}).Merge($t.Cell(${r2},${c2}))`;
export const mergeCases = [
  { name: 'm01-row-text', doc: make(W4, grid(3)), word: wm(2, 1, 2, 3), astra: m(2, 1, 2, 3) },
  { name: 'm02-first-empty', doc: make(W4, grid(3, W4, (i, j) => (i === 1 && j === 0 ? '' : undefined))), word: wm(2, 1, 2, 3), astra: m(2, 1, 2, 3) },
  { name: 'm03-middle-empty', doc: make(W4, grid(3, W4, (i, j) => (i === 1 && j === 1 ? '' : undefined))), word: wm(2, 1, 2, 3), astra: m(2, 1, 2, 3) },
  { name: 'm04-vertical', doc: make(W4, grid(3)), word: wm(1, 2, 3, 2), astra: m(1, 2, 3, 2) },
  { name: 'm05-block', doc: make(W4, grid(3)), word: wm(1, 1, 2, 2), astra: m(1, 1, 2, 2) },
  { name: 'm06-paragraphs', doc: make(W4, grid(3).map((r, i) => r.map((t, j) => (i === 1 && j < 3 ? { paras: [t + 'a', t + 'b'] } : t)))), word: wm(2, 1, 2, 3), astra: m(2, 1, 2, 3) },
  { name: 'm07-cut-hmerge', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], ['r2c1', { t: 'r2c2', span: 2 }, 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']]), word: wm(1, 1, 2, 2), astra: m(1, 1, 2, 2) },
  { name: 'm08-cut-vmerge', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], ['r2c1', { t: 'r2c2', v: 'restart' }, 'r2c3', 'r2c4'], ['r3c1', { t: '', v: 'continue' }, 'r3c3', 'r3c4'], ['r4c1', 'r4c2', 'r4c3', 'r4c4']]), word: wm(1, 1, 2, 2), astra: m(1, 1, 2, 2) },
  { name: 'm09-whole', doc: make(W4, grid(3)), word: wm(1, 1, 3, 4), astra: m(1, 1, 3, 4) },
  { name: 'm10-single', doc: make(W4, grid(3)), word: wm(2, 2, 2, 2), astra: m(2, 2, 2, 2) },
  { name: 'm11-vcut-bottom', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], ['r2c1', { t: 'r2c2', v: 'restart' }, 'r2c3', 'r2c4'], ['r3c1', { t: '', v: 'continue' }, 'r3c3', 'r3c4'], ['r4c1', 'r4c2', 'r4c3', 'r4c4']]), word: wm(3, 1, 4, 2), astra: m(3, 1, 4, 2) },
  { name: 'm12-top-two-rows-all-cols', doc: make(W4, grid(3)), word: wm(1, 1, 2, 4), astra: m(1, 1, 2, 4) },
  { name: 'm13-all-rows-cols12', doc: make(W4, grid(3)), word: wm(1, 1, 3, 2), astra: m(1, 1, 3, 2) },
  { name: 'm14-all-rows-cols34', doc: make(W4, grid(3)), word: wm(1, 3, 3, 4), astra: m(1, 3, 3, 4) },
  { name: 'm15-full-row', doc: make(W4, grid(3)), word: wm(2, 1, 2, 4), astra: m(2, 1, 2, 4) },
  { name: 'm16-full-column', doc: make(W4, grid(3)), word: wm(1, 4, 3, 4), astra: m(1, 4, 3, 4) },
];

export const W3 = [3000, 3000, 3000];


const plain = (n, widths) => Array.from({ length: n }, (_, i) => widths.map((_, j) => `r${i + 1}c${j + 1}`));
const sp = (r, c, columns, rows) => [{ action: 'table', operation: 'splitCell', target: 'table:1', rowIndex: r, colIndex: c, ...(columns ? { columns } : {}), ...(rows ? { rows } : {}) }];
const wsplit = (r, c, rows, cols) => `$t.Cell(${r},${c}).Split(${rows},${cols})`;
const withParas = (rows, r, c, n) => rows.map((row, i) => row.map((t, j) => (i === r && j === c ? { paras: Array.from({ length: n }, (_, k) => `p${k + 1}`) } : t)));
const hspan = [['r1c1', 'r1c2', 'r1c3', 'r1c4'], ['r2c1', 'r2c2', 'r2c3', 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']];
const mergedRow = [['r1c1', 'r1c2', 'r1c3', 'r1c4'], [{ t: 'r2c1', span: 3 }, 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']];
const tall = (n) => [['r1c1', 'r1c2', 'r1c3'], ...Array.from({ length: n }, (_, i) => [`r${i + 2}c1`, i === 0 ? { t: 'r2c2', v: 'restart' } : { t: '', v: 'continue' }, `r${i + 2}c3`]), [`r${n + 2}c1`, `r${n + 2}c2`, `r${n + 2}c3`]];
const block = [['r1c1', 'r1c2', 'r1c3', 'r1c4'], ['r2c1', { t: 'r2c2', span: 2, v: 'restart' }, 'r2c4'], ['r3c1', { t: '', span: 2, v: 'continue' }, 'r3c4'], ['r4c1', 'r4c2', 'r4c3', 'r4c4']];
export const splitCases = [
  { name: 's01-plain-cols2', doc: make(W3, plain(3, W3)), word: wsplit(2, 2, 1, 2), astra: sp(2, 2, 2) },
  { name: 's02-plain-cols3', doc: make(W3, plain(3, W3)), word: wsplit(2, 2, 1, 3), astra: sp(2, 2, 3) },
  { name: 's03-paras5-cols2', doc: make(W3, withParas(plain(3, W3), 1, 1, 5)), word: wsplit(2, 2, 1, 2), astra: sp(2, 2, 2) },
  { name: 's04-paras5-cols3', doc: make(W3, withParas(plain(3, W3), 1, 1, 5)), word: wsplit(2, 2, 1, 3), astra: sp(2, 2, 3) },
  { name: 's05-paras2-cols3', doc: make(W3, withParas(plain(3, W3), 1, 1, 2)), word: wsplit(2, 2, 1, 3), astra: sp(2, 2, 3) },
  { name: 's06-plain-rows2', doc: make(W3, plain(3, W3)), word: wsplit(2, 2, 2, 1), astra: sp(2, 2, undefined, 2) },
  { name: 's07-plain-2x2', doc: make(W3, plain(3, W3)), word: wsplit(2, 2, 2, 2), astra: sp(2, 2, 2, 2) },
  { name: 's08-plain-rows3', doc: make(W3, plain(3, W3)), word: wsplit(2, 2, 3, 1), astra: sp(2, 2, undefined, 3) },
  { name: 's09-plain-default', doc: make(W3, plain(3, W3)), word: wsplit(2, 2, 1, 2), astra: sp(2, 2) },
  { name: 's10-span3-unmerge', doc: make(W4, mergedRow), word: wsplit(2, 1, 1, 3), astra: sp(2, 1) },
  { name: 's11-span3-cols2', doc: make(W4, mergedRow), word: wsplit(2, 1, 1, 2), astra: sp(2, 1, 2) },
  { name: 's12-span3-cols4', doc: make(W4, mergedRow), word: wsplit(2, 1, 1, 4), astra: sp(2, 1, 4) },
  { name: 's13-tall3-unmerge', doc: make(W3, tall(3)), word: wsplit(2, 2, 3, 1), astra: sp(2, 2, undefined, 3) },
  { name: 's14-tall3-default', doc: make(W3, tall(3)), word: null, astra: sp(2, 2) },
  { name: 's15-tall4-rows2', doc: make(W3, tall(4)), word: wsplit(2, 2, 2, 1), astra: sp(2, 2, undefined, 2) },
  { name: 's16-tall3-rows2', doc: make(W3, tall(3)), word: wsplit(2, 2, 2, 1), astra: sp(2, 2, undefined, 2) },
  { name: 's17-tall3-cols2', doc: make(W3, tall(3)), word: wsplit(2, 2, 1, 2), astra: sp(2, 2, 2) },
  { name: 's18-block-2x2', doc: make(W4, block), word: wsplit(2, 2, 2, 2), astra: sp(2, 2, 2, 2) },
  { name: 's19-block-cols2', doc: make(W4, block), word: wsplit(2, 2, 1, 2), astra: sp(2, 2, 2) },
  { name: 's20-block-rows2', doc: make(W4, block), word: wsplit(2, 2, 2, 1), astra: sp(2, 2, undefined, 2) },
  { name: 's21-uneven-cols2', doc: make(W4, hspan), word: wsplit(2, 2, 1, 2), astra: sp(2, 2, 2) },
  { name: 's22-uneven-cols3', doc: make(W4, hspan), word: wsplit(2, 4, 1, 3), astra: sp(2, 4, 3) },
  { name: 's23-uneven-rows2cols2', doc: make(W4, hspan), word: wsplit(2, 3, 2, 2), astra: sp(2, 3, 2, 2) },
  { name: 's24-paras-rows2', doc: make(W3, withParas(plain(3, W3), 1, 1, 3)), word: wsplit(2, 2, 2, 1), astra: sp(2, 2, undefined, 2) },
  { name: 's25-first-cell-cols2', doc: make(W3, plain(3, W3)), word: wsplit(1, 1, 1, 2), astra: sp(1, 1, 2) },
  { name: 's26-last-cell-cols2', doc: make(W3, plain(3, W3)), word: wsplit(3, 3, 1, 2), astra: sp(3, 3, 2) },
  { name: 's27-last-row-rows2', doc: make(W3, plain(3, W3)), word: wsplit(3, 2, 2, 1), astra: sp(3, 2, undefined, 2) },
  { name: 's28-one-by-one', doc: make(W3, plain(3, W3)), word: wsplit(2, 2, 1, 1), astra: sp(2, 2, 1, 1) },
  { name: 's29-tall3-rows4', doc: make(W3, tall(3)), word: wsplit(2, 2, 4, 1), astra: sp(2, 2, undefined, 4) },
  { name: 's30-too-many-columns', doc: make([1000, 1000], plain(2, [1, 2])), word: wsplit(1, 1, 1, 64), astra: sp(1, 1, 64) },
];

// Column operations. Word: Selection.InsertColumnsRight and Selection.Cells.Delete(wdDeleteCellsEntireColumn).
const W4s = [900, 1800, 1300, 2000];
const ar = (afterIndex, width) => [{ action: 'table', operation: 'addColumn', target: 'table:1', afterIndex, ...(width ? { width } : {}) }];
const dc = (index) => [{ action: 'table', operation: 'deleteColumn', target: 'table:1', index }];
const wadd = (col) => `$t.Cell(2,${col}).Select(); $word.Selection.InsertColumnsRight()`;
const wdel = (cell) => `$t.Cell(2,${cell}).Select(); $word.Selection.Cells.Delete(3)`;
const p3 = (widths) => plain(3, widths);
export const columnCases = [
  { name: 'c01-add-after-2', doc: make(W4, p3(W4)), word: wadd(2), astra: ar(2) },
  { name: 'c02-add-at-end', doc: make(W4, p3(W4)), word: wadd(4), astra: ar(4) },
  { name: 'c03-add-after-1', doc: make(W4, p3(W4)), word: wadd(1), astra: ar(1) },
  { name: 'c04-add-narrow-table', doc: make(W4s, p3(W4s)), word: wadd(2), astra: ar(2) },
  { name: 'c05-add-narrow-end', doc: make(W4s, p3(W4s)), word: wadd(4), astra: ar(4) },
  { name: 'c06-delete-2', doc: make(W4, p3(W4)), word: wdel(2), astra: dc(2) },
  { name: 'c07-delete-last', doc: make(W4, p3(W4)), word: wdel(4), astra: dc(4) },
  { name: 'c08-delete-first', doc: make(W4, p3(W4)), word: wdel(1), astra: dc(1) },
  { name: 'c09-delete-narrow', doc: make(W4s, p3(W4s)), word: wdel(3), astra: dc(3) },
  { name: 'c10-delete-through-span', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], [{ t: 'head', span: 3 }, 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']]), word: `$t.Cell(3,2).Select(); $word.Selection.Cells.Delete(3)`, astra: dc(2) },
  { name: 'c11-delete-span-edge', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], [{ t: 'head', span: 3 }, 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']]), word: `$t.Cell(3,3).Select(); $word.Selection.Cells.Delete(3)`, astra: dc(3) },
  { name: 'c12-delete-beside-span', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], [{ t: 'head', span: 3 }, 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']]), word: `$t.Cell(3,4).Select(); $word.Selection.Cells.Delete(3)`, astra: dc(4) },
  { name: 'c13-delete-through-vmerge', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], ['r2c1', { t: 'v', v: 'restart' }, 'r2c3', 'r2c4'], ['r3c1', { t: '', v: 'continue' }, 'r3c3', 'r3c4']]), word: `$t.Cell(1,2).Select(); $word.Selection.Cells.Delete(3)`, astra: dc(2) },
  { name: 'c14-delete-only-span-column', doc: make(W4, [['r1c1', 'r1c2', 'r1c3', 'r1c4'], [{ t: 'head', span: 2 }, 'r2c3', 'r2c4'], ['r3c1', 'r3c2', 'r3c3', 'r3c4']]), word: `$t.Cell(1,1).Select(); $word.Selection.Cells.Delete(3)`, astra: dc(1) },
];

// Rows beside a vertical merge. Word: Selection.InsertRowsBelow and Selection.Rows.Delete() (Rows.Item(n) is refused by Word on a table with a vertical merge).
const V4 = [['r1c1', 'r1c2', 'r1c3'], ['r2c1', { t: 'v', v: 'restart' }, 'r2c3'], ['r3c1', { t: '', v: 'continue' }, 'r3c3'], ['r4c1', 'r4c2', 'r4c3']];
const V5 = [['r1c1', 'r1c2', 'r1c3'], ['r2c1', { t: 'v', v: 'restart' }, 'r2c3'], ['r3c1', { t: '', v: 'continue' }, 'r3c3'], ['r4c1', { t: '', v: 'continue' }, 'r4c3'], ['r5c1', 'r5c2', 'r5c3']];
const ARow = (afterIndex) => [{ action: 'table', operation: 'addRow', target: 'table:1', afterIndex }];
const DRow = (index) => [{ action: 'table', operation: 'deleteRow', target: 'table:1', index }];
export const rowCases = [
  { name: 'r01-add-below-merge-top', doc: make(W3, V4), word: `$t.Cell(2,1).Select(); $word.Selection.InsertRowsBelow(1)`, astra: ARow(2) },
  { name: 'r02-add-below-merge-bottom', doc: make(W3, V4), word: `$t.Cell(3,1).Select(); $word.Selection.InsertRowsBelow(1)`, astra: ARow(3) },
  { name: 'r03-add-above-merge', doc: make(W3, V4), word: `$t.Cell(1,1).Select(); $word.Selection.InsertRowsBelow(1)`, astra: ARow(1) },
  { name: 'r04-add-after-end', doc: make(W3, V4), word: `$t.Cell(4,1).Select(); $word.Selection.InsertRowsBelow(1)`, astra: ARow(4) },
  { name: 'r05-add-inside-three-row-merge', doc: make(W3, V5), word: `$t.Cell(3,1).Select(); $word.Selection.InsertRowsBelow(1)`, astra: ARow(3) },
  { name: 'r06-delete-merge-start', doc: make(W3, V5), word: `$t.Cell(2,1).Select(); $word.Selection.Rows.Delete()`, astra: DRow(2) },
  { name: 'r07-delete-merge-middle', doc: make(W3, V5), word: `$t.Cell(3,1).Select(); $word.Selection.Rows.Delete()`, astra: DRow(3) },
  { name: 'r08-delete-merge-end', doc: make(W3, V5), word: `$t.Cell(4,1).Select(); $word.Selection.Rows.Delete()`, astra: DRow(4) },
  { name: 'r09-delete-leaves-lone', doc: make(W3, V4), word: `$t.Cell(3,1).Select(); $word.Selection.Rows.Delete()`, astra: DRow(3) },
  { name: 'r10-delete-start-of-pair', doc: make(W3, V4), word: `$t.Cell(2,1).Select(); $word.Selection.Rows.Delete()`, astra: DRow(2) },
  { name: 'r11-delete-plain', doc: make(W3, V4), word: `$t.Cell(1,1).Select(); $word.Selection.Rows.Delete()`, astra: DRow(1) },
];
