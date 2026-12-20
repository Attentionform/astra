import { describe, it, expect } from 'vitest';
import AdmZip from 'adm-zip';
import { Chart2DManipulator, DocxParser, executeChart } from '@attentionform/astra-engine';
import { useReproducibleOutput } from '../helpers/reproducible';

useReproducibleOutput();

/** A chart insert writes only what the caller gave: no invented categories, numbers or title. */

const DATA = { categories: ['North', 'South'], series: [{ name: 'Revenue', values: [10, 12] }] };

async function insert(opts: Record<string, unknown>) {
  const parser = DocxParser.createNewDocument('blank');
  const ast = await parser.getAST();
  executeChart({ action: 'chart', operation: 'insert', id: 'c1', ...opts } as never, ast, parser);
  const buf = parser.rezip();
  const part = new AdmZip(buf).getEntry('word/charts/chart1.xml');
  return { buf, ast, xml: part?.getData().toString('utf8') ?? '' };
}

describe('chart insert without data', () => {
  for (const chartType of ['column', 'bar3D']) {
    it.each([
      ['nothing', {}],
      ['categories only', { categories: DATA.categories }],
      ['series only', { series: DATA.series }],
      ['an empty series list', { categories: DATA.categories, series: [] }],
      ['an empty category list', { categories: [], series: DATA.series }],
      ['fewer values than categories', { categories: ['a', 'b', 'c'], series: DATA.series }],
      ['more values than categories', { categories: ['a'], series: DATA.series }],
    ])(`refuses ${chartType} with %s and writes nothing`, async (_name, opts) => {
      const parser = DocxParser.createNewDocument('blank');
      const ast = await parser.getAST();
      const before = parser.readDocumentXml();
      expect(() => executeChart({ action: 'chart', operation: 'insert', chartType, ...opts } as never, ast, parser)).toThrow(
        expect.objectContaining({ code: 'E_VALIDATION', remedy: expect.stringContaining('categories') }),
      );
      expect(parser.readDocumentXml()).toBe(before);
    });
  }

  it.each(['column', 'bar3D', 'pie'])('writes no title on a %s chart when none is given', async (chartType) => {
    const { xml, buf } = await insert({ chartType, ...DATA });
    expect(xml).toContain('<c:v>North</c:v>');
    expect(xml).not.toContain('<c:title>');
    expect(xml).not.toContain('Analysis');
    const reopened = await new DocxParser(buf).getAST();
    expect(JSON.stringify(reopened.sections[0].nodes.map((n) => n.metadata))).not.toContain('Analysis');
  });

  it('takes an empty title as no title', async () => {
    const { xml } = await insert({ chartType: 'column', title: '', ...DATA });
    expect(xml).not.toContain('<c:title>');
  });

  it('keeps a title that was given', async () => {
    const { xml } = await insert({ chartType: 'column', title: 'Revenue by region', ...DATA });
    expect(xml).toContain('<a:t>Revenue by region</a:t>');
  });

  it('refuses at the chart manipulator too, before anything is added to the package', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    const parts = () => [...parser.capturePackageSnapshot().entries()].map(([name, bytes]) => `${name}:${bytes.toString('base64')}`);
    const before = parts();
    expect(() => new Chart2DManipulator(ast, parser).insert2DChart({ chartType: 'column' })).toThrow(/categories/);
    expect(parts()).toEqual(before);
  });

  it('refuses an update whose new values and labels do not pair up, and takes a title-only one', async () => {
    const parser = DocxParser.createNewDocument('blank');
    const ast = await parser.getAST();
    executeChart({ action: 'chart', operation: 'insert', id: 'c1', chartType: 'column', ...DATA } as never, ast, parser);
    const update = (opts: Record<string, unknown>) => () => executeChart({ action: 'chart', operation: 'update', target: 'c1', ...opts } as never, ast, parser);
    expect(update({ categories: ['a', 'b', 'c', 'd'], series: [{ name: 'S', values: [1, 2] }] })).toThrow(/categories/);
    expect(update({ title: 'Renamed' })).not.toThrow();
  });

  it('writes no title element for a blank title', async () => {
    const { xml } = await insert({ chartType: 'column', title: '   ', ...DATA });
    expect(xml).not.toContain('<c:title>');
  });
});
