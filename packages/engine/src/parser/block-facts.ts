/**
 * What an agent reads about a body block: its text and what it holds. The reader takes it from here when a file is opened, and the engine
 * again after an edit, so a block reads the same before and after the file is saved.
 */
import type { Node, NodeMetadata } from '../ast';
import { ownParagraphStyleId } from '../heading-style';
import { formulaLatex, textWithMath } from '../ooxml/math-text';
import { readTableGrid, tableRows } from '../ooxml/table-grid';
import { hasWords, isInFallback, visibleText } from '../ooxml/paragraph-text';
import { detectPersistedCallout } from './callout';
import { nodeHasTrackedChanges } from './dom-utils';

const inDisplayMath = (math: Element): boolean => {
  for (let el = math.parentNode as Element | null; el?.tagName; el = el.parentNode as Element | null) if (el.tagName === 'm:oMathPara') return true;
  return false;
};

/**
 * The text of a block. Inline math reads as `\(latex\)` between the words around it; a paragraph that is only math reads as its LaTeX;
 * a chart or a picture alone has no words of its own.
 */
function blockTextOf(element: Element): string {
  if (element.tagName === 'w:tbl') {
    const callout = detectPersistedCallout(element);
    if (callout) return callout.text;
  }
  const text = visibleText(element);
  const math = Array.from(element.getElementsByTagName('m:oMath')).filter((m) => !isInFallback(m as Element));
  if (math.length === 0) return text;
  if (!hasWords(text)) return element.tagName === 'w:p' ? formulaLatex(element) : text;
  return math.some((m) => !inDisplayMath(m as Element)) ? textWithMath(element) : text;
}

type BlockFacts = Pick<NodeMetadata, 'text' | 'namedStyle' | 'hasCitation' | 'hasComment' | 'hasBookmark' | 'hasTrackedChanges' | 'hasEquation' | 'hasField' | 'hasImage' | 'hasHyperlink' | 'tableDimensions'>;

const isChart = (xml: string): boolean => xml.includes('c:chart') || xml.includes('http://schemas.openxmlformats.org/drawingml/2006/chart');

/**
 * What a block is. `chart` is what the block was: whether a chart is 2D or 3D is said by its chart part, which the reader looks at and an
 * edit of the block does not change.
 */
export function blockType(element: Element, xml: string, chart?: Node['type']): Node['type'] {
  if (element.tagName !== 'w:p') return 'table';
  if (isChart(xml)) return chart === 'chart3d' ? 'chart3d' : 'chart';
  // The words without the math: math text must neither turn a formula into a paragraph nor hide a picture.
  const words = hasWords(visibleText(element));
  if (element.getElementsByTagName('m:oMathPara').length > 0 || (element.getElementsByTagName('m:oMath').length > 0 && !words)) return 'equation';
  if (!words && element.getElementsByTagName('w:drawing').length > 0 && element.getElementsByTagName('a:blip').length > 0) return 'image';
  return 'paragraph';
}

/** `xml` is `element` serialized; the caller has it for the checksum. */
export function blockFacts(element: Element, xml: string): BlockFacts {
  // A chart is drawn in a w:drawing too, but it is no picture.
  const chart = isChart(xml);
  return {
    ...(element.tagName === 'w:tbl' ? { tableDimensions: { rows: tableRows(element).length, cols: readTableGrid(element).columns } } : {}),
    text: blockTextOf(element),
    // The paragraph's own style only: a table, or a paragraph that holds a textbox, has none of its own to report.
    namedStyle: ownParagraphStyleId(element),
    hasCitation: xml.includes('w:fldSimple') && xml.includes('CITE'),
    hasComment: xml.includes('w:commentReference'),
    hasBookmark: xml.includes('w:bookmarkStart'),
    hasTrackedChanges: nodeHasTrackedChanges(element),
    hasEquation: xml.includes('m:oMath'),
    // The paragraph that only closes a field holds its end mark and no instruction.
    hasField: xml.includes('w:instrText') || xml.includes('w:fldSimple') || xml.includes('w:fldChar'),
    hasImage: xml.includes('w:drawing') && (!chart || xml.includes('a:blip')),
    hasHyperlink: xml.includes('w:hyperlink'),
  };
}
