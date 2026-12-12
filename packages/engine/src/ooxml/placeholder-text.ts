/**
 * Placeholder text and what happens when it is filled. A built-in template writes a placeholder as a run in the `Placeholder` character
 * style; Word writes the text of a content control without a value in `PlaceholderText` and marks the control `w:showingPlcHdr`. Text that an
 * edit puts in place of a placeholder is ordinary text: it does not take either style, and the control no longer says that it shows a
 * placeholder, as when a person types into it in Word.
 */
import { createWordElement } from './ns';
import { visibleText } from './paragraph-text';

/** Character styles that mark placeholder text. */
export const PLACEHOLDER_STYLES: ReadonlySet<string> = new Set(['Placeholder', 'PlaceholderText']);

function childElement(parent: Element, tag: string): Element | null {
  for (let child = parent.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && (child as Element).tagName === tag) return child as Element;
  }
  return null;
}

/** True when the run properties name a placeholder character style. */
export function hasPlaceholderStyle(properties: Element | null | undefined): boolean {
  const style = properties ? childElement(properties, 'w:rStyle') : null;
  return style !== null && PLACEHOLDER_STYLES.has(style.getAttribute('w:val') ?? '');
}

/** Removes a placeholder character style from run properties. Other formatting stays. */
export function dropPlaceholderStyle(properties: Element): void {
  const style = childElement(properties, 'w:rStyle');
  if (style && PLACEHOLDER_STYLES.has(style.getAttribute('w:val') ?? '')) properties.removeChild(style);
}

/** True when the content control shows its placeholder text instead of a value. */
export function showsPlaceholder(sdt: Element): boolean {
  const props = childElement(sdt, 'w:sdtPr');
  return props !== null && childElement(props, 'w:showingPlcHdr') !== null;
}

/** Kinds of content control whose text is not free text: a value from a list, a date, a box, a picture, a gallery part, or a group. */
const CLOSED_CONTROL_KINDS = new Set([
  'w:dropDownList', 'w:comboBox', 'w:date', 'w14:checkbox', 'w:picture', 'w:docPartObj', 'w:docPartList', 'w:citation', 'w:bibliography',
  'w:equation', 'w:group', 'w15:repeatingSection', 'w15:repeatingSectionItem', 'w:dataBinding', 'w15:dataBinding',
]);
/** What a run in a plain text control may hold for its text to be edited: text, and marks that keep their place. */
const PLAIN_RUN_PARTS = new Set(['w:rPr', 'w:t', 'w:tab', 'w:br', 'w:cr', 'w:noBreakHyphen', 'w:softHyphen', 'w:lastRenderedPageBreak']);

/**
 * True when an inline content control holds free text that an edit may change: a plain or rich text control, not locked against editing,
 * not bound to custom XML, whose content is runs of text only. Any other control is left whole.
 */
export function isEditableTextControl(sdt: Element): boolean {
  const props = childElement(sdt, 'w:sdtPr');
  const content = childElement(sdt, 'w:sdtContent');
  if (!content) return false;
  if (props) {
    for (let child = props.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      if (CLOSED_CONTROL_KINDS.has(el.tagName)) return false;
      if (el.tagName === 'w:lock' && /contentLocked/i.test(el.getAttribute('w:val') ?? '')) return false;
    }
  }
  let runs = 0;
  for (let child = content.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    if (el.tagName === 'w:proofErr' || el.tagName === 'w:bookmarkStart' || el.tagName === 'w:bookmarkEnd') continue;
    if (el.tagName !== 'w:r') return false;
    for (let part = el.firstChild; part; part = part.nextSibling) {
      if (part.nodeType === 1 && !PLAIN_RUN_PARTS.has((part as Element).tagName)) return false;
    }
    runs += 1;
  }
  return runs > 0;
}

/** The content controls that show a placeholder and that an edit of the paragraph can change: the ones in it, and one that holds it. */
export function placeholderControlsOf(paragraph: Element): { control: Element; text: string }[] {
  const out: { control: Element; text: string }[] = [];
  for (let node = paragraph.parentNode; node && node.nodeType === 1; node = node.parentNode) {
    if ((node as Element).tagName === 'w:sdt' && showsPlaceholder(node as Element)) {
      out.push({ control: node as Element, text: visibleText(node as Element) });
      break;
    }
  }
  for (const sdt of Array.from(paragraph.getElementsByTagName('w:sdt'))) {
    if (showsPlaceholder(sdt)) out.push({ control: sdt, text: visibleText(sdt) });
  }
  return out;
}

/**
 * After an edit: a control whose text changed has a value now. It no longer shows a placeholder, and its runs lose the placeholder style.
 * A control whose text did not change is left as it was.
 */
export function settleFilledControls(before: readonly { control: Element; text: string }[]): void {
  for (const { control, text } of before) {
    if (!control.parentNode || visibleText(control) === text) continue;
    const props = childElement(control, 'w:sdtPr');
    const flag = props ? childElement(props, 'w:showingPlcHdr') : null;
    if (props && flag) props.removeChild(flag);
    for (const runProps of Array.from(control.getElementsByTagName('w:rPr'))) {
      if ((runProps.parentNode as Element | null)?.tagName === 'w:r') dropPlaceholderStyle(runProps);
    }
  }
}

/**
 * Why a content control around the paragraph must not change: it is locked against editing, or bound to custom XML (Word puts the bound
 * value back when it opens the file, so an edit would be lost). Null when no such control holds the paragraph.
 */
export function closedBlockControl(paragraph: Element): string | null {
  for (let node = paragraph.parentNode; node && node.nodeType === 1; node = node.parentNode) {
    const el = node as Element;
    if (el.tagName === 'w:body' || el.tagName === 'w:hdr' || el.tagName === 'w:ftr') break;
    if (el.tagName !== 'w:sdt') continue;
    const props = childElement(el, 'w:sdtPr');
    if (!props) continue;
    for (let child = props.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1) continue;
      const prop = child as Element;
      if (prop.tagName === 'w:lock' && /contentLocked/i.test(prop.getAttribute('w:val') ?? '')) return 'the paragraph is in a content control that is locked against editing';
      if (prop.tagName === 'w:dataBinding' || prop.tagName === 'w15:dataBinding') return 'the paragraph is in a content control bound to custom XML, so Word would put the bound value back when it opens the file';
    }
  }
  return null;
}

/** Adds the `Placeholder` character style to a styles part that lacks it, so that text marked with it reads as one. */
export function ensurePlaceholderStyle(stylesDom: Document | null): void {
  const root = stylesDom?.getElementsByTagName('w:styles')[0];
  if (!stylesDom || !root) return;
  for (const style of Array.from(stylesDom.getElementsByTagName('w:style'))) if (style.getAttribute('w:styleId') === 'Placeholder') return;
  const make = (tag: string, val?: string, children: Element[] = []): Element => {
    const element = createWordElement(stylesDom, tag);
    if (val !== undefined) element.setAttribute('w:val', val);
    for (const child of children) element.appendChild(child);
    return element;
  };
  const style = make('w:style', undefined, [make('w:name', 'Placeholder'), make('w:qFormat'), make('w:rPr', undefined, [make('w:i'), make('w:color', '6B7280')])]);
  style.setAttribute('w:type', 'character');
  style.setAttribute('w:styleId', 'Placeholder');
  root.appendChild(style);
}
