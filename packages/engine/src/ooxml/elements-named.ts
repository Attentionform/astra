// One change to a document is followed by many searches of its whole body (fields, bookmarks, note marks, ids), and
// getElementsByTagName walks the tree for each. Here one walk lists every element under a root by its tag name, and the
// lists serve until the tree changes: xmldom raises `_inc` of the document on every change of a child or attribute, and
// its own live lists are renewed by the same number.

interface Lists {
  all: Element[];
  byTag: Map<string, Element[]>;
}

/** What is known of a root: the state of the tree when it was last asked about, and its lists once it was asked twice. */
const kept = new WeakMap<Node, { inc: number; lists?: Lists }>();

function listUnder(root: Node): Lists {
  const all: Element[] = [];
  const byTag = new Map<string, Element[]>();
  let node: Node | null = root.firstChild;
  while (node) {
    if (node.nodeType === 1) {
      const element = node as Element;
      all.push(element);
      const same = byTag.get(element.tagName);
      if (same) same.push(element);
      else byTag.set(element.tagName, [element]);
    }
    if (node.firstChild) {
      node = node.firstChild;
      continue;
    }
    while (node && node !== root && !node.nextSibling) node = node.parentNode;
    if (!node || node === root) break;
    node = node.nextSibling;
  }
  return { all, byTag };
}

/**
 * The descendants of `root` with this tag name (or all of them, for `*`), in document order: what `getElementsByTagName`
 * answers, as an array of its own that later changes do not alter. The first question about a state of the tree is
 * answered by the library; a second one lists the tree once, so that a caller who changes it between two questions pays
 * nothing for lists it would not use.
 */
export function elementsNamed(root: Document | Element, tag: string): Element[] {
  const doc = (root.nodeType === 9 ? root : root.ownerDocument) as unknown as { _inc?: number; ownerDocument?: { _inc?: number } };
  // A tree from another library has no such number, and is searched each time.
  if (typeof doc?._inc !== 'number') return Array.from(root.getElementsByTagName(tag));
  // A copy of a document counts changes to its own children on the document it was copied from (its `ownerDocument`,
  // which for any other document is itself). Both numbers only grow, so their sum changes with either.
  const inc = doc._inc + (doc.ownerDocument?._inc ?? 0);
  const known = kept.get(root);
  if (!known || known.inc !== inc) {
    kept.set(root, { inc });
    return Array.from(root.getElementsByTagName(tag));
  }
  const lists = (known.lists ??= listUnder(root));
  return (tag === '*' ? lists.all : (lists.byTag.get(tag) ?? [])).slice();
}
