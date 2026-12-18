/**
 * Stage E4 — LaTeX subset → OMML converter (ECMA-376 §22.1 Office Math).
 *
 * Tokenizer (commands, grouping braces/brackets, super/subscripts, alignment
 * tabs, row breaks, literals) + recursive DOM builder with a BOUND depth
 * (OMML_MAX_DEPTH = 6 — anything deeper fails loudly, never silently).
 *
 * Structural coverage:
 *  - m:f (m:num / m:den)                    \frac
 *  - m:rad (m:radPr/m:degHide + m:deg + m:e) \sqrt, \sqrt[n]{}
 *  - m:sSup / m:sSub / m:sSubSup             ^ / _
 *  - m:nary (m:chr + m:limLoc + sub/sup/e)   \sum \prod \int
 *  - m:d (m:begChr/m:endChr + m:e)           \left..\right, |..|
 *  - m:m (m:mr rows of m:e cells)            matrix-family \begin{...} envs
 *    — bare m:m per ECMA-376 §22.1, NOT delimiter-wrapped (pmatrix-style
 *    delimiters are not preserved; documented, not silent: the env name is
 *    part of the converted structure only as rows/cells).
 *  - m:func (m:fName + m:e)                   a function name and what it is of
 *  - m:r runs, m:rPr/m:lit roman runs for named functions and for a bar or a bracket that stands alone.
 *
 * Children are emitted in ECMA schema order in every branch
 * (f: num,den · rad: radPr,deg,e · sSubSup: e,sub,sup · nary: naryPr,sub,sup,e
 *  with naryPr: chr,limLoc · d: dPr,e with dPr: begChr,endChr · m: mr+
 *  with mr: e+). Anything unrecognized fails loudly via E_VALIDATION naming
 *  the construct + raw position + remedy — never silently dropped.
 *
 * Supersedes the E1 mini-converter (operations/equation.ts): strict superset
 * of its constructs (every E1-mapped macro maps identically here) plus
 * matrix environments, a larger symbol table, \det, and depth 4 → 6.
 */

import { createMathElement } from './ns';

/** Structural nesting deeper than this fails loudly. Word sets no limit of its own; this one only bounds the recursion. */
export const OMML_MAX_DEPTH = 32;

const REMEDY =
  'simplify the expression, split it into smaller equations, or insert pre-built OMML instead of LaTeX.';

export function ommlFail(construct: string, pos: number, detail: string): never {
  const err = new Error(
    `E_VALIDATION: equation converter cannot handle ${construct} at position ${pos} (${detail}). Remedy: ${REMEDY}`
  );
  (err as unknown as Record<string, unknown>).code = 'E_VALIDATION';
  (err as unknown as Record<string, unknown>).retryable = false;
  throw err;
}

// ── Symbol table (strict superset of E1's) ──────────────────────────────────
// E1 codepoints preserved byte-identically (epsilon U+03F5, theta U+03B8, …).

const SYMBOLS: Record<string, string> = {
  // E1 set (unchanged):
  nabla: '∇', cdot: '⋅', pm: '±', mp: '∓', times: '×', div: '÷',
  le: '≤', ge: '≥', neq: '≠', approx: '≈', equiv: '≡', infty: '∞',
  partial: '∂', in: '∈', subset: '⊂',
  alpha: 'α', beta: 'β', gamma: 'γ', pi: 'π', mu: 'μ',
  epsilon: 'ϵ', theta: 'θ', sigma: 'σ', omega: 'ω',
  to: '→', rightarrow: '→',
  // E4: full lowercase Greek:
  delta: 'δ', zeta: 'ζ', eta: 'η', iota: 'ι', kappa: 'κ',
  lambda: 'λ', nu: 'ν', xi: 'ξ', omicron: 'ο', rho: 'ρ',
  tau: 'τ', upsilon: 'υ', phi: 'φ', chi: 'χ', psi: 'ψ',
  varepsilon: 'ε', vartheta: 'ϑ', varpi: 'ϖ', varrho: 'ϱ',
  varsigma: 'ς', varphi: 'ϕ', ell: 'ℓ',
  // E4: uppercase Greek:
  Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Xi: 'Ξ',
  Pi: 'Π', Sigma: 'Σ', Upsilon: 'Υ', Phi: 'Φ', Psi: 'Ψ', Omega: 'Ω',
  // E4: arrows:
  leftarrow: '←', Leftarrow: '⇐', Rightarrow: '⇒',
  leftrightarrow: '↔', Leftrightarrow: '⇔',
  uparrow: '↑', downarrow: '↓', Uparrow: '⇑', Downarrow: '⇓',
  longleftarrow: '⟵', longrightarrow: '⟶', mapsto: '↦',
  // E4: relations:
  leq: '≤', geq: '≥', ll: '≪', gg: '≫', sim: '∼', simeq: '≃',
  cong: '≅', propto: '∝', perp: '⊥', mid: '∣', parallel: '∥',
  asymp: '≍', doteq: '≐',
  // E4: sets & logic:
  forall: '∀', exists: '∃', ni: '∋', notin: '∉',
  subseteq: '⊆', supset: '⊃', supseteq: '⊇',
  cup: '∪', cap: '∩', setminus: '∖', emptyset: '∅',
  neg: '¬', lnot: '¬', wedge: '∧', land: '∧', vee: '∨', lor: '∨',
  oplus: '⊕', ominus: '⊖', otimes: '⊗', oslash: '⊘',
  circ: '∘', bullet: '∙', ast: '∗',
  // E4: misc:
  deg: '°', prime: '′', ldots: '…', dots: '…', cdots: '⋯', vdots: '⋮', ddots: '⋱',
  aleph: 'ℵ', hbar: 'ℏ',
  // Delimiters that \left and \right take too:
  langle: '⟨', rangle: '⟩', lfloor: '⌊', rfloor: '⌋', lceil: '⌈', rceil: '⌉',
  // Further relations and signs:
  ne: '≠', implies: '⟹', iff: '⟺', gets: '←', triangleq: '≜', coloneqq: '≔', lesssim: '≲', gtrsim: '≳', leqslant: '⩽', geqslant: '⩾',
  odot: '⊙', star: '⋆', dagger: '†', ddagger: '‡', top: '⊤', checkmark: '✓', angle: '∠', triangle: '△', square: '□', blacksquare: '■',
};

// Named functions render as roman ("literal") runs per ECMA-376 §22.1.
const FUNCS = new Set([
  'sin', 'cos', 'tan', 'lim', 'ln', 'log', 'det',
  'max', 'min', 'sup', 'inf', 'exp', 'arg', 'gcd', 'lg',
  'cot', 'sec', 'csc', 'sinh', 'cosh', 'tanh',
  'arcsin', 'arccos', 'arctan', 'limsup', 'liminf', 'dim', 'ker',
]);
// Formatting wrappers are stripped to their (recursively converted) content.
/** Accent commands -> combining character for m:accPr/m:chr (ECMA-376 §22.1.2.1). */
const ACCENTS: Record<string, string> = {
  dot: '\u0307',
  ddot: '\u0308',
  hat: '\u0302',
  bar: '\u0304',
  vec: '\u20D7',
  tilde: '\u0303',
  widehat: '\u0302',
  widetilde: '\u0303',
};
/** `m:sty` of the wrappers that change the face; `\mathit` is what math already is. */
const STYLE_OF: Record<string, string> = { mathrm: 'p', mathbf: 'b', boldsymbol: 'bi', bm: 'bi', mathsf: 'p', mathtt: 'p', mathit: '' };
/** `m:scr` of the wrappers that change the alphabet. */
const SCRIPT_OF: Record<string, string> = { mathsf: 'sans-serif', mathtt: 'monospace', texttt: 'monospace' };

/** A Unicode math alphabet: the code points of its A, a and 0, and the letters that Unicode had elsewhere already. */
interface Alphabet { upper: number; lower: number; digit?: number; other: Record<string, string> }
const SCRIPT: Alphabet = { upper: 0x1d49c, lower: 0x1d4b6, other: { B: 'ℬ', E: 'ℰ', F: 'ℱ', H: 'ℋ', I: 'ℐ', L: 'ℒ', M: 'ℳ', R: 'ℛ', e: 'ℯ', g: 'ℊ', o: 'ℴ' } };
const ALPHABETS: Record<string, Alphabet> = {
  mathbb: { upper: 0x1d538, lower: 0x1d552, digit: 0x1d7d8, other: { C: 'ℂ', H: 'ℍ', N: 'ℕ', P: 'ℙ', Q: 'ℚ', R: 'ℝ', Z: 'ℤ' } },
  mathcal: SCRIPT,
  mathscr: SCRIPT,
  mathfrak: { upper: 0x1d504, lower: 0x1d51e, other: { C: 'ℭ', H: 'ℌ', I: 'ℑ', R: 'ℜ', Z: 'ℨ' } },
};
function alphabetLetter(c: string, alphabet: Alphabet): string {
  if (alphabet.other[c]) return alphabet.other[c];
  if (c >= 'A' && c <= 'Z') return String.fromCodePoint(alphabet.upper + c.charCodeAt(0) - 65);
  if (c >= 'a' && c <= 'z') return String.fromCodePoint(alphabet.lower + c.charCodeAt(0) - 97);
  if (c >= '0' && c <= '9' && alphabet.digit !== undefined) return String.fromCodePoint(alphabet.digit + c.charCodeAt(0) - 48);
  return c;
}
/** For each letter of an alphabet, the command and the plain letter. */
const ALPHABET_OF: Map<string, [string, string]> = (() => {
  const out = new Map<string, [string, string]>();
  for (const name of ['mathbb', 'mathcal', 'mathfrak']) {
    for (const c of 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789') {
      const letter = alphabetLetter(c, ALPHABETS[name]);
      if (letter !== c && !out.has(letter)) out.set(letter, [name, c]);
    }
  }
  return out;
})();
// N-ary operators: sum-like take undOvr limits, integrals take subSup.
const NARY: Record<string, { chr: string; limLoc: string }> = {
  sum: { chr: '∑', limLoc: 'undOvr' },
  prod: { chr: '∏', limLoc: 'undOvr' },
  int: { chr: '∫', limLoc: 'subSup' },
};
// Matrix environments → m:m, inside m:d with the delimiters of the environment when it has them.
const MATRIX_ENVS: Record<string, [string, string] | null> = {
  matrix: null, smallmatrix: null, array: null,
  pmatrix: ['(', ')'], bmatrix: ['[', ']'], Bmatrix: ['{', '}'], vmatrix: ['|', '|'], Vmatrix: ['‖', '‖'], cases: ['{', ''],
};
/** Lines under each other (m:eqArr); `&` marks where they line up. */
const LINE_ENVS = new Set(['aligned', 'align', 'align*', 'split', 'gathered', 'gather', 'gather*']);
/** Commands that only size or place what follows, which OMML does by itself. */
const IGNORED = new Set(['displaystyle', 'textstyle', 'limits', 'nolimits', 'big', 'Big', 'bigg', 'Bigg', 'bigl', 'bigr', 'Bigl', 'Bigr', 'biggl', 'biggr', 'Biggl', 'Biggr', 'nonumber', 'notag']);

// ── Tokenizer ───────────────────────────────────────────────────────────────

type Tok =
  | { t: 'lit'; text: string; pos: number; gap: boolean }
  | { t: 'cmd'; name: string; pos: number }
  | { t: 'lbrace'; pos: number }
  | { t: 'rbrace'; pos: number }
  | { t: 'lbracket'; pos: number; gap: boolean }
  | { t: 'rbracket'; pos: number }
  | { t: 'sup'; pos: number }
  | { t: 'sub'; pos: number }
  | { t: 'amp'; pos: number }
  | { t: 'bar'; pos: number; chr: '|' | '‖' }
  | { t: 'begin'; env: string; colspec: string | null; pos: number }
  | { t: 'end'; env: string | null; pos: number }
  | { t: 'textlit'; text: string; pos: number; roman?: boolean; sty?: string; scr?: string };

function isAlpha(c: string): boolean {
  return /^[a-zA-Z]$/.test(c);
}

/** Raw `{env}` read at i (s[i] === '{'). Returns [inner, after] or null. */
function readBraceRaw(s: string, i: number): [string, number] | null {
  if (s[i] !== '{') return null;
  const close = s.indexOf('}', i);
  if (close < 0) return null;
  return [s.slice(i + 1, close), close + 1];
}

function tokenize(s: string): Tok[] {
  const toks: Tok[] = [];
  let i = 0;
  const n = s.length;
  // gap: whitespace was skipped since the previous token. Content runs merge
  // across whitespace (math-mode skipping), but operand WORDS do not (E1:
  // `a^2 + b` takes `2`, not `2+b`, as the superscript) — lit/lbracket carry
  // the flag so parseOperand can reproduce the boundary.
  let gap = false;
  const markGap = (): boolean => {
    const g = gap;
    gap = false;
    return g;
  };
  while (i < n) {
    const c = s[i];
    if (/\s/.test(c)) { i++; gap = true; continue; }
    if (c === '{') { toks.push({ t: 'lbrace', pos: i }); gap = false; i++; continue; }
    if (c === '}') { toks.push({ t: 'rbrace', pos: i }); gap = false; i++; continue; }
    if (c === '[') { toks.push({ t: 'lbracket', pos: i, gap: markGap() }); i++; continue; }
    if (c === ']') { toks.push({ t: 'rbracket', pos: i }); gap = false; i++; continue; }
    if (c === '^') { toks.push({ t: 'sup', pos: i }); gap = false; i++; continue; }
    if (c === '_') { toks.push({ t: 'sub', pos: i }); gap = false; i++; continue; }
    if (c === '&') { toks.push({ t: 'amp', pos: i }); gap = false; i++; continue; }
    if (c === '|') { toks.push({ t: 'bar', chr: '|', pos: i }); gap = false; i++; continue; }
    if (c === '\\') {
      const bs = i;
      i++;
      if (i >= n) ommlFail('trailing backslash', bs, `a lone '\\' at the end is not convertible`);
      let name: string;
      if (isAlpha(s[i])) {
        const m = /^[a-zA-Z]+/.exec(s.slice(i));
        name = (m as RegExpExecArray)[0];
        i += name.length;
      } else {
        name = s[i];
        i++;
      }
      if (name === 'vert' || name === 'lvert' || name === 'rvert') { toks.push({ t: 'bar', chr: '|', pos: bs }); gap = false; continue; }
      if (name === '|' || name === 'Vert' || name === 'lVert' || name === 'rVert') { toks.push({ t: 'bar', chr: '‖', pos: bs }); gap = false; continue; }
      if (name === 'begin' || name === 'end') {
        let j = i;
        while (j < n && /\s/.test(s[j])) j++;
        const raw = readBraceRaw(s, j);
        if (!raw) {
          // Malformed: no {env} — parser fails naming the bare command (E1-identical).
          toks.push({ t: 'cmd', name, pos: bs });
          continue;
        }
        const [env, after] = raw;
        i = after;
        if (name === 'end') {
          toks.push({ t: 'end', env, pos: bs });
          continue;
        }
        let colspec: string | null = null;
        if (env === 'array') {
          let k = i;
          while (k < n && /\s/.test(s[k])) k++;
          const crav = readBraceRaw(s, k);
          if (!crav) {
            ommlFail(`'\\begin{array}'`, bs, 'expected {columns} specifier (e.g. {cc})');
          }
          colspec = crav[0];
          if (!/^[lcr\s]+$/.test(colspec)) {
            ommlFail(
              `'\\begin{array}'`, bs,
              `invalid column specifier {${colspec}} (only l, c, r are supported; vertical rules | are not supported)`
            );
          }
          i = crav[1];
        }
        toks.push({ t: 'begin', env, colspec, pos: bs });
        continue;
      }
      if (name === 'text' || name === 'mbox' || name === 'operatorname' || name === 'textrm' || name === 'textbf' || name === 'textit' || name === 'texttt') {
        if (name === 'operatorname' && s[i] === '*') i++;
        // Space-preserving raw group (E1-identical semantics + messages).
        let j = i;
        while (j < n && /\s/.test(s[j])) j++;
        if (s[j] !== '{') {
          toks.push({ t: 'cmd', name, pos: bs });
          continue; // parser fails `'\\text'` + `expected {argument}` at the next token.
        }
        j++; // consume '{'
        let out = '';
        let inner = 0;
        while (j < n) {
          const d = s[j];
          if (d === '{') { inner++; j++; continue; }
          if (d === '}') {
            if (inner === 0) break;
            inner--;
            j++;
            continue;
          }
          out += d;
          j++;
        }
        if (j >= n) ommlFail(`'\\${name}'`, bs, `missing closing '}'`);
        i = j + 1; // consume '}'
        if (out === '') ommlFail(`'empty \\${name}{}'`, bs, 'text groups must contain literal content');
        if (name === 'operatorname' && !/^[A-Za-z]+$/.test(out)) {
          ommlFail(`'\\operatorname'`, bs, 'only letters are supported inside \\operatorname{...}');
        }
        toks.push({ t: 'textlit', text: out, pos: bs, roman: name === 'operatorname', sty: name === 'textbf' ? 'b' : name === 'textit' ? 'i' : undefined, scr: SCRIPT_OF[name] });
        continue;
      }
      toks.push({ t: 'cmd', name, pos: bs });
      continue;
    }
    // Literal run: everything not otherwise handled, minus whitespace.
    // (All brackets/commands are tokenized above, so a run is always non-empty.)
    let text = '';
    const start = i;
    while (i < n && !/[{}[\]\\^_&|\s]/.test(s[i])) {
      text += s[i++];
    }
    toks.push({ t: 'lit', text, pos: start, gap: markGap() });
  }
  return toks;
}

// ── Recursive DOM builder ───────────────────────────────────────────────────

interface Ctx {
  s: string;
  toks: Tok[];
  i: number;
}

interface Stop {
  brace: boolean;
  right: boolean;
  bar: '|' | '‖' | null;
  bracket: boolean;
  cell: boolean; // matrix cell: stop at & | \\ | \end
}

type StopReason = 'end' | 'brace' | 'right' | 'bar' | 'bracket' | 'amp' | 'row' | 'endenv';

const NO_STOP: Stop = {
  brace: false, right: false, bar: null, bracket: false, cell: false,
};

function nest(depth: number, pos: number): number {
  const next = depth + 1;
  if (next > OMML_MAX_DEPTH) {
    ommlFail('deeply nested expression', pos, `nesting exceeds ${OMML_MAX_DEPTH} levels`);
  }
  return next;
}

function peek(ctx: Ctx): Tok | null {
  return ctx.i < ctx.toks.length ? ctx.toks[ctx.i] : null;
}

function runNode(doc: Document, text: string): Element {
  const r = createMathElement(doc, 'm:r');
  const t = createMathElement(doc, 'm:t');
  t.appendChild(doc.createTextNode(text));
  r.appendChild(t);
  return r;
}

function litRun(doc: Document, text: string): Element {
  const r = createMathElement(doc, 'm:r');
  const rPr = createMathElement(doc, 'm:rPr');
  rPr.appendChild(createMathElement(doc, 'm:lit'));
  r.appendChild(rPr);
  const t = createMathElement(doc, 'm:t');
  t.appendChild(doc.createTextNode(text));
  r.appendChild(t);
  return r;
}

/** The name of a function (`sin`, `\\operatorname{softmax}`): upright, as LaTeX sets it. `m:lit` alone leaves it italic. */
function functionName(doc: Document, name: string): Element {
  const run = styled(doc, [litRun(doc, name)], 'p')[0];
  functionNames.add(run);
  return run;
}

/** The runs that name a function: what follows one is its argument. */
const functionNames = new WeakSet<Element>();

/**
 * Appends what a command or an atom gave. A function name becomes Word's function object (`m:func`), which sets the space between name and
 * argument as LaTeX does. A braced argument is taken here; any other is taken once the rest of the line is read (bindFunctionArguments).
 */
function appendAtom(doc: Document, ctx: Ctx, base: Element[], depth: number, parent: Element | DocumentFragment): void {
  if (base.length !== 1 || !functionNames.has(base[0])) {
    appendSuffixed(doc, ctx, base, depth, parent);
    return;
  }
  const name = parseSuffixes(doc, ctx, base, depth);
  const argument = peek(ctx)?.t === 'lbrace' ? parseSuffixes(doc, ctx, parseGroup(doc, ctx, depth), depth) : [];
  parent.appendChild(mathEl(doc, 'm:func', [mathEl(doc, 'm:fName', name), mathEl(doc, 'm:e', argument)]));
}

/** What can stand as the argument of a function: a built-up part of a formula. */
const ARGUMENTS = new Set(['m:func', 'm:f', 'm:rad', 'm:d', 'm:sSup', 'm:sSub', 'm:sSubSup', 'm:sPre', 'm:acc', 'm:bar', 'm:m', 'm:eqArr', 'm:groupChr', 'm:box', 'm:borderBox', 'm:limLow', 'm:limUpp']);
const WORD = /^[\p{L}\p{N}][\p{L}\p{N}\p{M}']*(?:\.\p{N}+)*/u;

const runText = (el: Element): string => el.getElementsByTagName('m:t')[0]?.textContent ?? '';

/** Cuts a run after `at` characters; the first part is returned, the rest stays where the run stood. */
function cutRun(run: Element, at: number): Element {
  const text = runText(run);
  if (at >= text.length) return run;
  const first = run.cloneNode(true) as Element;
  first.getElementsByTagName('m:t')[0].textContent = text.slice(0, at);
  run.getElementsByTagName('m:t')[0].textContent = text.slice(at);
  run.parentNode?.insertBefore(first, run);
  return first;
}

/** The siblings that are the argument of the function object `func`, taken out of the line; none when an operator or nothing follows. */
function argumentAfter(func: Element): Element[] {
  const first = func.nextSibling as Element | null;
  if (!first) return [];
  if (first.tagName !== 'm:r') return ARGUMENTS.has(first.tagName) ? [first] : [];
  const text = runText(first);
  if (/^[([]/.test(text)) {
    // Up to the bracket that closes the first one, which may stand runs further on.
    const taken: Element[] = [];
    let depth = 0;
    for (let node: Element | null = first; node; node = node.nextSibling as Element | null) {
      if (node.tagName !== 'm:r') { taken.push(node); continue; }
      const own = runText(node);
      for (let i = 0; i < own.length; i++) {
        if (own[i] === '(' || own[i] === '[') depth++;
        else if ((own[i] === ')' || own[i] === ']') && --depth === 0) return [...taken, cutRun(node, i + 1)];
      }
      taken.push(node);
    }
    return [];
  }
  const word = WORD.exec(text)?.[0];
  if (word === undefined) return [];
  // A run with a face of its own, as `\\mathbf{a+b}` gives, is one argument.
  const faced = first.getElementsByTagName('m:sty').length > 0 || first.getElementsByTagName('m:scr').length > 0;
  if (word.length < text.length && !faced) return [cutRun(first, word.length)];
  // A number and the letter with a script after it, as in `\sin 2x^2`, are one argument.
  const next = first.nextSibling as Element | null;
  const scripted = next && /^m:sS(up|ub|ubSup)$/.test(next.tagName) && WORD.test(next.getElementsByTagName('m:t')[0]?.textContent ?? '');
  return scripted && /\p{N}$/u.test(word) ? [first, next as Element] : [first];
}

function bindFunctionArguments(root: Element): void {
  // Inner and later functions first, so that `\log\log n` nests.
  for (const func of Array.from(root.getElementsByTagName('m:func')).reverse()) {
    const [name, argument] = Array.from(func.childNodes) as Element[];
    if (argument.firstChild) continue;
    const taken = argumentAfter(func as unknown as Element);
    for (const node of taken) argument.appendChild(node);
    if (taken.length > 0) continue;
    // Nothing to be the function of: the name stands as it is.
    while (name.firstChild) func.parentNode?.insertBefore(name.firstChild, func);
    func.parentNode?.removeChild(func);
  }
}

function textlitRun(doc: Document, text: string): Element {
  const r = createMathElement(doc, 'm:r');
  const t = createMathElement(doc, 'm:t');
  t.setAttribute('xml:space', 'preserve');
  t.appendChild(doc.createTextNode(text));
  r.appendChild(t);
  return r;
}

function wrapSubSup(doc: Document, base: Element[], sub: Element[] | null, sup: Element[] | null): Element {
  const tag = sub && sup ? 'm:sSubSup' : sub ? 'm:sSub' : 'm:sSup';
  const el = createMathElement(doc, tag);
  const e = createMathElement(doc, 'm:e');
  for (const nd of base) e.appendChild(nd);
  el.appendChild(e);
  if (sub) {
    const s = createMathElement(doc, 'm:sub');
    for (const nd of sub) s.appendChild(nd);
    el.appendChild(s);
  }
  if (sup) {
    const s = createMathElement(doc, 'm:sup');
    for (const nd of sup) s.appendChild(nd);
    el.appendChild(s);
  }
  return el;
}

function fragKids(frag: DocumentFragment): Element[] {
  return Array.from(frag.childNodes) as Element[];
}

function tokLabel(t: Tok): string {
  switch (t.t) {
    case 'lit': return `'${t.text}'`;
    case 'cmd': return `'\\${t.name}'`;
    case 'lbrace': return `'{'`;
    case 'rbrace': return `'}'`;
    case 'lbracket': return `'['`;
    case 'rbracket': return `']'`;
    case 'sup': return `'^'`;
    case 'sub': return `'_'`;
    case 'amp': return `'&'`;
    case 'bar': return `'${t.chr}'`;
    case 'begin': return `'\\begin{${t.env}}'`;
    case 'end': return t.env === null ? `'\\end'` : `'\\end{${t.env}}'`;
    case 'textlit': return 'text';
  }
}

function eofPos(ctx: Ctx): number {
  return ctx.s.length;
}

function nextPos(ctx: Ctx): number {
  const t = peek(ctx);
  return t ? t.pos : eofPos(ctx);
}

function parseContent(
  doc: Document, ctx: Ctx, parent: Element | DocumentFragment, depth: number, stop: Stop
): StopReason {
  let buf = '';
  const flush = (): void => {
    if (buf !== '') {
      parent.appendChild(runNode(doc, buf));
      buf = '';
    }
  };
  for (;;) {
    const tok = peek(ctx);
    if (!tok) { flush(); return 'end'; }
    switch (tok.t) {
      case 'rbrace':
        if (stop.brace) { flush(); return 'brace'; }
        ommlFail(`unbalanced brace '}'`, tok.pos, `unexpected '}' with no matching '{'`);
        break;
      case 'rbracket':
        // ']' closes a root degree; anywhere else it is a character, as '[' is.
        if (stop.bracket) { flush(); return 'bracket'; }
        buf += ']';
        ctx.i++;
        continue;
      case 'bar':
        if (stop.bar === tok.chr) { flush(); return 'bar'; }
        // A bar with no partner ('p(x|y)', '{a|b}', 'f|_{0}') is a character.
        if (!barHasPartner(ctx, ctx.i)) { buf += tok.chr; ctx.i++; continue; }
        flush();
        ctx.i++;
        appendSuffixed(doc, ctx, [parseBar(doc, ctx, depth)], depth, parent);
        continue;
      case 'cmd':
        if (tok.name === 'right' && stop.right) { flush(); return 'right'; }
        if (tok.name === '\\' && stop.cell) { flush(); return 'row'; }
        flush();
        ctx.i++;
        appendAtom(doc, ctx, parseCommand(doc, ctx, depth, tok), depth, parent);
        continue;
      case 'begin':
      case 'lbrace':
      case 'textlit': {
        flush();
        const base = parseBase(doc, ctx, depth);
        appendAtom(doc, ctx, base, depth, parent);
        continue;
      }
      case 'end':
        if (stop.cell) { flush(); return 'endenv'; }
        ctx.i++;
        ommlFail(
          `unsupported '\\end{${tok.env ?? ''}}' environment`, tok.pos,
          'matrices, cell alignment and multi-line environments are not supported outside a matching \\begin'
        );
        break;
      case 'amp':
        if (stop.cell) { flush(); return 'amp'; }
        ommlFail('alignment tab (&)', tok.pos, 'matrices and cell alignment (&, \\\\, \\begin{...}) are not supported here');
        break;
      case 'sup':
      case 'sub': {
        // Plain-text base (e.g. the `b` in `b^2`): wrap the buffered run.
        const mark = tok.t === 'sup' ? '^' : '_';
        if (buf === '') {
          ommlFail(`stray '${mark}'`, tok.pos, `'${mark}' must follow a base expression (e.g. x${mark}{2})`);
        }
        const base = takeScriptBase(doc, parent, buf);
        buf = '';
        appendSuffixed(doc, ctx, base, depth, parent);
        continue;
      }
      case 'lbracket':
        // E1: '[' is literal text in content position.
        buf += '[';
        ctx.i++;
        continue;
      case 'lit':
        buf += tok.text;
        ctx.i++;
        continue;
    }
  }
}

/** Walks back over `text` with `depth` brackets still to open: where the last of them opens, or how many are left. */
function findOpener(text: string, depth: number): { at: number; depth: number } {
  for (let i = text.length - 1; i >= 0; i--) {
    if (text[i] === ')' || text[i] === ']') depth++;
    else if ((text[i] === '(' || text[i] === '[') && --depth === 0) return { at: i, depth: 0 };
  }
  return { at: -1, depth };
}

/**
 * Where what a `^` or `_` stands on begins, in a run of plain characters: what Word takes when it builds an equation from typed text.
 * A bracketed group, a number and a function name are whole; otherwise it is the last character. -1 when the group opens before the run.
 */
function scriptBaseStart(text: string): number {
  // A factorial sign and primes stay with what they follow.
  const head = text.replace(/[!'′″‴]+$/, '');
  if (head === '') return 0;
  if (/[)\]]$/.test(head)) return findOpener(head, 0).at;
  const word = /[A-Za-z]+$/.exec(head)?.[0];
  const whole = /\d+(?:[.,]\d+)*$/.exec(head)?.[0] ?? (word && FUNCS.has(word) ? word : /\P{M}\p{M}*$/u.exec(head)?.[0] ?? head);
  return head.length - whole.length;
}

/** The base of the script that follows the buffered characters `buf`. What stands before the base goes to `parent`. */
function takeScriptBase(doc: Document, parent: Element | DocumentFragment, buf: string): Element[] {
  let at = scriptBaseStart(buf);
  if (at < 0) {
    // The bracket opened in an earlier run, as in `(\alpha + 1)^2`: the group is the base as a whole.
    let { depth } = findOpener(buf, 0);
    const before = Array.from(parent.childNodes) as Element[];
    for (let i = before.length - 1; i >= 0; i--) {
      if (before[i].tagName !== 'm:r') continue;
      const text = before[i].textContent ?? '';
      const found = findOpener(text, depth);
      depth = found.depth;
      if (found.at < 0) continue;
      const group = before.slice(i + 1);
      for (const node of group) parent.removeChild(node);
      if (found.at === 0) parent.removeChild(before[i]);
      else (before[i].getElementsByTagName('m:t')[0] as Element).textContent = text.slice(0, found.at);
      group.unshift(found.at === 0 ? before[i] : runNode(doc, text.slice(found.at)));
      return [...group, runNode(doc, buf)];
    }
    // No opening bracket at all: the closing one stands alone.
    at = buf.length - 1;
  }
  if (at > 0) parent.appendChild(runNode(doc, buf.slice(0, at)));
  return [runNode(doc, buf.slice(at))];
}

function appendSuffixed(
  doc: Document, ctx: Ctx, base: Element[], depth: number, parent: Element | DocumentFragment
): void {
  for (const nd of parseSuffixes(doc, ctx, base, depth)) parent.appendChild(nd);
}

/** One atom: {group} | \command | |bar| | \begin-env | textlit. Never consumes ^/_/&/}/stops. */
function parseBase(doc: Document, ctx: Ctx, depth: number): Element[] {
  const tok = peek(ctx);
  if (!tok) return ommlFail('dangling argument', eofPos(ctx), 'expected an argument but reached the end of the expression');
  switch (tok.t) {
    case 'lbrace':
      return parseGroup(doc, ctx, depth);
    case 'bar':
      ctx.i++;
      return [barHasPartner(ctx, ctx.i - 1) ? parseBar(doc, ctx, depth) : runNode(doc, tok.chr)];
    case 'cmd': {
      const cmd = tok;
      ctx.i++;
      return parseCommand(doc, ctx, depth, cmd);
    }
    case 'begin': {
      const b = tok;
      ctx.i++;
      return [parseBeginEnv(doc, ctx, depth, b)];
    }
    case 'textlit':
      ctx.i++;
      return [tok.roman ? functionName(doc, tok.text) : styled(doc, [textlitRun(doc, tok.text)], tok.sty, tok.scr)[0]];
    default:
      return ommlFail(`unexpected ${tokLabel(tok)}`, tok.pos, 'internal converter error');
  }
}

function parseGroup(doc: Document, ctx: Ctx, depth: number): Element[] {
  const open = peek(ctx) as { pos: number };
  ctx.i++; // consume '{'
  const nested = nest(depth, open.pos);
  const frag = doc.createDocumentFragment();
  const r = parseContent(doc, ctx, frag, nested, { ...NO_STOP, brace: true });
  if (r !== 'brace') ommlFail(`unbalanced brace '{'`, open.pos, `missing closing '}'`);
  ctx.i++; // consume '}'
  const kids = fragKids(frag);
  if (kids.length === 0) ommlFail('empty group {}', open.pos, 'groups must contain convertible content');
  return kids;
}

/** '{...}' argument required by structural commands. */
function parseBraceArg(doc: Document, ctx: Ctx, depth: number, cmd: string, what: string): Element[] {
  const tok = peek(ctx);
  if (!tok || tok.t !== 'lbrace') ommlFail(`'${cmd}'`, nextPos(ctx), `expected ${what}`);
  return parseGroup(doc, ctx, depth);
}

/**
 * Length of the plain-text operand that ^ or _ takes from the start of a literal token.
 * Rule: an optional sign, then either one balanced (...) group, or a whole number (with one
 * decimal part), or a single letter, else a single character. So `2+b` gives `2`,
 * `10+y` gives `10`, `1)W` gives `1`, `n,m` gives `n`, `ij` gives `i`, `2y` gives `2`,
 * `ax` gives `a`, `-1` gives `-1`, `(n)+1` gives `(n)`. A number keeps its whole digit
 * run (and one decimal part) because `x^10` is overwhelmingly meant as ten; this is the
 * only intended difference from strict TeX.
 */
function operandPrefixLength(text: string): number {
  let i = 0;
  if (text[i] === '+' || text[i] === '-') i++;
  if (text[i] === '(') {
    let depth = 0;
    for (let j = i; j < text.length; j++) {
      if (text[j] === '(') depth++;
      else if (text[j] === ')') {
        depth--;
        if (depth === 0) return j + 1;
      }
    }
    return i + 1;
  }
  // TeX takes one token: a single letter, or (as a practical reading of x^10) a whole number.
  const m = /^(?:[0-9]+(?:\.[0-9]+)?|[A-Za-z])/.exec(text.slice(i));
  if (m) return i + m[0].length;
  return i > 0 ? i : String.fromCodePoint(text.codePointAt(0) as number).length;
}

/**
 * One operand: a base atom or a plain-text word. Suffixes are taken only when
 * takeSuffixes (the n-ary integrand); limit/argument position takes exactly
 * one operand (TeX-consistent: `x^2^3` stays a loud duplicate).
 */
/** Whether the next token starts something that a function can be of: a letter, a number, a bracket or a built-up part. */
function opensArgument(tok: Tok | null): boolean {
  if (!tok) return false;
  if (tok.t === 'lit') return /^[\p{L}\p{N}(]/u.test(tok.text);
  if (tok.t === 'cmd') {
    return ['frac', 'dfrac', 'tfrac', 'sqrt', 'binom', 'left'].includes(tok.name) || FUNCS.has(tok.name)
      || Object.prototype.hasOwnProperty.call(STYLE_OF, tok.name) || Object.prototype.hasOwnProperty.call(ACCENTS, tok.name)
      || /^\p{L}$/u.test(SYMBOLS[tok.name] ?? '');
  }
  return tok.t === 'lbracket' || tok.t === 'textlit' || tok.t === 'begin';
}

function parseOperand(doc: Document, ctx: Ctx, depth: number, takeSuffixes: boolean): Element[] {
  const tok = peek(ctx);
  if (!tok) {
    ommlFail('dangling argument', eofPos(ctx), 'expected an argument but reached the end of the expression');
  }
  const t = tok as Tok;
  if (t.t === 'lbrace' || t.t === 'cmd' || t.t === 'bar' || t.t === 'begin' || t.t === 'textlit') {
    const base = parseBase(doc, ctx, depth);
    if (!takeSuffixes) return base;
    if (base.length !== 1 || !functionNames.has(base[0])) return parseSuffixes(doc, ctx, base, depth);
    // A function as the operand of a sum or integral, as in `\\sum_i \\log p_i`: what it is a function of belongs to the operand too.
    const frag = doc.createDocumentFragment();
    appendAtom(doc, ctx, base, depth, frag);
    const func = frag.lastChild as Element;
    if (func.tagName === 'm:func' && !func.getElementsByTagName('m:e')[0].firstChild && opensArgument(peek(ctx))) {
      for (const node of parseOperand(doc, ctx, nest(depth, t.pos), true)) frag.appendChild(node);
    }
    return Array.from(frag.childNodes) as Element[];
  }
  if (
    t.t === 'rbrace' || t.t === 'rbracket' || t.t === 'sup' || t.t === 'sub' ||
    t.t === 'amp' || t.t === 'end'
  ) {
    return ommlFail(`unexpected ${tokLabel(t)}`, t.pos, 'expected an argument here');
  }
  if (!takeSuffixes) {
    // ^ and _ operands (and limit arguments) take only the operand prefix of the first
    // literal token; the rest of the token goes back for the caller to read as content.
    const first = peek(ctx);
    if (first && first.t === 'lit') {
      const cut = operandPrefixLength(first.text);
      if (cut < first.text.length) {
        toksReplaceHead(ctx, { t: 'lit', text: first.text.slice(cut), pos: first.pos + cut, gap: false });
        return [runNode(doc, first.text.slice(0, cut))];
      }
    }
  }
  // Plain-text word (E1: maximal whitespace-free run; '[' allowed inside,
  // ']' and whitespace end it). The first token's gap is irrelevant; later
  // tokens with gap=true belonged to a separate source run — stop there.
  let w = '';
  let started = false;
  let open = 0;
  for (;;) {
    const u = peek(ctx);
    if (!u) break;
    if (u.t === 'lit') {
      if (started && u.gap) break;
      w += u.text;
      ctx.i++;
      started = true;
    } else if (u.t === 'lbracket') {
      if (started && u.gap) break;
      w += '[';
      ctx.i++;
      started = true;
      open++;
    } else if (u.t === 'rbracket' && open > 0) {
      w += ']';
      ctx.i++;
      open--;
    } else break;
  }
  const next = peek(ctx);
  if (!takeSuffixes || (next?.t !== 'sup' && next?.t !== 'sub')) return [runNode(doc, w)];
  const at = Math.max(scriptBaseStart(w), 0);
  return [...(at > 0 ? [runNode(doc, w.slice(0, at))] : []), ...parseSuffixes(doc, ctx, [runNode(doc, w.slice(at))], depth)];
}

/** Attaches trailing ^/_ limits: wraps in m:sSup/m:sSub/m:sSubSup. */
function parseSuffixes(doc: Document, ctx: Ctx, base: Element[], depth: number): Element[] {
  let sub: Element[] | null = null;
  let sup: Element[] | null = null;
  for (;;) {
    const tok = peek(ctx);
    if (!tok || (tok.t !== 'sup' && tok.t !== 'sub')) break;
    const isSub = tok.t === 'sub';
    if (base.length === 0) ommlFail(`stray '${isSub ? '_' : '^'}'`, tok.pos, `'${isSub ? '_' : '^'}' must follow a base expression`);
    if (base.length === 1 && (base[0] as Element).tagName === 'm:nary') {
      ommlFail(`duplicate ${isSub ? 'subscript' : 'superscript'} limit`, tok.pos, 'n-ary operators take at most one lower and one upper limit');
    }
    if (isSub && sub) ommlFail('duplicate subscript', tok.pos, 'a base takes at most one subscript (use groups for the rest)');
    if (!isSub && sup) ommlFail('duplicate superscript', tok.pos, 'a base takes at most one superscript (use groups for the rest)');
    ctx.i++;
    const arg = parseOperand(doc, ctx, nest(depth, tok.pos), false);
    const brace = base.length === 1 && (base[0] as Element).tagName === 'm:groupChr' ? (base[0] as Element).getElementsByTagName('m:pos')[0]?.getAttribute('m:val') : undefined;
    if (!sub && !sup && brace === (isSub ? 'bot' : 'top')) {
      base = [mathEl(doc, isSub ? 'm:limLow' : 'm:limUpp', [mathEl(doc, 'm:e', base as Element[]), mathEl(doc, 'm:lim', arg)])];
      continue;
    }
    if (isSub) sub = arg; else sup = arg;
  }
  if (!sub && !sup) return base;
  return [wrapSubSup(doc, base, sub, sup)];
}

/**
 * Whether the bar at `at` opens a `|..|` delimiter: another bar follows in the same group, and what stands between them has its
 * brackets in balance. Otherwise the bar is a character, as in `p(x|y)`, `\{a|b\}` or `f(x)|_{0}`.
 */
function barHasPartner(ctx: Ctx, at: number): boolean {
  const chr = (ctx.toks[at] as { chr?: string }).chr;
  let nested = 0;
  let open = 0;
  for (let i = at + 1; i < ctx.toks.length; i++) {
    const t = ctx.toks[i] as Tok;
    if (t.t === 'lbrace' || t.t === 'begin') nested++;
    else if (t.t === 'rbrace' || t.t === 'end') { if (nested-- === 0) return false; }
    else if (t.t === 'cmd' && (t.name === 'left' || t.name === 'right')) {
      if (t.name === 'left') nested++;
      else if (nested-- === 0) return false;
      i++; // the delimiter after \left or \right may itself be a bar
    } else if (nested > 0) continue;
    else if (t.t === 'bar' && t.chr === chr) return open === 0 && i > at + 1;
    else if (t.t === 'amp' || (t.t === 'cmd' && t.name === '\\')) return false;
    else if (t.t === 'lbracket') open++;
    else if (t.t === 'rbracket') open--;
    else if (t.t === 'cmd' && t.name === '{') open++;
    else if (t.t === 'cmd' && t.name === '}') open--;
    else if (t.t === 'lit') {
      for (const c of t.text) {
        if (c === '(') open++;
        else if (c === ')') open--;
        if (open < 0) return false;
      }
    }
    if (open < 0) return false;
  }
  return false;
}

function parseBar(doc: Document, ctx: Ctx, depth: number): Element {
  const opening = ctx.toks[ctx.i - 1] as { pos: number; chr: '|' | '‖' };
  const nested = nest(depth, opening.pos);
  const frag = doc.createDocumentFragment();
  const r = parseContent(doc, ctx, frag, nested, { ...NO_STOP, bar: opening.chr });
  if (r !== 'bar') ommlFail(`unmatched '${opening.chr}' delimiter`, opening.pos, `missing closing '${opening.chr}'`);
  ctx.i++; // consume the closing bar
  const kids = fragKids(frag);
  if (kids.length === 0) ommlFail(`empty '${opening.chr}..${opening.chr}' delimiter`, opening.pos, 'delimited content must be convertible');
  return delimited(doc, opening.chr, opening.chr, kids);
}

/** `m:d`: its characters are always written, since a missing one means a parenthesis; an empty one shows nothing. */
function delimited(doc: Document, open: string, close: string, kids: Element[]): Element {
  const pr = mathEl(doc, 'm:dPr', [mathVal(doc, 'm:begChr', open), mathVal(doc, 'm:endChr', close)]);
  return mathEl(doc, 'm:d', [pr, mathEl(doc, 'm:e', kids)]);
}

function mathEl(doc: Document, tag: string, kids: Element[] = []): Element {
  const el = createMathElement(doc, tag);
  for (const kid of kids) el.appendChild(kid);
  return el;
}

function mathVal(doc: Document, tag: string, val: string): Element {
  const el = createMathElement(doc, tag);
  el.setAttribute('m:val', val);
  return el;
}

/** Gives every run of the nodes a face (`m:sty`, `m:scr`), unless a wrapper further in has given it one. */
function styled(doc: Document, nodes: Element[], sty?: string, scr?: string): Element[] {
  if (!sty && !scr) return nodes;
  for (const node of nodes) {
    const runs = node.tagName === 'm:r' ? [node] : Array.from(node.getElementsByTagName('m:r'));
    for (const run of runs) {
      let rPr = run.firstChild as Element | null;
      if (!rPr || rPr.tagName !== 'm:rPr') rPr = run.insertBefore(createMathElement(doc, 'm:rPr'), run.firstChild) as Element;
      if (rPr.getElementsByTagName('m:sty').length > 0 || rPr.getElementsByTagName('m:scr').length > 0) continue;
      if (scr) rPr.appendChild(mathVal(doc, 'm:scr', scr));
      if (sty) rPr.appendChild(mathVal(doc, 'm:sty', sty));
    }
  }
  return nodes;
}

/** The argument of a letter command: a group, or without braces the next single character (`\\mathbb R`) or command. */
function letterArg(doc: Document, ctx: Ctx, depth: number, cmd: string): Element[] {
  const tok = peek(ctx);
  if (tok && tok.t === 'lit') {
    const first = String.fromCodePoint(tok.text.codePointAt(0) as number);
    if (first === tok.text) ctx.i++;
    else toksReplaceHead(ctx, { t: 'lit', text: tok.text.slice(first.length), pos: tok.pos + first.length, gap: false });
    return [runNode(doc, first)];
  }
  if (tok && tok.t === 'cmd') { ctx.i++; return parseCommand(doc, ctx, depth, tok); }
  return parseBraceArg(doc, ctx, depth, cmd, '{argument}');
}

const LEFT_DELIMS = '()[]{}|.‖⟨⟩⌊⌋⌈⌉';
const DELIMITER_COMMANDS = new Set(['langle', 'rangle', 'lfloor', 'rfloor', 'lceil', 'rceil']);

function parseLeft(doc: Document, ctx: Ctx, depth: number, bs: number): Element {
  const takeDelim = (which: 'left' | 'right'): string => {
    const tok = peek(ctx);
    if (!tok) ommlFail(`'\\${which}'`, eofPos(ctx), 'expected a delimiter ( ( [ { | . )');
    const t = tok as Tok;
    if (t.t === 'lbrace') { ctx.i++; return '{'; }
    if (t.t === 'rbrace') { ctx.i++; return '}'; }
    if (t.t === 'lbracket') { ctx.i++; return '['; }
    if (t.t === 'rbracket') { ctx.i++; return ']'; }
    if (t.t === 'bar') { ctx.i++; return t.chr; }
    // Escaped braces \{ \} tokenize as cmd tokens named '{' '}'.
    if (t.t === 'cmd' && (t.name === '{' || t.name === '}')) {
      ctx.i++;
      return t.name;
    }
    if (t.t === 'cmd' && (t.name === 'lbrace' || t.name === 'rbrace')) { ctx.i++; return t.name === 'lbrace' ? '{' : '}'; }
    if (t.t === 'cmd' && DELIMITER_COMMANDS.has(t.name)) { ctx.i++; return SYMBOLS[t.name]; }
    if (t.t === 'lit' && t.text.length > 0 && LEFT_DELIMS.includes(t.text[0])) {
      const d = t.text[0];
      if (t.text.length === 1) ctx.i++;
      else toksReplaceHead(ctx, { t: 'lit', text: t.text.slice(1), pos: t.pos + 1, gap: false });
      return d;
    }
    return ommlFail(
      `'\\${which}'`, t.pos,
      which === 'left' ? 'expected a delimiter ( ( [ { | . )' : 'expected a delimiter ( ) ] } | . )'
    );
  };
  const d0 = takeDelim('left');
  const nested = nest(depth, bs);
  const frag = doc.createDocumentFragment();
  const r = parseContent(doc, ctx, frag, nested, { ...NO_STOP, right: true });
  if (r !== 'right') ommlFail(`'\\left'`, bs, `missing '\\right'`);
  ctx.i++; // consume '\right'
  const d1 = takeDelim('right');
  const kids = fragKids(frag);
  if (kids.length === 0) ommlFail(`'\\left..\\right'`, bs, 'delimited content must be convertible');
  return delimited(doc, d0 === '.' ? '' : d0, d1 === '.' ? '' : d1, kids);
}

/** Replace the head token (used to split one delimiter char off a literal run). */
function toksReplaceHead(ctx: Ctx, tok: Tok): void {
  ctx.toks[ctx.i] = tok;
}

function parseNary(doc: Document, ctx: Ctx, depth: number, name: string): Element[] {
  const info = NARY[name];
  let sub: Element[] | null = null;
  let sup: Element[] | null = null;
  for (;;) {
    const tok = peek(ctx);
    if (tok && tok.t === 'sub' && !sub) { ctx.i++; sub = parseOperand(doc, ctx, nest(depth, tok.pos), false); }
    else if (tok && tok.t === 'sup' && !sup) { ctx.i++; sup = parseOperand(doc, ctx, nest(depth, tok.pos), false); }
    else if (tok && tok.t === 'cmd' && (tok.name === 'limits' || tok.name === 'nolimits')) ctx.i++;
    else break;
  }
  const chrRun = [runNode(doc, info.chr)];
  // The integrand is the next operand; absent at end-of-input, '}' / ']' /
  // a closing '\right' (which belongs to an enclosing \left, not to us).
  const ahead = peek(ctx);
  const noE = !ahead || ahead.t === 'rbrace' || ahead.t === 'rbracket' ||
    (ahead.t === 'cmd' && ahead.name === 'right');
  const eNodes = noE ? null : parseOperand(doc, ctx, nest(depth, (ahead as Tok).pos), true);
  if (sub && sup && eNodes) {
    // Schema-valid n-ary requires naryPr + sub + sup + e, in order.
    const nary = createMathElement(doc, 'm:nary');
    const pr = createMathElement(doc, 'm:naryPr');
    const chr = createMathElement(doc, 'm:chr');
    chr.setAttribute('m:val', info.chr);
    const lim = createMathElement(doc, 'm:limLoc');
    lim.setAttribute('m:val', info.limLoc);
    pr.appendChild(chr);
    pr.appendChild(lim);
    nary.appendChild(pr);
    const subEl = createMathElement(doc, 'm:sub');
    for (const nd of sub) subEl.appendChild(nd);
    nary.appendChild(subEl);
    const supEl = createMathElement(doc, 'm:sup');
    for (const nd of sup) supEl.appendChild(nd);
    nary.appendChild(supEl);
    const eEl = createMathElement(doc, 'm:e');
    for (const nd of eNodes) eEl.appendChild(nd);
    nary.appendChild(eEl);
    return [nary];
  }
  // Fewer than (both limits + integrand): stay schema-valid by emitting the
  // operator as a plain run with sSub/sSup wrappers; a present integrand
  // follows as ordinary siblings.
  const out = sub || sup ? [wrapSubSup(doc, chrRun, sub, sup)] : chrRun;
  if (eNodes) out.push(...eNodes);
  return out;
}

function parseBeginEnv(
  doc: Document, ctx: Ctx, depth: number,
  b: { env: string; colspec: string | null; pos: number }
): Element {
  const matrix = Object.prototype.hasOwnProperty.call(MATRIX_ENVS, b.env);
  if (!matrix && !LINE_ENVS.has(b.env)) {
    ommlFail(`'\\begin{${b.env}}' environment`, b.pos, 'it is not one of the matrix, cases or aligned environments');
  }
  const rows = parseRows(doc, ctx, nest(depth, b.pos), b.env, b.pos);
  if (!matrix) {
    // One `m:e` to a line, with a run `&` where the lines are to line up.
    return mathEl(doc, 'm:eqArr', rows.map((cells) => mathEl(doc, 'm:e', cells.flatMap((cell, at) => (at === 0 ? cell : [runNode(doc, '&'), ...cell])))));
  }
  if (rows.some((cells) => cells.some((cell) => cell.length === 0))) {
    ommlFail('empty matrix cell', b.pos, `every cell in '\\begin{${b.env}}' must contain convertible content (use 0 or \\cdot, never leave a cell empty)`);
  }
  const m = mathEl(doc, 'm:m');
  const columns = Math.max(...rows.map((cells) => cells.length));
  const aligns = b.env === 'cases' ? 'l'.repeat(columns) : (b.colspec ?? '').replace(/[^lcr]/g, '');
  if (aligns !== '') m.appendChild(columnProperties(doc, aligns));
  for (const cells of rows) m.appendChild(mathEl(doc, 'm:mr', cells.map((cell) => mathEl(doc, 'm:e', cell))));
  const delimiters = MATRIX_ENVS[b.env];
  return delimiters ? delimited(doc, delimiters[0], delimiters[1], [m]) : m;
}

const COLUMN_JC: Record<string, string> = { l: 'left', c: 'center', r: 'right' };

/** `m:mPr` with the alignment of the columns, one `m:mc` for each run of columns that align alike. */
function columnProperties(doc: Document, aligns: string): Element {
  const groups = aligns.match(/(.)\1*/g) ?? [];
  return mathEl(doc, 'm:mPr', [mathEl(doc, 'm:mcs', groups.map((group) =>
    mathEl(doc, 'm:mc', [mathEl(doc, 'm:mcPr', [mathVal(doc, 'm:count', String(group.length)), mathVal(doc, 'm:mcJc', COLUMN_JC[group[0]])])])))]);
}

/** The rows and cells of an environment, up to and with its `\end`. */
function parseRows(doc: Document, ctx: Ctx, depth: number, env: string, bs: number): Element[][][] {
  const rows: Element[][][] = [];
  let cells: Element[][] = [];
  for (;;) {
    const frag = doc.createDocumentFragment();
    const r = parseContent(doc, ctx, frag, depth, { ...NO_STOP, cell: true });
    const kids = fragKids(frag);
    if (r === 'end') ommlFail(`'\\begin{${env}}'`, bs, `missing '\\end{${env}}'`);
    cells.push(kids);
    if (r === 'amp') { ctx.i++; continue; }
    if (r === 'row') { ctx.i++; rows.push(cells); cells = []; continue; }
    // r === 'endenv'
    const endTok = peek(ctx);
    ctx.i++; // consume '\end{...}'
    if (!endTok || endTok.t !== 'end' || endTok.env !== env) {
      ommlFail(
        `mismatched '\\end{${endTok && endTok.t === 'end' ? (endTok.env ?? '') : ''}}'`, nextPos(ctx),
        `expected '\\end{${env}}' to close '\\begin{${env}}'`
      );
    }
    // A `\\` in front of `\end` ends the last line; it does not start another.
    if (cells.length > 1 || cells[0].length > 0 || rows.length === 0) rows.push(cells);
    break;
  }
  if (rows.every((row) => row.every((cell) => cell.length === 0))) {
    ommlFail(`'\\begin{${env}}'`, bs, 'an environment must contain at least one row');
  }
  return rows;
}

function parseCommand(
  doc: Document, ctx: Ctx, depth: number, tok: { name: string; pos: number }
): Element[] {
  const bs = tok.pos;
  const name = tok.name;

  if (name === 'frac' || name === 'dfrac' || name === 'tfrac' || name === 'cfrac') {
    const num = parseBraceArg(doc, ctx, depth, '\\frac', '{numerator}{denominator}');
    const den = parseBraceArg(doc, ctx, depth, '\\frac', '{numerator}{denominator}');
    const f = createMathElement(doc, 'm:f');
    const numEl = createMathElement(doc, 'm:num');
    for (const nd of num) numEl.appendChild(nd);
    const denEl = createMathElement(doc, 'm:den');
    for (const nd of den) denEl.appendChild(nd);
    f.appendChild(numEl);
    f.appendChild(denEl);
    return [f];
  }
  if (name === 'sqrt') {
    let deg: Element[] | null = null;
    const ahead = peek(ctx);
    if (ahead && ahead.t === 'lbracket') {
      ctx.i++; // consume '['
      const nested = nest(depth, bs);
      const frag = doc.createDocumentFragment();
      const r = parseContent(doc, ctx, frag, nested, { ...NO_STOP, bracket: true });
      if (r !== 'bracket') ommlFail(`'\\sqrt'`, bs, `missing ']' for the optional root degree`);
      ctx.i++; // consume ']'
      deg = fragKids(frag);
      if (deg.length === 0) ommlFail(`'\\sqrt'`, bs, 'empty root degree [...] is not convertible');
    }
    const arg = parseBraceArg(doc, ctx, depth, '\\sqrt', '{radicand}');
    const rad = createMathElement(doc, 'm:rad');
    const pr = createMathElement(doc, 'm:radPr');
    const hide = createMathElement(doc, 'm:degHide');
    hide.setAttribute('m:val', deg ? '0' : '1');
    pr.appendChild(hide);
    rad.appendChild(pr);
    const degEl = createMathElement(doc, 'm:deg');
    if (deg) for (const nd of deg) degEl.appendChild(nd);
    rad.appendChild(degEl);
    const eEl = createMathElement(doc, 'm:e');
    for (const nd of arg) eEl.appendChild(nd);
    rad.appendChild(eEl);
    return [rad];
  }
  if (name === 'sum' || name === 'prod' || name === 'int') {
    return parseNary(doc, ctx, depth, name);
  }
  if (name === 'left') return [parseLeft(doc, ctx, depth, bs)];
  if (name === 'right') {
    ommlFail(`'\\right' without matching '\\left'`, bs, `'\\right' must close a '\\left' delimiter`);
  }
  if (name === 'begin' || name === 'end') {
    // Tokenizer fallback for a bare \begin / \end with no {env} (E1-identical).
    ommlFail(`unsupported '\\${name}' environment`, bs, 'matrices, cell alignment and multi-line environments are not supported');
  }
  if (name === 'hline' || name === 'cr') {
    ommlFail(`unsupported '\\${name}'`, bs, 'table rules and row breaks (matrices, alignment) are not supported');
  }
  if (name === 'binom' || name === 'dbinom' || name === 'tbinom') {
    const num = parseBraceArg(doc, ctx, depth, `\\${name}`, '{n}{k}');
    const den = parseBraceArg(doc, ctx, depth, `\\${name}`, '{n}{k}');
    const stack = mathEl(doc, 'm:f', [mathEl(doc, 'm:fPr', [mathVal(doc, 'm:type', 'noBar')]), mathEl(doc, 'm:num', num), mathEl(doc, 'm:den', den)]);
    return [delimited(doc, '(', ')', [stack])];
  }
  if (name === 'underbrace' || name === 'overbrace') {
    const over = name === 'overbrace';
    const arg = parseBraceArg(doc, ctx, depth, `\\${name}`, '{argument}');
    const pr = mathEl(doc, 'm:groupChrPr', [mathVal(doc, 'm:chr', over ? '⏞' : '⏟'), mathVal(doc, 'm:pos', over ? 'top' : 'bot'), mathVal(doc, 'm:vertJc', over ? 'bot' : 'top')]);
    return [mathEl(doc, 'm:groupChr', [pr, mathEl(doc, 'm:e', arg)])];
  }
  if (name === 'overset' || name === 'stackrel' || name === 'underset') {
    const mark = parseBraceArg(doc, ctx, depth, `\\${name}`, '{mark}{base}');
    const base = parseBraceArg(doc, ctx, depth, `\\${name}`, '{mark}{base}');
    return [mathEl(doc, name === 'underset' ? 'm:limLow' : 'm:limUpp', [mathEl(doc, 'm:e', base), mathEl(doc, 'm:lim', mark)])];
  }
  if (name === 'overline' || name === 'underline') {
    const arg = parseBraceArg(doc, ctx, depth, `\\${name}`, '{argument}');
    return [mathEl(doc, 'm:bar', [mathEl(doc, 'm:barPr', [mathVal(doc, 'm:pos', name === 'overline' ? 'top' : 'bot')]), mathEl(doc, 'm:e', arg)])];
  }
  if (Object.prototype.hasOwnProperty.call(ALPHABETS, name)) {
    const nodes = letterArg(doc, ctx, depth, `\\${name}`);
    for (const node of nodes) {
      for (const t of node.tagName === 'm:r' ? [node.lastChild as Element] : Array.from(node.getElementsByTagName('m:t'))) {
        t.textContent = Array.from(t.textContent ?? '', (c) => alphabetLetter(c, ALPHABETS[name])).join('');
      }
    }
    return nodes;
  }
  if (name === 'lbrace' || name === 'rbrace') return [runNode(doc, name === 'lbrace' ? '{' : '}')];
  if (IGNORED.has(name)) return [];
  if (Object.prototype.hasOwnProperty.call(SYMBOLS, name)) return [runNode(doc, SYMBOLS[name])];
  if (FUNCS.has(name)) return [functionName(doc, name)];
  if (name === 'text' || name === 'mbox') {
    // Tokenizer only reaches here when no {argument} followed (E1-identical).
    ommlFail(`'\\${name}'`, nextPos(ctx), `expected {argument}`);
  }
  if (Object.prototype.hasOwnProperty.call(ACCENTS, name)) {
    const arg = parseBraceArg(doc, ctx, depth, `\\${name}`, '{argument}');
    const acc = createMathElement(doc, 'm:acc');
    const accPr = createMathElement(doc, 'm:accPr');
    const chr = createMathElement(doc, 'm:chr');
    chr.setAttribute('m:val', ACCENTS[name]);
    accPr.appendChild(chr);
    acc.appendChild(accPr);
    const eEl = createMathElement(doc, 'm:e');
    for (const nd of arg) eEl.appendChild(nd);
    acc.appendChild(eEl);
    return [acc];
  }
  if (Object.prototype.hasOwnProperty.call(STYLE_OF, name)) {
    return styled(doc, letterArg(doc, ctx, depth, `\\${name}`), STYLE_OF[name], SCRIPT_OF[name]);
  }
  // Cosmetic spacing commands normalize to nothing (math spacing is implicit).
  if (
    name === ',' || name === ';' || name === ':' || name === '!' ||
    name === ' ' || name === '\n' || name === '\t' ||
    name === 'quad' || name === 'qquad'
  ) {
    return [];
  }
  if (name === '\\') {
    ommlFail(`'\\\\' line break / alignment`, bs, 'line breaks and alignment (\\\\, &, \\begin{...}) are not supported');
  }
  // Escaped literals: \& \% \# \$ \_ \^ \{ \}
  if (
    name === '%' || name === '#' || name === '$' || name === '&' ||
    name === '_' || name === '^' || name === '{' || name === '}'
  ) {
    return [runNode(doc, name)];
  }
  return ommlFail(`unsupported macro '\\${name}'`, bs, 'Word has no form for this command');
}

/**
 * Converts backslash-bearing latex into a structural m:oMath element.
 * Loud (E_VALIDATION) on anything unsupported — never silent.
 */
/** A bar, or a square bracket whose partner is not in the same run. */
const ALONE = /^[|‖[\]]$/;

/** Where in a run a character stands that LibreOffice would read as math syntax and draw as a broken glyph. */
function aloneAt(text: string): Set<number> {
  const alone = new Set<number>();
  const open: number[] = [];
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '|' || text[i] === '‖') alone.add(i);
    else if (text[i] === '[') open.push(i);
    else if (text[i] === ']' && open.pop() === undefined) alone.add(i);
  }
  for (const i of open) alone.add(i);
  return alone;
}

/** Writes each such character as a literal run of its own (`m:lit`), which Word and LibreOffice both show as typed. */
function markAloneDelimiters(doc: Document, oMath: Element): void {
  for (const run of Array.from(oMath.getElementsByTagName('m:r'))) {
    const t = run.firstChild as Element | null;
    if (!t || t.tagName !== 'm:t' || t.getAttribute('xml:space')) continue;
    const text = t.textContent ?? '';
    const alone = aloneAt(text);
    if (alone.size === 0) continue;
    let plain = '';
    const flush = (): void => {
      if (plain) run.parentNode!.insertBefore(runNode(doc, plain), run);
      plain = '';
    };
    for (let i = 0; i < text.length; i++) {
      if (!alone.has(i)) { plain += text[i]; continue; }
      flush();
      run.parentNode!.insertBefore(litRun(doc, text[i]), run);
    }
    flush();
    run.parentNode!.removeChild(run);
  }
}

/** A run of ordinary characters, or one bar or bracket written literally; undefined for any other element. */
function delimiterPiece(el: Element): { text: string; literal: boolean } | undefined {
  if (el.tagName !== 'm:r' || el.attributes.length > 0) return undefined;
  const kids = Array.from(el.childNodes as unknown as ArrayLike<Element>);
  const t = kids[kids.length - 1];
  if (!t || t.tagName !== 'm:t' || t.getAttribute('xml:space') || kids.length > 2) return undefined;
  const text = t.textContent ?? '';
  // Characters that LaTeX writes as they are; a symbol or an escaped character stays a run of its own.
  if (kids.length === 1) return /^[A-Za-z0-9+\-=<>().,;:!'*/]+$/.test(text) ? { text, literal: false } : undefined;
  const only = kids[0].firstChild as Element | null;
  return kids[0].tagName === 'm:rPr' && only?.tagName === 'm:lit' && !only.nextSibling && ALONE.test(text) ? { text, literal: true } : undefined;
}

/** Puts back the run that was split around literal delimiters, where converting it again splits it the same way. */
function joinLiteralDelimiters(el: Element): void {
  let kids = Array.from(el.childNodes as unknown as ArrayLike<Element>).filter((n) => (n as unknown as Node).nodeType === 1);
  for (const kid of kids) joinLiteralDelimiters(kid);
  while (kids.length > 0) {
    const chain: { el: Element; text: string; literal: boolean }[] = [];
    for (const kid of kids) {
      const piece = delimiterPiece(kid);
      // Two plain runs beside each other were never one.
      if (!piece || (chain.length > 0 && !piece.literal && !chain[chain.length - 1].literal)) break;
      chain.push({ el: kid, ...piece });
    }
    kids = kids.slice(Math.max(1, chain.length));
    if (chain.length < 2 || !chain.some((piece) => piece.literal)) continue;
    let text = '';
    const literal: number[] = [];
    for (const piece of chain) {
      if (piece.literal) literal.push(text.length);
      text += piece.text;
    }
    if ([...aloneAt(text)].sort((a, b) => a - b).join() !== literal.join()) continue;
    el.insertBefore(runNode(el.ownerDocument as Document, text), chain[0].el);
    for (const piece of chain) el.removeChild(piece.el);
  }
}

export function latexToOmmlElement(doc: Document, latex: string): Element {
  const ctx: Ctx = { s: latex, toks: tokenize(latex), i: 0 };
  const oMath = createMathElement(doc, 'm:oMath');
  parseContent(doc, ctx, oMath, 0, NO_STOP);
  if (oMath.childNodes.length === 0) {
    ommlFail('empty equation', 0, 'the expression produced no convertible content');
  }
  bindFunctionArguments(oMath);
  markAloneDelimiters(doc, oMath);
  return oMath;
}

// ── OMML → LaTeX ────────────────────────────────────────────────────────────
// The inverse of latexToOmmlElement for the structures it emits. Contract: for every
// LaTeX string L that latexToOmmlElement accepts, latexToOmmlElement(ommlToLatex(latexToOmmlElement(L)))
// is the same XML as latexToOmmlElement(L). Anything the converter does not emit (Word
// accents, bars, equation arrays, control properties, unknown attributes) makes the
// whole call return null, never partial or wrong LaTeX, and the function never throws.

/** First name wins when two commands give one character (ldots before dots, le before leq). */
const SYMBOL_NAME_BY_CHAR: Record<string, string> = (() => {
  const inv: Record<string, string> = {};
  for (const [name, ch] of Object.entries(SYMBOLS)) if (!(ch in inv)) inv[ch] = name;
  return inv;
})();
const NARY_NAME_BY_CHR: Record<string, string> = { '∑': 'sum', '∏': 'prod', '∫': 'int' };
const LATEX_MAX_DEPTH = 96;

class NotConvertible extends Error {}
function notConvertible(): never {
  throw new NotConvertible();
}

/** One converted node. The flags say how it can merge with its neighbours once printed. */
interface LatexPiece {
  s: string;
  /** Starts with bare text: it would fuse with a preceding bare-text run. */
  startsWord: boolean;
  /** Ends with bare text: a following bare-text run would fuse into it. */
  endsWord: boolean;
  /** Ends in a command name such as `\alpha`: a following letter needs a space. */
  endsCmd: boolean;
  /** A sum or integral with both limits and no integrand (see latexSeq). */
  fenceIfFollowed?: boolean;
  /** Ends with a sum, product or integral sign that has no integrand yet (see latexSeq). */
  endsNary?: boolean;
}

const piece = (s: string, startsWord = false, endsWord = false, endsCmd = false): LatexPiece =>
  ({ s, startsWord, endsWord, endsCmd });

function elementKids(el: Element): Element[] {
  const out: Element[] = [];
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1) out.push(n as Element);
    else if (n.nodeType === 8) continue;
    else if (n.nodeType === 3 && (n.nodeValue ?? '').trim() === '') continue;
    else notConvertible();
  }
  return out;
}

function onlyAttrs(el: Element, names: string[]): void {
  for (let i = 0; i < el.attributes.length; i++) {
    // A namespace declaration is not part of the formula; saved files often carry one on m:oMath.
    const attribute = el.attributes[i].name;
    if (!attribute.startsWith('xmlns') && !names.includes(attribute)) notConvertible();
  }
}

function exactKids(el: Element, tags: string[]): Element[] {
  const kids = elementKids(el);
  if (kids.length !== tags.length) return notConvertible();
  kids.forEach((k, i) => { if (k.tagName !== tags[i]) notConvertible(); });
  return kids;
}

/** The command that gives a run its face; '' for the face that math has anyway. */
function faceCommand(sty: string, scr: string): string {
  if (scr === 'sans-serif' && sty === 'p') return 'mathsf';
  if (scr === 'monospace' && (sty === 'p' || sty === '')) return 'mathtt';
  if (scr !== '') return notConvertible();
  if (sty === '') return '';
  const found = ({ p: 'mathrm', b: 'mathbf', bi: 'boldsymbol', i: 'textit' } as Record<string, string>)[sty];
  return found ?? notConvertible();
}

function runPiece(r: Element, guard = false): LatexPiece {
  onlyAttrs(r, []);
  let text: string | null = null;
  let preserve = false;
  let lit = false;
  let sty = '';
  let scr = '';
  for (const k of elementKids(r)) {
    if (k.tagName === 'm:rPr') {
      onlyAttrs(k, []);
      for (const property of elementKids(k)) {
        if (property.tagName === 'm:lit') { onlyAttrs(property, []); lit = true; }
        else if (property.tagName === 'm:sty' || property.tagName === 'm:scr') {
          onlyAttrs(property, ['m:val']);
          const value = property.getAttribute('m:val') ?? notConvertible();
          if (property.tagName === 'm:sty') sty = value; else scr = value;
        } else notConvertible();
      }
    } else if (k.tagName === 'm:t') {
      if (text !== null) notConvertible();
      onlyAttrs(k, ['xml:space']);
      const sp = k.getAttribute('xml:space');
      if (sp !== null && sp !== '' && sp !== 'preserve') notConvertible();
      preserve = sp === 'preserve';
      for (let n = k.firstChild; n; n = n.nextSibling) if (n.nodeType !== 3) notConvertible();
      text = k.textContent ?? '';
    } else notConvertible();
  }
  if (text === null || text === '') return notConvertible();
  // A function name is upright by itself, without a command around it.
  if (lit && sty === 'p' && scr === '' && /^[A-Za-z]+$/.test(text)) return barePiece(text, preserve, lit, guard);
  if (preserve && scr === 'monospace' && !/[{}]/.test(text)) return piece(`\\texttt{${text}}`);
  const face = faceCommand(sty, scr);
  if (preserve && !lit && (sty === 'b' || sty === 'i') && !/[{}]/.test(text)) return piece(`\\text${sty === 'b' ? 'bf' : 'it'}{${text}}`);
  if (face === '') return barePiece(text, preserve, lit, guard);
  if (face === 'textit') return notConvertible();
  return piece(`\\${face}{${barePiece(text, preserve, lit, false).s}}`);
}

/** A run without regard to its face. */
function barePiece(text: string, preserve: boolean, lit: boolean, guard: boolean): LatexPiece {
  if (lit) {
    if (preserve) notConvertible();
    if (ALONE.test(text)) return piece(guard || (fenceBars && text === '|') ? `{${text}}` : text, true, true);
    if (FUNCS.has(text)) return piece('\\' + text, false, false, true);
    if (/^[A-Za-z]+$/.test(text)) return piece(`\\operatorname{${text}}`);
    return notConvertible();
  }
  if (preserve) {
    if (/[{}]/.test(text)) notConvertible();
    return piece(`\\text{${text}}`);
  }
  // A bare run never holds whitespace or a backslash (the converter drops or splits them). A bar in it is checked by reading the result back.
  if (/[\s\\]/.test(text)) notConvertible();
  const chars = Array.from(text);
  // A run of one math alphabet is written with its command and plain letters.
  const alphabet = ALPHABET_OF.get(chars[0])?.[0];
  if (alphabet && chars.every((c) => ALPHABET_OF.get(c)?.[0] === alphabet)) {
    return piece(`\\${alphabet}{${chars.map((c) => (ALPHABET_OF.get(c) as [string, string])[1]).join('')}}`);
  }
  if (chars.length === 1) {
    const c = chars[0];
    if ('%#$&_^{}'.includes(c)) return piece('\\' + c);
    if (NARY_NAME_BY_CHR[c]) return { ...piece('\\' + NARY_NAME_BY_CHR[c], false, false, true), endsNary: true };
    if (SYMBOL_NAME_BY_CHAR[c]) return piece('\\' + SYMBOL_NAME_BY_CHAR[c], false, false, true);
    return piece(guard || (fenceBars && c === '|') ? `{${c}}` : c, true, true);
  }
  // Several characters stay one run, written as typed. Plain-text math (a formula with no backslash) is stored this
  // way, so `E=mc^2` exports as `E=mc^2`; only the characters that would break the LaTeX are escaped.
  const raw = chars.map((c) => ('&{}'.includes(c) ? '\\' + c : c)).join('');
  return piece(guard || (fenceBars && text.includes('|')) ? `{${raw}}` : raw, true, true);
}

/** While set, a run that holds a bar is written in braces, so its bar cannot pair with one outside the run. */
let fenceBars = false;

/** A function name that stands by itself, with or without scripts. */
function isFunctionName(el: Element): boolean {
  const run = /^m:sS(up|ub|ubSup)$/.test(el.tagName) ? elementKids(el).find((k) => k.tagName === 'm:e')?.firstChild as Element | undefined : el;
  return !!run && run.tagName === 'm:r' && run.getElementsByTagName('m:lit').length > 0 && run.getElementsByTagName('m:sty')[0]?.getAttribute('m:val') === 'p';
}

/** A function object: the name as its command, then the argument, braced where the reader would not take it as it stands. */
function funcPiece(el: Element, depth: number): LatexPiece {
  onlyAttrs(el, []);
  const kids = elementKids(el).filter((k) => k.tagName !== 'm:funcPr');
  if (kids.length !== 2 || kids[0].tagName !== 'm:fName' || kids[1].tagName !== 'm:e') notConvertible();
  const fName = kids[0].cloneNode(true) as Element;
  // Word writes an upright name without the mark that the converter sets: with it, the name is read as a name.
  for (const run of Array.from(fName.getElementsByTagName('m:r'))) {
    const sty = run.getElementsByTagName('m:sty')[0];
    if (sty?.getAttribute('m:val') === 'p' && run.getElementsByTagName('m:lit').length === 0) {
      (sty.parentNode as Element).insertBefore(createMathElement(run.ownerDocument as Document, 'm:lit'), (sty.parentNode as Element).firstChild);
    }
  }
  const name = latexSeq(elementKids(fName), depth + 1);
  if (kids[1].childNodes.length === 0) return piece(name, false, false, true);
  const argument = latexSeq(elementKids(kids[1]), depth + 1);
  const plain = name + (/^[\p{L}\p{N}]/u.test(argument) ? ' ' : '') + argument;
  // Read back alone: the argument is taken bare only when that gives this object again.
  const wrapper = createMathElement(el.ownerDocument as Document, 'm:oMath');
  wrapper.appendChild(el.cloneNode(true));
  if (readsBackAs(wrapper, plain)) return piece(plain, false, /[\p{L}\p{N}]$/u.test(argument));
  return piece(`${name}{${argument}}`);
}

/**
 * `safeEnd` is false in a matrix cell, where the parser looks for an operand after a trailing sum, product
 * or integral sign and fails at `&`, `\\\\` or `\\end`: that last piece is fenced in braces, which end the operand search.
 */
function latexSeq(kids: Element[], depth: number, safeEnd = true): string {
  if (depth > LATEX_MAX_DEPTH) notConvertible();
  let out = '';
  let prev: LatexPiece | null = null;
  kids.forEach((k, index) => {
    // A bare run right after a bare run would fuse into one run: the piece fences its own text. What a function is of ends
    // with its word, so a sign that follows it, as the bracket of `O(n \\log n)`, needs no braces.
    const guard = prev !== null && prev.endsWord && !(kids[index - 1].tagName === 'm:func' && k.tagName === 'm:r' && !/^[\p{L}\p{N}\p{M}'.]/u.test(runText(k)));
    // A sum or integral takes the whole word after it as its operand, so nothing may join that.
    const p = latexPiece(k, depth + 1, guard, !guard ? '' : kids[index - 1].tagName === 'm:nary' ? null : (prev as LatexPiece).s);
    let s = p.s;
    const last = index === kids.length - 1;
    // A sum or integral with both limits swallows the next operand as its integrand: fence it unless it is last.
    if ((p.fenceIfFollowed && !last) || (p.endsNary && last && !safeEnd)) s = `{${s}}`;
    else if (prev && prev.endsCmd && /^[A-Za-z]/.test(s)) s = ' ' + s;
    // A scripted name that stays by itself before a letter or a built-up part, as `{\\lim}_x y` gives, braces the name: bare, it would take it.
    const after = kids[index + 1];
    if (/^m:sS(up|ub|ubSup)$/.test(k.tagName) && isFunctionName(k) && after && (ARGUMENTS.has(after.tagName) || (after.tagName === 'm:r' && /^[\p{L}\p{N}([]/u.test(runText(after))))) {
      s = s.replace(/^\\(?:operatorname\{[^{}]*\}|[A-Za-z]+)/, '{$&}');
    }
    // A brace right after the name of a function would be read as what the function is of.
    if (index > 0 && s.startsWith('{') && isFunctionName(kids[index - 1])) s = '\\,' + s;
    out += s;
    prev = { ...p, s };
  });
  return out;
}

function latexCell(el: Element, depth: number): string {
  const kids = elementKids(el);
  if (kids.length === 0) notConvertible();
  return latexSeq(kids, depth, false);
}

/** Content that must not be empty (the converter refuses empty groups). */
function latexSlot(el: Element, depth: number): string {
  const kids = elementKids(el);
  if (kids.length === 0) notConvertible();
  return latexSeq(kids, depth);
}

function delimiterText(el: Element): string {
  onlyAttrs(el, ['m:val']);
  const v = el.getAttribute('m:val');
  if (v === null) return notConvertible();
  if (v === '') return '.';
  if (v === '{') return '\\{';
  if (v === '}') return '\\}';
  if ('()[]|'.includes(v) && v.length === 1) return v;
  if (v === '‖') return '\\|';
  const named = [...DELIMITER_COMMANDS].find((name) => SYMBOLS[name] === v);
  return named ? `\\${named}` : notConvertible();
}

/** An element of math properties that holds exactly these values, in order. */
function propertyValues(pr: Element, tags: string[]): string[] {
  onlyAttrs(pr, []);
  return exactKids(pr, tags).map((value) => {
    onlyAttrs(value, ['m:val']);
    return value.getAttribute('m:val') ?? notConvertible();
  });
}

/** The column letters of a matrix (`m:mPr`), one per column. */
function columnLetters(pr: Element): string {
  onlyAttrs(pr, []);
  const [mcs] = exactKids(pr, ['m:mcs']);
  return elementKids(mcs).map((mc) => {
    const [mcPr] = exactKids(mc, ['m:mcPr']);
    const [count, jc] = propertyValues(mcPr, ['m:count', 'm:mcJc']);
    const letter = Object.keys(COLUMN_JC).find((key) => COLUMN_JC[key] === jc) ?? notConvertible();
    return letter.repeat(Number(count));
  }).join('');
}

function matrixText(el: Element, depth: number): { columns: string; widest: number; body: string } {
  onlyAttrs(el, []);
  let rows = elementKids(el);
  let columns = '';
  if (rows[0]?.tagName === 'm:mPr') { columns = columnLetters(rows[0]); rows = rows.slice(1); }
  if (rows.length === 0) notConvertible();
  let widest = 0;
  const lines = rows.map((mr) => {
    if (mr.tagName !== 'm:mr') notConvertible();
    onlyAttrs(mr, []);
    const cells = elementKids(mr);
    if (cells.length === 0) notConvertible();
    widest = Math.max(widest, cells.length);
    return cells.map((c) => {
      if (c.tagName !== 'm:e') notConvertible();
      onlyAttrs(c, []);
      return latexCell(c, depth);
    }).join(' & ');
  });
  return { columns, widest, body: lines.join(' \\\\ ') };
}

/** `m:d` holding one thing that has an environment of its own: a matrix, cases or a binomial. Null when it does not. */
function environmentInside(open: string, close: string, e: Element, depth: number): string | null {
  const kids = elementKids(e);
  if (kids.length !== 1) return null;
  const only = kids[0];
  if (only.tagName === 'm:m') {
    const { columns, widest, body } = matrixText(only, depth);
    if (open === '{' && close === '' && columns === 'l'.repeat(widest)) return `\\begin{cases}${body}\\end{cases}`;
    const env = Object.keys(MATRIX_ENVS).find((name) => name !== 'cases' && MATRIX_ENVS[name]?.[0] === open && MATRIX_ENVS[name]?.[1] === close);
    return env && columns === '' ? `\\begin{${env}}${body}\\end{${env}}` : null;
  }
  if (only.tagName === 'm:f' && open === '(' && close === ')' && elementKids(only)[0]?.tagName === 'm:fPr') {
    const [pr, num, den] = exactKids(only, ['m:fPr', 'm:num', 'm:den']);
    if (propertyValues(pr, ['m:type'])[0] !== 'noBar') return null;
    return `\\binom{${latexSlot(num, depth)}}{${latexSlot(den, depth)}}`;
  }
  return null;
}

/**
 * A sub- or superscript operand. One character or one command (`2`, `n`, `\\alpha`) is written bare, as LaTeX reads it;
 * anything longer goes in braces.
 */
function latexLimit(el: Element, depth: number): LatexPiece {
  const kids = elementKids(el);
  if (kids.length === 0) notConvertible();
  if (kids.length === 1 && kids[0].tagName === 'm:r') {
    const p = runPiece(kids[0]);
    const text = kids[0].textContent ?? '';
    const wholeOperand = p.startsWord
      // Only one character: LaTeX takes no more than that without braces (`x^10` is x to the 1, then 0).
      ? p.s === text && text !== '[' && Array.from(text).length === 1
      // A command with an argument (`\\mathrm{..}`) goes in braces, as other LaTeX readers expect.
      : !p.endsNary && !/^\\[A-Za-z]+\{/.test(p.s);
    if (wholeOperand) return p;
  }
  return piece(`{${latexSeq(kids, depth)}}`);
}

/** `before` is the output just ahead when a bare run here would join it: a script reads its base from both together. Null when nothing may join. */
function latexPiece(el: Element, depth: number, guard = false, before: string | null = ''): LatexPiece {
  if (depth > LATEX_MAX_DEPTH) notConvertible();
  switch (el.tagName) {
    case 'm:r':
      return runPiece(el, guard);
    case 'm:func': return funcPiece(el, depth);
    case 'm:f': {
      onlyAttrs(el, []);
      const [num, den] = exactKids(el, ['m:num', 'm:den']);
      return piece(`\\frac{${latexSlot(num, depth)}}{${latexSlot(den, depth)}}`);
    }
    case 'm:rad': {
      onlyAttrs(el, []);
      const [pr, deg, e] = exactKids(el, ['m:radPr', 'm:deg', 'm:e']);
      const [hide] = exactKids(pr, ['m:degHide']);
      onlyAttrs(hide, ['m:val']);
      const hv = hide.getAttribute('m:val');
      const hasDegree = elementKids(deg).length > 0;
      if (hv === '1' && !hasDegree) return piece(`\\sqrt{${latexSlot(e, depth)}}`);
      if (hv === '0' && hasDegree) {
        const degree = latexSlot(deg, depth);
        return piece(`\\sqrt[${degree.includes(']') ? `{${degree}}` : degree}]{${latexSlot(e, depth)}}`);
      }
      return notConvertible();
    }
    case 'm:acc': {
      onlyAttrs(el, []);
      const [pr, e] = exactKids(el, ['m:accPr', 'm:e']);
      const [chr] = exactKids(pr, ['m:chr']);
      onlyAttrs(chr, ['m:val']);
      const cmd = Object.keys(ACCENTS).find(k => ACCENTS[k] === chr.getAttribute('m:val'));
      if (!cmd) return notConvertible();
      return piece(`\\${cmd}{${latexSlot(e, depth)}}`);
    }
    case 'm:sSub':
    case 'm:sSup':
    case 'm:sSubSup': {
      onlyAttrs(el, []);
      const tags = el.tagName === 'm:sSub' ? ['m:e', 'm:sub'] : el.tagName === 'm:sSup' ? ['m:e', 'm:sup'] : ['m:e', 'm:sub', 'm:sup'];
      const kids = exactKids(el, tags);
      const baseKids = elementKids(kids[0]);
      if (baseKids.length === 0) notConvertible();
      // One run or one command-like node is written bare (x^{2}, \\frac{a}{b}^{2}); anything else is fenced
      // so the limits attach to all of it.
      const only = baseKids.length === 1 ? baseKids[0] : null;
      const bare = only !== null && ['m:r', 'm:f', 'm:rad', 'm:d', 'm:m'].includes(only.tagName);
      let basePiece = bare ? latexPiece(only as Element, depth + 1) : null;
      if (basePiece && only?.tagName === 'm:r' && basePiece.s === only.textContent) {
        // Plain characters stand bare only where reading them back finds the same base.
        if (before === null || scriptBaseStart(before + basePiece.s) !== before.length) basePiece = null;
      } else if (basePiece && guard) basePiece = latexPiece(only as Element, depth + 1, guard);
      let s = basePiece ? basePiece.s : `{${latexSeq(baseKids, depth)}}`;
      let tail: LatexPiece | null = null;
      for (let i = 1; i < kids.length; i++) {
        tail = latexLimit(kids[i], depth);
        s += (kids[i].tagName === 'm:sub' ? '_' : '^') + tail.s;
      }
      const naryBase = only !== null && only.tagName === 'm:r' && NARY_NAME_BY_CHR[only.textContent ?? ''] !== undefined;
      const ends = tail as LatexPiece;
      if (naryBase) return { ...piece(s, false, ends.endsWord, ends.endsCmd), fenceIfFollowed: el.tagName === 'm:sSubSup', endsNary: true };
      return piece(s, basePiece !== null && basePiece.startsWord, ends.endsWord, ends.endsCmd);
    }
    case 'm:nary': {
      onlyAttrs(el, []);
      const [pr, sub, sup, e] = exactKids(el, ['m:naryPr', 'm:sub', 'm:sup', 'm:e']);
      onlyAttrs(pr, []);
      const [chr, lim] = exactKids(pr, ['m:chr', 'm:limLoc']);
      onlyAttrs(chr, ['m:val']);
      onlyAttrs(lim, ['m:val']);
      const name = NARY_NAME_BY_CHR[chr.getAttribute('m:val') ?? ''];
      if (name === undefined || lim.getAttribute('m:val') !== NARY[name].limLoc) return notConvertible();
      const head = `\\${name}_${latexLimit(sub, depth).s}^${latexLimit(sup, depth).s}`;
      const eKids = elementKids(e);
      // `\int_a^b \,` makes the converter emit an empty integrand (the spacing command is the operand).
      if (eKids.length === 0) return piece(`${head} \\,`);
      // The integrand is one operand: one node is written bare, several are fenced.
      // A name alone is braced: bare, it would take what stands after the sum.
      if (eKids.length === 1 && !isFunctionName(eKids[0])) {
        const ip = latexPiece(eKids[0], depth + 1);
        // An integrand that is itself a trailing sum sign would take the next sibling as its operand: fence the pair.
        return {
          ...piece(`${head} ${ip.s}`, false, ip.endsWord, ip.endsCmd),
          endsNary: ip.endsNary,
          fenceIfFollowed: ip.endsNary === true || ip.fenceIfFollowed === true,
        };
      }
      return piece(`${head}{${latexSeq(eKids, depth)}}`);
    }
    case 'm:d': {
      onlyAttrs(el, []);
      const [pr, e] = exactKids(el, ['m:dPr', 'm:e']);
      onlyAttrs(pr, []);
      const [beg, end] = exactKids(pr, ['m:begChr', 'm:endChr']);
      const inside = environmentInside(beg.getAttribute('m:val') ?? notConvertible(), end.getAttribute('m:val') ?? notConvertible(), e, depth);
      if (inside !== null) return piece(inside);
      const open = delimiterText(beg);
      const close = delimiterText(end);
      const content = latexSlot(e, depth);
      // A delimiter written as a word (`\lceil`) would run into a letter that follows it.
      const gap = /[A-Za-z]$/.test(open) && /^[A-Za-z]/.test(content) ? ' ' : '';
      return piece(`\\left${open}${gap}${content}\\right${close}`, false, false, /[A-Za-z]$/.test(close));
    }
    case 'm:m': {
      const { columns, body } = matrixText(el, depth);
      const env = columns === '' ? 'matrix' : `array`;
      return piece(`\\begin{${env}}${columns === '' ? '' : `{${columns}}`}${body}\\end{${env}}`);
    }
    case 'm:eqArr': {
      onlyAttrs(el, []);
      let aligned = false;
      const lines = elementKids(el).map((line) => {
        if (line.tagName !== 'm:e') notConvertible();
        onlyAttrs(line, []);
        const cells: Element[][] = [[]];
        for (const kid of elementKids(line)) {
          if (kid.tagName === 'm:r' && kid.textContent === '&' && elementKids(kid).length === 1) { cells.push([]); aligned = true; }
          else cells[cells.length - 1].push(kid);
        }
        return cells.map((cell) => latexSeq(cell, depth, false)).join(' & ');
      });
      if (lines.every((line) => line === '')) notConvertible();
      const env = aligned ? 'aligned' : 'gathered';
      return piece(`\\begin{${env}}${lines.join(' \\\\ ')}\\end{${env}}`);
    }
    case 'm:groupChr': {
      onlyAttrs(el, []);
      const [pr, e] = exactKids(el, ['m:groupChrPr', 'm:e']);
      const [chr, pos, vertJc] = propertyValues(pr, ['m:chr', 'm:pos', 'm:vertJc']);
      const brace = chr === '⏞' && pos === 'top' && vertJc === 'bot' ? 'overbrace' : chr === '⏟' && pos === 'bot' && vertJc === 'top' ? 'underbrace' : notConvertible();
      return piece(`\\${brace}{${latexSlot(e, depth)}}`);
    }
    case 'm:limLow':
    case 'm:limUpp': {
      onlyAttrs(el, []);
      const under = el.tagName === 'm:limLow';
      const [e, lim] = exactKids(el, ['m:e', 'm:lim']);
      onlyAttrs(e, []);
      onlyAttrs(lim, []);
      const base = elementKids(e);
      const brace = base.length === 1 && base[0].tagName === 'm:groupChr' && base[0].getElementsByTagName('m:pos')[0]?.getAttribute('m:val') === (under ? 'bot' : 'top');
      if (brace) return piece(`${latexPiece(base[0], depth + 1).s}${under ? '_' : '^'}{${latexSlot(lim, depth)}}`);
      return piece(`\\${under ? 'underset' : 'overset'}{${latexSlot(lim, depth)}}{${latexSlot(e, depth)}}`);
    }
    case 'm:bar': {
      onlyAttrs(el, []);
      const [pr, e] = exactKids(el, ['m:barPr', 'm:e']);
      const [pos] = propertyValues(pr, ['m:pos']);
      return piece(`\\${pos === 'top' ? 'overline' : pos === 'bot' ? 'underline' : notConvertible()}{${latexSlot(e, depth)}}`);
    }
    default:
      return notConvertible();
  }
}

/**
 * Converts an `m:oMath` element back to LaTeX, or returns null when it holds anything
 * latexToOmmlElement does not emit (callers then fall back to the flat `m:t` text).
 */
/** Tags, values and text of a formula, without namespace declarations: enough to tell two readings apart. */
function mathShape(el: Element): string {
  const attributes = Array.from(el.attributes ?? [])
    .filter((a) => !a.name.startsWith('xmlns'))
    .map((a) => `${a.name}=${a.value}`)
    .sort()
    .join(' ');
  const children = Array.from(el.childNodes as unknown as ArrayLike<Node>);
  const inner = children.map((n) => (n.nodeType === 1 ? mathShape(n as Element) : n.nodeValue ?? '')).join('');
  return `<${el.tagName} ${attributes}>${inner}</>`;
}

export function ommlToLatex(el: Element): string | null {
  try {
    if (!el || el.tagName !== 'm:oMath') return null;
    onlyAttrs(el, []);
    const joined = el.cloneNode(true) as Element;
    joinLiteralDelimiters(joined);
    const kids = elementKids(joined);
    if (kids.length === 0) return null;
    const out = latexSeq(kids, 0);
    if (out === '') return null;
    // A bar that stood alone as a character must not come back as a delimiter.
    if (!out.includes('|') || readsBackAs(el, out)) return out;
    fenceBars = true;
    const fenced = latexSeq(kids, 0);
    return readsBackAs(el, fenced) ? fenced : null;
  } catch {
    return null;
  } finally {
    fenceBars = false;
  }
}

function readsBackAs(el: Element, latex: string): boolean {
  try {
    return mathShape(latexToOmmlElement(el.ownerDocument as Document, latex)) === mathShape(el);
  } catch {
    return false;
  }
}

// ── OMML → MathML (HTML export, display equations) ──────────────────────────
// Native MathML (MathML Core-compatible: no mfenced), well-formed by
// construction. Used for DISPLAY equations only; inline math keeps the
// legacy placeholder span.

const MATHML_NS = 'http://www.w3.org/1998/Math/MathML';

function escXml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function mathKids(el: Element): string {
  let out = '';
  for (let i = 0; i < el.childNodes.length; i++) {
    const ch = el.childNodes[i] as Element;
    if (!ch || (ch as unknown as Node).nodeType !== 1) continue;
    out += mathNode(ch);
  }
  return out;
}

function firstChildEl(parent: Element, tag: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const ch = parent.childNodes[i] as Element;
    if (ch && (ch as unknown as Node).nodeType === 1 && (ch as Element).tagName === tag) {
      return ch as Element;
    }
  }
  return null;
}

function attrVal(el: Element, name: string): string {
  return el.getAttribute(name) || el.getAttribute(`m:${name}`) || '';
}

function mathRun(r: Element): string {
  let text = '';
  let lit = false;
  let textMode = false;
  let face = '';
  for (let i = 0; i < r.childNodes.length; i++) {
    const ch = r.childNodes[i] as Element;
    if (!ch || (ch as unknown as Node).nodeType !== 1) continue;
    if (ch.tagName === 'm:t') {
      text += ch.textContent || '';
      if (ch.getAttribute('xml:space') === 'preserve') textMode = true;
    } else if (ch.tagName === 'm:rPr') {
      for (let k = 0; k < ch.childNodes.length; k++) {
        const g = ch.childNodes[k] as Element;
        if (g && (g as unknown as Node).nodeType === 1 && (g as Element).tagName === 'm:lit') lit = true;
        if (g && (g as unknown as Node).nodeType === 1 && (g as Element).tagName === 'm:sty') face = attrVal(g, 'val');
      }
    }
  }
  if (text === '') return '';
  const esc = escXml(text);
  // MathML Core knows only `mathvariant="normal"`; the other faces are CSS.
  const look = face === 'p' ? ' mathvariant="normal"' : face === 'b' ? ' style="font-weight:bold"' : face === 'bi' ? ' style="font-weight:bold;font-style:italic"' : '';
  if (textMode) return `<mtext${face === 'p' ? '' : look}>${esc}</mtext>`;
  if (lit) return /^[|[\]]$/.test(text) ? `<mo>${esc}</mo>` : `<mi>${esc}</mi>`;
  if (/^[0-9.,]+$/.test(text)) return `<mn>${esc}</mn>`;
  // Split into letter runs (mi), number runs (mn), operator chars (mo).
  let out = '';
  let cur = '';
  let curKind = '';
  const push = (): void => {
    if (cur === '') return;
    const tag = curKind === 'num' ? 'mn' : curKind === 'id' ? 'mi' : 'mo';
    out += `<${tag}${tag === 'mo' ? '' : look}>${escXml(cur)}</${tag}>`;
    cur = '';
  };
  for (const ch of text) {
    const kind = /[0-9.]/.test(ch) ? 'num' : /[\p{L}\p{Nd}∂∇∞∈]/u.test(ch) ? 'id' : 'op';
    if (kind !== curKind) push();
    curKind = kind;
    cur += ch;
  }
  push();
  return out;
}

function mathNode(el: Element): string {
  const tag = el.tagName || '';
  switch (tag) {
    case 'm:oMath':
    case 'm:oMathPara':
    case 'm:e':
    case 'm:num':
    case 'm:den':
    case 'm:deg':
    case 'm:sub':
    case 'm:sup':
    case 'm:lim':
      return `<mrow>${mathKids(el)}</mrow>`;
    case 'm:func': {
      const name = firstChildEl(el, 'm:fName');
      const argument = firstChildEl(el, 'm:e');
      // U+2061, the invisible sign that a function is applied, gives the space between them.
      return `<mrow>${name ? mathKids(name) : ''}<mo>&#x2061;</mo>${argument ? mathKids(argument) : ''}</mrow>`;
    }
    case 'm:f': {
      const num = firstChildEl(el, 'm:num');
      const den = firstChildEl(el, 'm:den');
      const bare = el.getElementsByTagName('m:type')[0]?.parentNode === firstChildEl(el, 'm:fPr') && firstChildEl(el, 'm:fPr') !== null;
      return `<mfrac${bare ? ' linethickness="0"' : ''}><mrow>${num ? mathKids(num) : ''}</mrow><mrow>${den ? mathKids(den) : ''}</mrow></mfrac>`;
    }
    case 'm:rad': {
      const deg = firstChildEl(el, 'm:deg');
      const e = firstChildEl(el, 'm:e');
      const eInner = e ? mathKids(e) : '';
      const degInner = deg ? mathKids(deg) : '';
      if (degInner === '') return `<msqrt><mrow>${eInner}</mrow></msqrt>`;
      return `<mroot><mrow>${eInner}</mrow><mrow>${degInner}</mrow></mroot>`;
    }
    case 'm:sSup': {
      const e = firstChildEl(el, 'm:e');
      const sup = firstChildEl(el, 'm:sup');
      return `<msup><mrow>${e ? mathKids(e) : ''}</mrow><mrow>${sup ? mathKids(sup) : ''}</mrow></msup>`;
    }
    case 'm:sSub': {
      const e = firstChildEl(el, 'm:e');
      const sub = firstChildEl(el, 'm:sub');
      return `<msub><mrow>${e ? mathKids(e) : ''}</mrow><mrow>${sub ? mathKids(sub) : ''}</mrow></msub>`;
    }
    case 'm:sSubSup': {
      const e = firstChildEl(el, 'm:e');
      const sub = firstChildEl(el, 'm:sub');
      const sup = firstChildEl(el, 'm:sup');
      return `<msubsup><mrow>${e ? mathKids(e) : ''}</mrow><mrow>${sub ? mathKids(sub) : ''}</mrow><mrow>${sup ? mathKids(sup) : ''}</mrow></msubsup>`;
    }
    case 'm:nary': {
      const pr = firstChildEl(el, 'm:naryPr');
      const chrEl = pr ? firstChildEl(pr, 'm:chr') : null;
      const limEl = pr ? firstChildEl(pr, 'm:limLoc') : null;
      const chr = chrEl ? (attrVal(chrEl, 'val') || '∑') : '∑';
      const loc = limEl ? attrVal(limEl, 'val') : 'undOvr';
      const sub = firstChildEl(el, 'm:sub');
      const sup = firstChildEl(el, 'm:sup');
      const e = firstChildEl(el, 'm:e');
      const subHtml = `<mrow>${sub ? mathKids(sub) : ''}</mrow>`;
      const supHtml = `<mrow>${sup ? mathKids(sup) : ''}</mrow>`;
      const eHtml = `<mrow>${e ? mathKids(e) : ''}</mrow>`;
      const op = `<mo>${escXml(chr)}</mo>`;
      const opTag = loc === 'undOvr'
        ? `<munderover>${op}${subHtml}${supHtml}</munderover>`
        : `<msubsup>${op}${subHtml}${supHtml}</msubsup>`;
      return `<mrow>${opTag}${eHtml}</mrow>`;
    }
    case 'm:d': {
      const pr = firstChildEl(el, 'm:dPr');
      const beg = pr ? firstChildEl(pr, 'm:begChr') : null;
      const end = pr ? firstChildEl(pr, 'm:endChr') : null;
      const open = beg ? attrVal(beg, 'val') : '';
      const close = end ? attrVal(end, 'val') : '';
      const e = firstChildEl(el, 'm:e');
      const inner = e ? mathKids(e) : '';
      const l = open !== '' ? `<mo>${escXml(open)}</mo>` : '';
      const r = close !== '' ? `<mo>${escXml(close)}</mo>` : '';
      return `<mrow>${l}${inner}${r}</mrow>`;
    }
    case 'm:m': {
      let rows = '';
      for (let i = 0; i < el.childNodes.length; i++) {
        const mr = el.childNodes[i] as Element;
        if (!mr || (mr as unknown as Node).nodeType !== 1 || (mr as Element).tagName !== 'm:mr') continue;
        let cells = '';
        for (let k = 0; k < mr.childNodes.length; k++) {
          const ce = mr.childNodes[k] as Element;
          if (!ce || (ce as unknown as Node).nodeType !== 1 || (ce as Element).tagName !== 'm:e') continue;
          cells += `<mtd>${mathKids(ce)}</mtd>`;
        }
        rows += `<mtr>${cells}</mtr>`;
      }
      return `<mtable>${rows}</mtable>`;
    }
    case 'm:eqArr': {
      const lines = Array.from(el.childNodes as unknown as ArrayLike<Element>).filter((child) => child.tagName === 'm:e');
      const rows = lines.map((line) => {
        const cells = [''];
        for (const child of Array.from(line.childNodes as unknown as ArrayLike<Element>)) {
          if (child.nodeType !== 1) continue;
          if (child.tagName === 'm:r' && child.textContent === '&') cells.push('');
          else cells[cells.length - 1] += mathNode(child);
        }
        return `<mtr>${cells.map((cell, at) => `<mtd style="text-align:${cells.length === 1 ? 'center' : at % 2 === 0 ? 'right' : 'left'}">${cell}</mtd>`).join('')}</mtr>`;
      });
      return `<mtable displaystyle="true">${rows.join('')}</mtable>`;
    }
    case 'm:groupChr': {
      const chr = el.getElementsByTagName('m:chr')[0];
      const top = el.getElementsByTagName('m:pos')[0]?.getAttribute('m:val') === 'top';
      const e = firstChildEl(el, 'm:e');
      const mark = `<mo stretchy="true">${escXml(chr ? attrVal(chr, 'val') : '⏟')}</mo>`;
      return `<${top ? 'mover' : 'munder'}><mrow>${e ? mathKids(e) : ''}</mrow>${mark}</${top ? 'mover' : 'munder'}>`;
    }
    case 'm:bar': {
      const top = el.getElementsByTagName('m:pos')[0]?.getAttribute('m:val') === 'top';
      const e = firstChildEl(el, 'm:e');
      return `<${top ? 'mover' : 'munder'}><mrow>${e ? mathKids(e) : ''}</mrow><mo stretchy="true">${top ? '‾' : '_'}</mo></${top ? 'mover' : 'munder'}>`;
    }
    case 'm:limLow':
    case 'm:limUpp': {
      const tagName = tag === 'm:limLow' ? 'munder' : 'mover';
      const e = firstChildEl(el, 'm:e');
      const lim = firstChildEl(el, 'm:lim');
      return `<${tagName}><mrow>${e ? mathKids(e) : ''}</mrow><mrow>${lim ? mathKids(lim) : ''}</mrow></${tagName}>`;
    }
    case 'm:r':
      return mathRun(el);
    case 'm:t':
      return `<mtext>${escXml(el.textContent || '')}</mtext>`;
    case 'm:rPr':
    case 'm:naryPr':
    case 'm:dPr':
    case 'm:radPr':
    case 'm:mPr':
    case 'm:fPr':
    case 'm:barPr':
    case 'm:groupChrPr':
    case 'm:eqArrPr':
    case 'm:chr':
    case 'm:limLoc':
    case 'm:begChr':
    case 'm:endChr':
    case 'm:degHide':
    case 'm:ctrlPr':
      return '';
    default: {
      // Unknown wrappers: recurse so text survives; text-only leaves → mtext.
      const inner = mathKids(el);
      if (inner !== '') return `<mrow>${inner}</mrow>`;
      const t = el.textContent || '';
      return t !== '' ? `<mtext>${escXml(t)}</mtext>` : '';
    }
  }
}

/**
 * Renders an equation subtree (w:p equation paragraph, m:oMathPara, or
 * m:oMath) as a native MathML `<math display="block">` string. Returns ''
 * when no math content is found (caller falls back to the placeholder).
 */
export function ommlToMathmlDisplay(xml: Element | null | undefined): string {
  if (!xml || typeof (xml as unknown as { getElementsByTagName?: unknown }).getElementsByTagName !== 'function') {
    return '';
  }
  const roots: Element[] = [];
  const tag = (xml as Element).tagName || '';
  if (tag === 'm:oMath' || tag === 'm:oMathPara') {
    roots.push(xml as Element);
  } else {
    const paras = Array.from((xml as Element).getElementsByTagName('m:oMathPara'));
    for (const p of paras) roots.push(p as Element);
    if (roots.length === 0) {
      const maths = Array.from((xml as Element).getElementsByTagName('m:oMath'));
      for (const m of maths) roots.push(m as Element);
    }
  }
  if (roots.length === 0) return '';
  let out = '';
  for (const r of roots) {
    out += `<math xmlns="${MATHML_NS}" display="block">${mathKids(r)}</math>`;
  }
  return out;
}
