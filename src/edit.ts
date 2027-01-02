// Editing operations (ARCHITECTURE.md §3, step 7). Pure model→model transforms over a Paragraph;
// compose with serialize.patchParagraph to write the edit back into document.xml at the paragraph's
// source span (preserve-and-patch). Keeping edits pure + node-level makes them trivially testable and
// keeps the interactive UI a thin dispatcher over these functions.
import type { Paragraph, Run, Inline, RawInline, TrackChange } from "./model";
import type { RunProps, ParagraphProps } from "./props";
import { mergeParagraphProps, parseParagraphProps, parseRunProps } from "./props";
import { childElements, childNamed } from "./xml";
import { diffWords } from "./words";
import { emitParagraphProps, patchParagraph } from "./serialize";

/** Map every run in the paragraph (descending into hyperlinks), leaving non-runs untouched. */
export function mapRuns(p: Paragraph, fn: (r: Run) => Run): Paragraph {
  const map = (nodes: Inline[]): Inline[] =>
    nodes.map((n) =>
      n.type === "run" ? fn(n) : n.type === "hyperlink" ? { ...n, children: map(n.children) } : n,
    );
  return { ...p, children: map(p.children) };
}

/** Apply a partial run-property patch to every run in the paragraph. */
export function formatRuns(p: Paragraph, patch: Partial<RunProps>): Paragraph {
  return mapRuns(p, (r) => ({ ...r, rPr: { ...r.rPr, ...patch } }));
}

/** Merge a paragraph-property patch (deep for indent/spacing). */
export function withParagraphProps(p: Paragraph, patch: ParagraphProps): Paragraph {
  return { ...p, pPr: mergeParagraphProps(p.pPr, patch) };
}

/** Set the paragraph alignment. */
export function setAlignment(p: Paragraph, alignment: ParagraphProps["alignment"]): Paragraph {
  return { ...p, pPr: { ...p.pPr, alignment } };
}

const allRuns = (p: Paragraph): Run[] => {
  const acc: Run[] = [];
  const walk = (nodes: Inline[]): void => {
    for (const n of nodes) {
      if (n.type === "run") acc.push(n);
      else if (n.type === "hyperlink") walk(n.children);
    }
  };
  walk(p.children);
  return acc;
};

/**
 * Toggle a boolean run format across the paragraph, Word-style: if every run already has it on, turn
 * it off everywhere; otherwise turn it on everywhere.
 */
export function toggleBoolean(p: Paragraph, key: "bold" | "italic" | "strike" | "caps" | "smallCaps"): Paragraph {
  const runs = allRuns(p);
  const allOn = runs.length > 0 && runs.every((r) => r.rPr[key] === true);
  return formatRuns(p, { [key]: !allOn } as Partial<RunProps>);
}

/** Toggle underline across the paragraph (single ⇄ none), Word-style. */
export function toggleUnderline(p: Paragraph): Paragraph {
  const runs = allRuns(p);
  const allOn = runs.length > 0 && runs.every((r) => r.rPr.underline !== undefined && r.rPr.underline !== "none");
  return formatRuns(p, { underline: allOn ? "none" : "single" });
}

/**
 * Replace every `search` with `replace` inside one paragraph, **correctly across run boundaries** —
 * Word routinely splits a string like "{customer_name}" across several runs (rsid/spellcheck), which
 * defeats naive per-run replacement (and is why template fills need a dedicated library). Replacement
 * text inherits the formatting of the run where the match begins. Everything that is no text (pictures,
 * bookmarks, fields) stays where it was; a match doesn't reach across something visible or the edge of a
 * hyperlink. Returns the new paragraph and the replacement count.
 */
export function replaceInParagraph(p: Paragraph, search: string, replace: string): { paragraph: Paragraph; count: number } {
  if (!search) return { paragraph: p, count: 0 };
  const r = replaceIn(p.children, search, replace);
  return r.count ? { paragraph: { ...p, children: r.nodes }, count: r.count } : { paragraph: p, count: 0 };
}

function replaceIn(nodes: Inline[], search: string, replace: string): { nodes: Inline[]; count: number } {
  let count = 0;
  const line = flatten(nodes.map((n) => {
    if (n.type !== "hyperlink") return n;
    const inside = replaceIn(n.children, search, replace);
    count += inside.count;
    return inside.count ? { ...n, children: inside.nodes } : n;
  }));
  const inTheWay = line.atoms.filter(({ node }) => !isInvisible(node)).map(({ at }) => at);
  const text = textOfLine(line);
  const found: number[] = [];
  for (let i = text.indexOf(search); i !== -1;) {
    const end = i + search.length;
    const crossed = inTheWay.some((at) => at > i && at < end);
    if (!crossed) found.push(i);
    i = text.indexOf(search, crossed ? i + 1 : end);
  }
  // From the last to the first, so that the places of the others stay right.
  const out = found.reduceRight((l, at) => splice(l, at, at + search.length, cellsOf(replace, l.cells[at])), line);
  return { nodes: toInlines(out), count: count + found.length };
}

// ── range editing (inline selection, the WYSIWYG primitives) ─────────────────────────────────────
// Offsets are character positions in the paragraph's flattened run text. These power per-selection
// formatting, paste, and delete; they automatically split/merge runs at the range boundaries.

interface CharCell {
  ch: string; // one UTF-16 unit, as the browser counts them
  rPr: RunProps;
  track?: TrackChange;
  field?: Run["field"];
}

/** A paragraph's content: its characters, and between them what has no character (at = characters before it). */
interface Line { cells: CharCell[]; atoms: { at: number; node: Inline }[] }

const clamp = (n: number, lo: number, hi: number): number => Math.max(lo, Math.min(n, hi));
const isInvisible = (n: Inline): n is RawInline => n.type === "raw";
const isText = (n: Inline): n is Run => n.type === "run" && !n.placeholder;
const cellsOf = (text: string, like: Omit<CharCell, "ch">): CharCell[] =>
  text.split("").map((ch) => ({ ch, rPr: like.rPr, track: like.track, field: like.field }));
const textOfLine = ({ cells }: Line): string => cells.map(({ ch }) => ch).join("");

function flatten(nodes: Inline[]): Line {
  const line: Line = { cells: [], atoms: [] };
  for (const n of nodes) {
    if (isText(n)) for (const c of cellsOf(n.text, n)) line.cells.push(c);
    else line.atoms.push({ at: line.cells.length, node: n });
  }
  return line;
}

/** Can its text be edited? Only if there is nothing but runs, and things that are kept but not shown. */
export const isEditable = (p: Paragraph): boolean => p.children.every((n) => isText(n) || isInvisible(n));

/** The cells of an editable paragraph, else null. */
const flattenChars = (p: Paragraph): Line | null => (isEditable(p) ? flatten(p.children) : null);

/** Coalesce adjacent cells sharing the same rPr/track reference back into runs, with the rest in its place. */
function toInlines({ cells, atoms }: Line): Inline[] {
  const out: Inline[] = [];
  let next = 0;
  const putAtoms = (upTo: number): void => { while (next < atoms.length && atoms[next].at <= upTo) out.push(atoms[next++].node); };
  cells.forEach((c, i) => {
    putAtoms(i);
    const last = out[out.length - 1];
    if (last && isText(last) && last.rPr === c.rPr && last.track === c.track && last.field === c.field) { last.text += c.ch; return; }
    out.push({ type: "run", rPr: c.rPr, text: c.ch, ...(c.track ? { track: c.track } : {}), ...(c.field ? { field: c.field } : {}) });
  });
  putAtoms(Infinity);
  return out;
}

const isOpen = ({ node }: Line["atoms"][number]): boolean => node.type === "raw" && node.edge === "open";

/** Replace [s, e) with `insert`. What has no character stays: before the new text if it stood at its start. Text put in at
 *  the start of a field stands before the field, since Word writes a field's content anew. */
function splice({ cells, atoms }: Line, s: number, e: number, insert: CharCell[]): Line {
  const shift = insert.length - (e - s);
  const here = s === e ? atoms.findIndex((a) => a.at === s && isOpen(a)) : -1;
  return {
    cells: cells.slice(0, s).concat(insert, cells.slice(e)),
    atoms: atoms.map((a, i) => {
      if (a.at < s || (a.at === s && (here === -1 || i < here))) return a;
      return { ...a, at: a.at >= e ? a.at + shift : s + insert.length };
    }),
  };
}

/** Takes the two halves of every field and content control around `at` away, so that its content is plain text there: a
 *  half left alone in a paragraph makes a file that Word can't open. */
function openedAt(line: Line, at: number): Line {
  const gone = new Set<number>();
  const open: number[] = [];
  line.atoms.forEach((a, i) => {
    if (a.node.type !== "raw") return;
    if (a.node.edge === "open") open.push(i);
    else if (a.node.edge === "close") {
      const from = open.pop();
      if (from === undefined || line.atoms[from].at >= at || a.at <= at) return;
      for (let k = from; k <= i; k++) {
        const inside = line.atoms[k].node;
        if (k === from || k === i || (inside.type === "raw" && /<w:(fldChar|instrText)\b/.test(inside.xml))) gone.add(k);
      }
    }
  });
  return gone.size ? { ...line, atoms: line.atoms.filter((_, i) => !gone.has(i)) } : line;
}

/** The two halves. Of what stands exactly at the cut, the beginning of a field and all after it go to the second. */
function cut(whole: Line, at: number): [Line, Line] {
  const line = openedAt(whole, at);
  const here = line.atoms.findIndex((a) => a.at === at && isOpen(a));
  const isFirst = (a: Line["atoms"][number], i: number): boolean => a.at < at || (a.at === at && (here === -1 || i < here));
  return [
    { cells: line.cells.slice(0, at), atoms: line.atoms.filter(isFirst) },
    { cells: line.cells.slice(at), atoms: line.atoms.filter((a, i) => !isFirst(a, i)).map((a) => ({ ...a, at: a.at - at })) },
  ];
}

/** The content of a paragraph in three parts: before, in and after the characters [start, end). Null if it isn't editable. */
export function partsOf(p: Paragraph, start: number, end: number): [Inline[], Inline[], Inline[]] | null {
  const line = flattenChars(p);
  if (!line) return null;
  const e = clamp(end, 0, line.cells.length);
  const s = clamp(start, 0, e);
  const [head, after] = cut(line, e);
  const [before, inside] = cut(head, s);
  return [toInlines(before), toInlines(inside), toInlines(after)];
}

/**
 * What a person typed: `typed` are the runs as they now stand in the editor, without what isn't shown there. That is put
 * back into its place. With `meta`, the difference is recorded as tracked changes. The same paragraph comes back if
 * nothing changed.
 */
export function withTypedRuns(p: Paragraph, typed: Run[], meta?: Omit<TrackChange, "type">): Paragraph {
  const old = flattenChars(p);
  if (!old) return p;
  const next = flatten(typed).cells;
  const text = next.map(({ ch }) => ch).join("");
  if (text === textOfLine(old) && next.every((c, i) => c.rPr === old.cells[i].rPr && c.track === old.cells[i].track)) return p;
  const ins: TrackChange | undefined = meta && { type: "ins", ...meta };
  const del: TrackChange | undefined = meta && { type: "del", ...meta };
  let line = old;
  let at = 0; // in `line`
  let from = 0; // in `next`
  let was = 0; // in `old`
  for (const part of diffWords(textOfLine(old), text)) {
    if (part.type === "same") {
      const now = next.slice(from, from + part.length);
      line = { ...line, cells: [...line.cells.slice(0, at), ...now.map((c, k) => ({ ...c, track: old.cells[was + k].track, field: old.cells[was + k].field })), ...line.cells.slice(at + part.length)] };
      at += part.length; from += part.length; was += part.length;
      continue;
    }
    // What was only proposed as new is simply gone again when it is deleted.
    const keep = del ? old.cells.slice(was, was + part.removed).filter((c) => c.track?.type !== "ins").map((c) => (c.track ? c : { ...c, track: del })) : [];
    const fresh = next.slice(from, from + part.added).map((c) => ({ ...c, field: undefined, track: ins ?? (c.track?.type === "del" ? undefined : c.track) }));
    line = splice(line, at, at + part.removed, [...keep, ...fresh]);
    at += keep.length + fresh.length; from += part.added; was += part.removed;
  }
  const children = toInlines(line);
  // A paragraph without text keeps the look for what is typed next in its mark, as Word does.
  const emptied = old.cells.length > 0 && line.cells.length === 0;
  return { ...p, children, ...(emptied ? { pPr: { ...p.pPr, markRunProps: lookOf(old.cells[0].rPr) } } : {}) };
}

/** A look without the record of its changes. */
const lookOf = (rPr: RunProps): RunProps => (rPr.raw ? { ...rPr, raw: without(rPr.raw, ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]) } : rPr);

/** How text typed at `offset` looks: like the text before it, else after it, else as the paragraph's mark says. */
export function lookAt(p: Paragraph, offset: number): RunProps {
  const { cells } = flatten(p.children);
  return lookOf((cells[offset - 1] ?? cells[offset])?.rPr ?? p.pPr.markRunProps ?? {});
}

/** The plain text length of a paragraph's own runs (for clamping selection offsets). */
export function paragraphLength(p: Paragraph): number {
  return flatten(p.children).cells.length;
}

/**
 * Apply a run-property patch to the character range [start, end), splitting runs at the boundaries.
 * Chars from the same source run share the patched rPr (so they stay one run); chars from different
 * source runs stay distinct. No-op on paragraphs with non-run inlines, or empty ranges.
 */
export function formatRange(p: Paragraph, start: number, end: number, patch: Partial<RunProps>): Paragraph {
  const line = flattenChars(p);
  if (!line) return p;
  const { cells } = line;
  const s = clamp(start, 0, cells.length);
  const e = clamp(end, s, cells.length);
  if (s === e) return p;
  const cache = new Map<RunProps, RunProps>();
  const patched = (rPr: RunProps): RunProps => {
    let v = cache.get(rPr);
    if (!v) { v = { ...rPr, ...patch }; cache.set(rPr, v); }
    return v;
  };
  const next = cells.map((c, i) => (i >= s && i < e ? { ...c, rPr: patched(c.rPr) } : c));
  return { ...p, children: toInlines({ ...line, cells: next }) };
}

/** Replace the character range [start, end) with `insert` runs (insert/delete/replace at a caret). */
export function spliceRunRange(p: Paragraph, start: number, end: number, insert: Run[]): Paragraph {
  const line = flattenChars(p);
  if (!line) return p;
  const s = clamp(start, 0, line.cells.length);
  const e = clamp(end, s, line.cells.length);
  return { ...p, children: toInlines(splice(line, s, e, flatten(insert).cells)) };
}

/** True iff every character in [start, end) has the boolean run prop `key` set on. */
export function rangeUniform(p: Paragraph, start: number, end: number, key: "bold" | "italic" | "strike"): boolean {
  const cells = flattenChars(p)?.cells;
  if (!cells) return false;
  const s = clamp(start, 0, cells.length);
  const e = clamp(end, s, cells.length);
  if (s === e) return false;
  for (let i = s; i < e; i++) if (cells[i].rPr[key] !== true) return false;
  return true;
}

/** True iff every character in [start, end) is underlined (not "none"). */
export function rangeUnderlined(p: Paragraph, start: number, end: number): boolean {
  const cells = flattenChars(p)?.cells;
  if (!cells) return false;
  const s = clamp(start, 0, cells.length);
  const e = clamp(end, s, cells.length);
  if (s === e) return false;
  for (let i = s; i < e; i++) {
    const u = cells[i].rPr.underline;
    if (u === undefined || u === "none") return false;
  }
  return true;
}

// ── block operations (split / merge / indent) ────────────────────────────────────────────────────

/** An editable paragraph's runs as if `text` had been typed in its place: new text looks like the text it stands beside. */
export function retyped(p: Paragraph, text: string): Run[] {
  const { cells } = flatten(p.children);
  const out: CharCell[] = [];
  let was = 0;
  for (const part of diffWords(cells.map(({ ch }) => ch).join(""), text)) {
    if (part.type === "same") { for (const c of cells.slice(was, was + part.length)) out.push(c); was += part.length; continue; }
    for (const c of cellsOf(text.slice(out.length, out.length + part.added), cells[was] ?? cells[was - 1] ?? { rPr: {} })) out.push(c);
    was += part.removed;
  }
  return toInlines({ cells: out, atoms: [] }) as Run[];
}

/** The paragraph's properties without a section break: that belongs to the last paragraph of its section only. */
function withoutSection(pPr: ParagraphProps): ParagraphProps {
  const raw = pPr.raw && without(pPr.raw, ["w:sectPr"]);
  return raw === pPr.raw ? pPr : { ...pPr, raw };
}

/** The direct children of a property element without those named. */
const without = (raw: string, names: string[]): string =>
  childElements(raw).filter((el) => !names.includes(el.name)).map((el) => raw.slice(el.outerStart, el.outerEnd)).join("");

/**
 * Split an editable paragraph at character `offset` into two paragraphs that share its pPr (Enter).
 * The run covering the offset is split; formatting is preserved on both sides.
 */
export function splitParagraph(p: Paragraph, offset: number): [Paragraph, Paragraph] {
  const line = flattenChars(p);
  const { openTag: _id, ...second } = p; // its id in the file is the first one's
  const first = { ...p, pPr: withoutSection(p.pPr) };
  if (!line) return [first, { ...second, children: [{ type: "run", rPr: {}, text: "" }] }];
  const [a, b] = cut(line, clamp(offset, 0, line.cells.length));
  return [{ ...first, children: toInlines(a) }, { ...second, children: toInlines(b) }];
}

/** Merge paragraph `b` into the end of `a` (Backspace at start of b). Keeps `a`'s pPr, and the section that ends at `b`. */
export function mergeParagraphs(a: Paragraph, b: Paragraph): Paragraph {
  const section = childNamed(b.pPr.raw ?? "", "w:sectPr");
  if (!section) return { ...a, children: [...a.children, ...b.children] };
  const raw = a.pPr.raw ?? emitInner(a.pPr);
  const change = childNamed(raw, "w:pPrChange");
  const at = change ? change.outerStart : raw.length;
  const withSection = without(raw.slice(0, at), ["w:sectPr"]) + b.pPr.raw!.slice(section.outerStart, section.outerEnd) + raw.slice(at);
  return { ...a, pPr: { ...a.pPr, raw: withSection }, children: [...a.children, ...b.children] };
}

const emitInner = (pPr: ParagraphProps): string => emitParagraphProps(pPr).replace(/^<w:pPr>|<\/w:pPr>$/g, "");

/** Indent/outdent: change a list paragraph's level, or a normal paragraph's left indent, by `delta`. */
export function setListLevel(p: Paragraph, delta: number): Paragraph {
  if (p.pPr.numbering) {
    const level = clamp(p.pPr.numbering.level + delta, 0, 8);
    return { ...p, pPr: { ...p.pPr, numbering: { ...p.pPr.numbering, level } } };
  }
  const left = Math.max(0, (p.pPr.indent?.left ?? 0) + delta * 720);
  return { ...p, pPr: { ...p.pPr, indent: { ...p.pPr.indent, left } } };
}

// ── track changes (ARCHITECTURE.md §3.12) ────────────────────────────────────────────────────────

/** Map/filter inline nodes (descending into hyperlinks); return null from `fn` to drop a node. */
function mapFilterInlines(nodes: Inline[], fn: (n: Inline) => Inline | null): Inline[] {
  const out: Inline[] = [];
  for (const n of nodes) {
    if (n.type === "hyperlink") { out.push({ ...n, children: mapFilterInlines(n.children, fn) }); continue; }
    const r = fn(n);
    if (r) out.push(r);
  }
  return out;
}

type Trackable = Extract<Inline, { track?: TrackChange }>;
const trackOf = (n: Inline): TrackChange | undefined => (n as Trackable).track;

function untrack(n: Inline): Inline {
  const { track: _drop, ...rest } = n as Trackable;
  return rest as Inline;
}

// A change of formatting is recorded beside the new properties, with the old ones in it. Accepted, the record goes;
// rejected, the old properties come back. So does the record that a paragraph mark is new, once it is accepted.
const RECORDS = ["w:rPrChange", "w:pPrChange"];
function settledRaw(raw: string, accept: boolean, record: string, keep: string[] = []): string {
  const change = childNamed(raw, record);
  if (!change) return raw;
  if (accept) return without(raw, [record]);
  const inner = raw.slice(change.innerStart, change.innerEnd);
  const old = childElements(inner)[0];
  const stays = childElements(raw).filter((el) => keep.includes(el.name)).map((el) => raw.slice(el.outerStart, el.outerEnd)).join("");
  return (old ? inner.slice(old.innerStart, old.innerEnd) : "") + stays;
}
function settledRun(rPr: RunProps, accept: boolean): RunProps {
  if (!rPr.raw) return rPr;
  const settled = settledRaw(rPr.raw, accept, "w:rPrChange", ["w:ins", "w:del"]);
  const raw = accept ? without(settled, ["w:ins"]) : settled;
  return raw === rPr.raw ? rPr : parseRunProps(raw);
}
function settledParagraph(pPr: ParagraphProps, accept: boolean): ParagraphProps {
  if (!pPr.raw) return pPr;
  let raw = settledRaw(pPr.raw, accept, "w:pPrChange", ["w:rPr", "w:sectPr"]);
  const mark = childNamed(raw, "w:rPr");
  if (mark) {
    const was = raw.slice(mark.innerStart, mark.innerEnd);
    const now = settledRun({ raw: was }, accept).raw ?? "";
    if (now !== was) raw = raw.slice(0, mark.outerStart) + (now && `<w:rPr>${now}</w:rPr>`) + raw.slice(mark.outerEnd);
  }
  return raw === pPr.raw ? pPr : parseParagraphProps(raw);
}

/** Does the paragraph hold a tracked change that can be accepted or rejected? */
export function hasChanges(p: Paragraph): boolean {
  const recorded = (raw = ""): boolean => RECORDS.some((r) => raw.includes(`<${r}`));
  const any = (nodes: Inline[]): boolean =>
    nodes.some((n) => trackOf(n) !== undefined || (n.type === "run" && recorded(n.rPr.raw)) || (n.type === "hyperlink" && any(n.children)));
  return any(p.children) || recorded(p.pPr.raw) || childNamed(p.pPr.markRunProps?.raw ?? "", "w:ins") !== undefined;
}

function settled(p: Paragraph, accept: boolean): Paragraph {
  const drop = accept ? "del" : "ins";
  const children = mapFilterInlines(p.children, (n) => {
    if (trackOf(n)?.type === drop) return null;
    const plain = trackOf(n) ? untrack(n) : n;
    return plain.type === "run" ? { ...plain, rPr: settledRun(plain.rPr, accept) } : plain;
  });
  return { ...p, pPr: settledParagraph(p.pPr, accept), children };
}

/** Accept all tracked changes in the paragraph: keep insertions (as plain runs), drop deletions. */
export const acceptChanges = (p: Paragraph): Paragraph => settled(p, true);

/** Reject all tracked changes in the paragraph: drop insertions, restore deletions (as plain runs). */
export const rejectChanges = (p: Paragraph): Paragraph => settled(p, false);

/** Mark every run as a tracked insertion/deletion (change-mode editing). */
export function markTracked(p: Paragraph, change: TrackChange): Paragraph {
  return mapRuns(p, (r) => ({ ...r, track: change }));
}

/**
 * Convenience: apply a paragraph transform and splice the result back into document.xml at the
 * paragraph's source span. `paragraph` must come from the same parse of `documentXml` (its source
 * offsets must be valid). Returns the new document.xml.
 */
export function applyEdit(documentXml: string, paragraph: Paragraph, transform: (p: Paragraph) => Paragraph): string {
  return patchParagraph(documentXml, transform(paragraph));
}
