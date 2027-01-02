// Editing operations (ARCHITECTURE.md §3, step 7). Pure model→model transforms over a Paragraph;
// compose with serialize.patchParagraph to write the edit back into document.xml at the paragraph's
// source span (preserve-and-patch). Keeping edits pure + node-level makes them trivially testable and
// keeps the interactive UI a thin dispatcher over these functions.
import type { Paragraph, Run, Inline, RawInline, TrackChange } from "./model";
import type { RunProps, ParagraphProps } from "./props";
import { mergeParagraphProps, parseParagraphProps, parseRunProps } from "./props";
import { childElements, childNamed } from "./xml";
import { diffWords } from "./words";
import { emitParagraphProps, emitRunProps, patchParagraph } from "./serialize";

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
  const inTheWay = line.atoms.filter(({ node }) => !isInvisible(node) && !isEmptyRun(node)).map(({ at }) => at);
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
const isText = (n: Inline): n is Run => n.type === "run" && !n.placeholder && n.text !== "";
const isEmptyRun = (n: Inline): n is Run => n.type === "run" && !n.placeholder && n.text === "";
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
export const isEditable = (p: Paragraph): boolean => p.children.every((n) => isText(n) || isEmptyRun(n) || isInvisible(n));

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

/** The pairs of halves of fields and content controls, as indexes into the atoms. */
function pairsOf({ atoms }: Line): [open: number, close: number][] {
  const pairs: [number, number][] = [];
  const open: number[] = [];
  atoms.forEach(({ node }, i) => {
    if (node.type !== "raw") return;
    if (node.edge === "open") open.push(i);
    else if (node.edge === "close" && open.length) pairs.push([open.pop()!, i]);
  });
  return pairs;
}

const FIELD_CODE = /<w:(fldChar|instrText|delInstrText)\b/;
const isCode = (n: Inline): boolean => n.type === "raw" && FIELD_CODE.test(n.xml);

/** The number of atoms that stand before the place `at`: whatever ends there, and nothing from the beginning of a field on. */
function placeOf(line: Line, at: number): number {
  let place = line.atoms.findIndex((a) => a.at > at || (a.at === at && isOpen(a)));
  if (place === -1) place = line.atoms.length;
  for (const [open, close] of pairsOf(line)) if (line.atoms[open].at < at && line.atoms[close].at === at) place = Math.max(place, close + 1);
  return place;
}

/** Takes both halves of the chosen pairs away, and the codes of a field with them, so that their content is plain text. A
 *  half left alone in a paragraph makes a file that Word can't open. */
function opened(line: Line, isChosen: (pair: [number, number]) => boolean): Line {
  const pairs = pairsOf(line);
  const gone = new Set<number>();
  for (const [open, close] of pairs.filter(isChosen)) {
    const isOwn = (i: number): boolean => !pairs.some(([o, c]) => o > open && c < close && o <= i && i <= c);
    for (let i = open; i <= close; i++) if (i === open || i === close || (isCode(line.atoms[i].node) && isOwn(i))) gone.add(i);
  }
  return gone.size ? { ...line, atoms: line.atoms.filter((_, i) => !gone.has(i)) } : line;
}

/** The two halves. */
function cut(whole: Line, at: number): [Line, Line] {
  const around = placeOf(whole, at);
  const line = opened(whole, ([open, close]) => open < around && around <= close);
  const place = placeOf(line, at);
  return [
    { cells: line.cells.slice(0, at), atoms: line.atoms.slice(0, place) },
    { cells: line.cells.slice(at), atoms: line.atoms.slice(place).map((a) => ({ ...a, at: a.at - at })) },
  ];
}

const clampRange = (line: Line, start: number, end: number): [number, number] => {
  const e = clamp(end, 0, line.cells.length);
  return [clamp(start, 0, e), e];
};

/** Put marks that stand for no text (of a comment, a bookmark) at both ends of [start, end). Null if it isn't editable. */
export function markRange(p: Paragraph, start: number, end: number, before: Inline[], after: Inline[]): Paragraph | null {
  const line = flattenChars(p);
  if (!line) return null;
  const [s, e] = clampRange(line, start, end);
  const [first, last] = [placeOf(line, s), placeOf(line, e)];
  const at = (pos: number, nodes: Inline[]): Line["atoms"] => nodes.map((node) => ({ at: pos, node }));
  const atoms = [...line.atoms.slice(0, first), ...at(s, before), ...line.atoms.slice(first, last), ...at(e, after), ...line.atoms.slice(last)];
  return { ...p, children: toInlines({ ...line, atoms }) };
}

/** Put the content of [start, end) into one element. A field or control that the range has only a part of becomes text;
 *  one around the whole range stays around it. Null if it isn't editable. */
export function wrapRange(p: Paragraph, start: number, end: number, wrap: (content: Inline[]) => Inline): Paragraph | null {
  const whole = flattenChars(p);
  if (!whole) return null;
  const [s, e] = clampRange(whole, start, end);
  const places = (line: Line): [number, number] => {
    let last = placeOf(line, e);
    let first = placeOf(line, s);
    // What began before the range and ends with it is around it.
    for (const [open, close] of pairsOf(line)) if (open < first && line.atoms[close].at === e) last = Math.min(last, Math.max(first, close));
    // What begins here and ends after the range is around it.
    for (const [open, close] of pairsOf(line).sort(([a], [b]) => a - b)) {
      if (open !== first || line.atoms[open].at !== s || close < last) continue;
      first++;
      while (isCode(line.atoms[open].node) && first < last && isCode(line.atoms[first].node) && !isOpen(line.atoms[first])) first++;
    }
    return [first, last];
  };
  const [from, to] = places(whole);
  const line = opened(whole, ([open, close]) => (open < from && from <= close) !== (open < to && to <= close));
  const [first, last] = places(line);
  const inside = toInlines({ cells: line.cells.slice(s, e), atoms: line.atoms.slice(first, last).map((a) => ({ ...a, at: a.at - s })) });
  return {
    ...p,
    children: [
      ...toInlines({ cells: line.cells.slice(0, s), atoms: line.atoms.slice(0, first) }),
      wrap(inside),
      ...toInlines({ cells: line.cells.slice(e), atoms: line.atoms.slice(last).map((a) => ({ ...a, at: a.at - e })) }),
    ],
  };
}

/**
 * What a person typed: `typed` are the runs as they now stand in the editor, without what isn't shown there. That is put
 * back into its place. With `meta`, the difference is recorded as tracked changes. The same paragraph comes back if
 * nothing changed.
 */
export const withTypedRuns = (p: Paragraph, typed: Run[], meta?: Omit<TrackChange, "type">): Paragraph => recorded(p, typed, meta).paragraph;

/** As withTypedRuns, with where the characters [start, end) of `typed` are now: a recorded deletion stays in the text. */
export function recorded(p: Paragraph, typed: Run[], meta?: Omit<TrackChange, "type">): { paragraph: Paragraph; rangeOf: (start: number, end: number) => [number, number] } {
  const old = flattenChars(p);
  const next = flatten(typed).cells;
  const text = next.map(({ ch }) => ch).join("");
  if (!old || (text === textOfLine(old) && next.every((c, i) => c.rPr === old.cells[i].rPr && c.track === old.cells[i].track))) {
    return { paragraph: p, rangeOf: (start, end) => [start, end] };
  }
  const ins: TrackChange | undefined = meta && { type: "ins", ...meta };
  const del: TrackChange | undefined = meta && { type: "del", ...meta };
  // A person's own proposal is simply gone again when they delete it; that of another stays, as proposed and deleted.
  const struck = new Map<TrackChange | undefined, TrackChange>();
  const isOwn = (c: CharCell): boolean => c.track?.type === "ins" && c.track.author === meta?.author;
  const strike = (c: CharCell): CharCell => {
    if (c.track?.type === "del") return c;
    if (!struck.has(c.track)) struck.set(c.track, c.track ? { ...del!, within: c.track } : del!);
    return { ...c, track: struck.get(c.track) };
  };
  const places: number[] = []; // of each character in `next`
  let line = old;
  let at = 0; // in `line`
  let was = 0; // in `old`
  for (const part of diffWords(textOfLine(old), text)) {
    const from = places.length;
    if (part.type === "same") {
      const now = next.slice(from, from + part.length).map((c, k) => ({ ...c, track: old.cells[was + k].track, field: old.cells[was + k].field }));
      line = { ...line, cells: line.cells.slice(0, at).concat(now, line.cells.slice(at + part.length)) };
      for (let k = 0; k < part.length; k++) places.push(at++);
      was += part.length;
      continue;
    }
    const fresh = next.slice(from, from + part.added).map((c) => ({ ...c, field: undefined, track: ins ?? (c.track?.type === "del" ? undefined : c.track) }));
    let end = at + part.removed;
    if (!del || line.cells.slice(at, end).every(isOwn)) line = splice(line, at, end, fresh);
    else {
      // Struck where it stands, so that a field or bookmark around it stays around it. The new text follows the last of it.
      for (let k = end - 1; k >= at; k--) if (isOwn(line.cells[k])) { line = splice(line, k, k + 1, []); end--; }
      const kept = line.cells.slice(at, end).map(strike);
      line = { ...line, cells: line.cells.slice(0, at).concat(kept, line.cells.slice(end)) };
      line = splice(line, end - 1, end, [kept[kept.length - 1], ...fresh]);
      at = end;
    }
    for (let k = 0; k < part.added; k++) places.push(at++);
    was += part.removed;
  }
  const children = toInlines(line);
  // A paragraph without text keeps the look for what is typed next in its mark, as Word does.
  const emptied = old.cells.length > 0 && line.cells.length === 0;
  const total = line.cells.length;
  return {
    paragraph: { ...p, children, ...(emptied ? { pPr: { ...p.pPr, markRunProps: markLike(p.pPr.markRunProps, old.cells[0].rPr) } } : {}) },
    rangeOf: (start, end) => (start < end ? [places[start] ?? total, (places[end - 1] ?? total - 1) + 1] : Array(2).fill(start > 0 ? (places[start - 1] ?? total - 1) + 1 : 0) as [number, number]),
  };
}

const MARK_RECORDS = ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"];

/** The properties of a paragraph mark that looks like this text. The record of its own changes stays. */
function markLike(mark: RunProps | undefined, rPr: RunProps): RunProps {
  const look = lookOf(rPr);
  const records = childElements(mark?.raw ?? "").filter((el) => MARK_RECORDS.includes(el.name));
  if (!records.length) return look;
  const xml = (el: { outerStart: number; outerEnd: number }): string => mark!.raw!.slice(el.outerStart, el.outerEnd);
  const isLast = (name: string): boolean => name === "w:rPrChange";
  const own = look.raw ?? innerOf(emitRunProps(look));
  return parseRunProps(records.filter((el) => !isLast(el.name)).map(xml).join("") + own + records.filter((el) => isLast(el.name)).map(xml).join(""));
}

/** A look without the record of its changes. */
const lookOf = (rPr: RunProps): RunProps => (rPr.raw ? { ...rPr, raw: without(rPr.raw, MARK_RECORDS) } : rPr);

/** How text typed at `offset` looks: like the text before it, else after it, else as the paragraph's mark says. */
export function lookAt(p: Paragraph, offset: number): RunProps {
  const { cells } = flatten(p.children);
  return lookOf((cells[offset - 1] ?? cells[offset] ?? p.children.find(isEmptyRun))?.rPr ?? p.pPr.markRunProps ?? {});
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
  const raw = a.pPr.raw ?? innerOf(emitParagraphProps(a.pPr));
  const change = childNamed(raw, "w:pPrChange");
  const at = change ? change.outerStart : raw.length;
  const withSection = without(raw.slice(0, at), ["w:sectPr"]) + b.pPr.raw!.slice(section.outerStart, section.outerEnd) + raw.slice(at);
  return { ...a, pPr: { ...a.pPr, raw: withSection }, children: [...a.children, ...b.children] };
}

const innerOf = (xml: string): string => xml.replace(/^<w:[rp]Pr>|<\/w:[rp]Pr>$/g, "");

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
  const was = old ? inner.slice(old.innerStart, old.innerEnd) : "";
  return record === "w:rPrChange" ? stays + was : was + stays; // what a mark keeps stands first, what a paragraph keeps last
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
  const isGone = (t?: TrackChange): boolean => t !== undefined && (t.type === drop || isGone(t.within));
  const children = mapFilterInlines(p.children, (n) => {
    if (isGone(trackOf(n))) return null;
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
