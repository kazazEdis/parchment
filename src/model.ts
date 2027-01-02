// The document model — document.xml parsed into an editable tree (ARCHITECTURE.md §3.3).
//
// Per "store raw, resolve late": nodes carry their *direct* (unresolved) pPr/rPr exactly as parsed;
// the render layer composes docDefaults → paragraph style → character style → these direct props.
// Every block records its absolute `source` span (offsets into document.xml) so the serializer can
// rewrite only edited nodes and leave the rest byte-identical (preserve-and-patch, §3.9).
//
// Read-only for now: tracked insertions (w:ins) are unwrapped (accepted), tracked deletions (w:del)
// and range markers (bookmarks, comments) are dropped from the read model — they become first-class
// when the track-changes / comments features land.
import { childElements, childNamed, findElement, getAttr, localName, unescapeXml, type ElementSpan } from "./xml";
import { type ParagraphProps, type RunProps, parseParagraphProps, parseRunProps } from "./props";
import { parseMeasure } from "./units";

export interface SourceSpan {
  start: number;
  end: number;
}

/** A tracked-change wrapper (w:ins / w:del) carrying its revision metadata. */
export interface TrackChange {
  type: "ins" | "del";
  id?: string;
  author?: string;
  date?: string;
  /** The change around this one: text that one person proposed and another deleted. */
  within?: TrackChange;
}

export interface Run {
  type: "run";
  rPr: RunProps;
  /** Run text; tabs become "\t", line breaks and carriage returns "\n", page breaks "\f", column breaks "\v". */
  text: string;
  /** Present when this run sits inside a tracked insertion/deletion (w:ins/w:del). */
  track?: TrackChange;
  /** This run is the result of a PAGE/NUMPAGES field — the paginated view substitutes the live
   *  current-page / total-page number per page (the parsed `text` is the stale cached value). */
  field?: "PAGE" | "NUMPAGES";
  /** Stands in for a field whose value the file does not hold. Shown, never written. */
  placeholder?: boolean;
}

export interface Drawing {
  type: "drawing";
  anchored: boolean;
  /** Relationship id of the image blip (r:embed), resolved to bytes via document.xml.rels. */
  rEmbed?: string;
  widthEmu?: number;
  heightEmu?: number;
  alt?: string;
  /** For an anchored (floating) drawing: horizontal/vertical offset in EMU from its anchor
   *  origin (posOffset). The renderer absolute-positions the image at these offsets relative to
   *  its paragraph; `behindDoc` drawings sit behind the text. align-based anchors → undefined. */
  anchorXEmu?: number;
  anchorYEmu?: number;
  behindDoc?: boolean;
  /** a:srcRect — fraction (0..1) cropped off each edge of the source image before it's scaled into
   *  the extent box. Word uses this to show only a sub-region (e.g. a logo cut from a screenshot). */
  crop?: { l: number; t: number; r: number; b: number };
  /** The run it was read from, for the writer. */
  xml?: string;
  track?: TrackChange;
}

export interface Hyperlink {
  type: "hyperlink";
  /** External target via rels (r:id), or… */
  rId?: string;
  /** …internal bookmark anchor (w:anchor). */
  anchor?: string;
  /** The open tag as written, with attributes that aren't modelled (tooltip, history). */
  openTag?: string;
  children: Inline[];
}

/** A w:footnoteReference marker; the footnote body lives in word/footnotes.xml. */
export interface FootnoteRef {
  type: "footnoteRef";
  id: string;
  /** The run it was read from, for the writer. */
  xml?: string;
  track?: TrackChange;
}

/** An Office Math (OMML) region; the original m:oMath XML is kept verbatim (render-only). */
export interface MathInline {
  type: "math";
  omml: string;
  track?: TrackChange;
}

/**
 * What the model does not carry, kept as written so that an edited paragraph does not lose it: bookmarks, comment
 * anchors, field codes, symbols, older pictures. Not shown, and no character in the paragraph's text.
 * A content control or field is two of them around its content: `edge` says which half this is.
 */
export interface RawInline {
  type: "raw";
  xml: string;
  edge?: "open" | "close";
  track?: TrackChange;
}

export type Inline = Run | Drawing | Hyperlink | FootnoteRef | MathInline | RawInline;

export interface Paragraph {
  type: "paragraph";
  pPr: ParagraphProps;
  children: Inline[];
  /** The open tag as written, where it has attributes. */
  openTag?: string;
  source: SourceSpan;
}

// One table/cell border edge. `val` is the OOXML line style ("single", "none"/"nil", "dashed"…);
// `sz` is in eighths of a point; `color` is a hex RRGGBB or "auto".
export interface BorderSide { val: string; sz: number; color: string }
// A border set as it appears on w:tblBorders (table) or w:tcBorders (cell). insideH/insideV apply
// only to table-level borders (the rules BETWEEN cells).
export interface Borders { top?: BorderSide; left?: BorderSide; bottom?: BorderSide; right?: BorderSide; insideH?: BorderSide; insideV?: BorderSide }

/** Cell margins in twips. A side the file does not give is absent. */
export type CellMargins = Partial<Record<"top" | "right" | "bottom" | "left", number>>;

export interface TableCellProps {
  gridSpan?: number;
  vMerge?: "restart" | "continue";
  width?: { value: number; type: string };
  borders?: Borders;     // w:tcBorders — per-side overrides of the table border
  shd?: string;          // w:shd w:fill — cell background as hex RRGGBB (no "#"); "auto"/none → undefined
  vAlign?: "top" | "center" | "bottom";  // w:vAlign — vertical content alignment
  margins?: CellMargins;  // w:tcMar — space between the cell's edge and its text
}

export interface TableCell {
  props: TableCellProps;
  blocks: Block[];
  source: SourceSpan;
}

export interface TableRow {
  cells: TableCell[];
  isHeader: boolean;
  /** Grid columns left empty before the first cell (w:gridBefore). */
  gridBefore?: number;
  source: SourceSpan;
}

export interface Table {
  type: "table";
  /** Column widths in twips, from w:tblGrid. */
  grid: number[];
  rows: TableRow[];
  borders?: Borders;     // w:tblBorders — table-level edges + insideH/insideV rules (inline)
  cellMargins?: CellMargins;  // w:tblCellMar — default margins of every cell
  styleId?: string;      // w:tblStyle — borders may come from this style (e.g. "TableGrid")
  source: SourceSpan;
}

export type Block = Paragraph | Table;

export interface SectionProps {
  pageSize?: { width: number; height: number; orient?: string };
  margins?: { top?: number; right?: number; bottom?: number; left?: number; header?: number; footer?: number; gutter?: number };
  cols?: { num: number; space?: number };
  headerRefs?: { type: string; rId: string }[];
  footerRefs?: { type: string; rId: string }[];
  titlePage?: boolean;
}

export interface DocumentModel {
  body: Block[];
  section?: SectionProps;
}

const inner = (xml: string, el: ElementSpan): string => xml.slice(el.innerStart, el.innerEnd);

/** Parse the body of document.xml into the document model. */
export function parseDocument(documentXml: string): DocumentModel {
  const bodyEl = findElement(documentXml, "w:body");
  if (!bodyEl) return { body: [] };
  const body = parseBlocks(documentXml, bodyEl.innerStart, bodyEl.innerEnd);
  const sectEl = findElement(documentXml, "w:sectPr", { from: bodyEl.innerStart, to: bodyEl.innerEnd });
  return { body, section: sectEl ? parseSectPr(documentXml, sectEl) : undefined };
}

/** Parse the blocks of any container root (w:hdr / w:ftr / w:body) — used for headers/footers. */
export function parseContainer(xml: string, rootName: string): Block[] {
  const el = findElement(xml, rootName);
  return el ? parseBlocks(xml, el.innerStart, el.innerEnd) : [];
}

function parseBlocks(xml: string, from: number, to: number): Block[] {
  const out: Block[] = [];
  for (const el of unwrapped(xml, from, to)) {
    const ln = localName(el.name);
    if (ln === "p") out.push(parseParagraph(xml, el));
    else if (ln === "tbl") out.push(parseTable(xml, el));
    // sectPr (handled separately), bookmarkStart/End → skipped in v1
  }
  return out;
}

function parseParagraph(xml: string, el: ElementSpan): Paragraph {
  const pPrEl = childNamed(xml, "w:pPr", el.innerStart, el.innerEnd);
  const pPr = pPrEl ? parseParagraphProps(inner(xml, pPrEl)) : {};
  return {
    type: "paragraph",
    pPr,
    children: parseInlines(xml, el.innerStart, el.innerEnd),
    ...(/\s/.test(el.openTag) ? { openTag: el.openTag.replace(/\s*\/?>$/, ">") } : {}),
    source: { start: el.outerStart, end: el.outerEnd },
  };
}

function trackOf(el: ElementSpan, type: "ins" | "del"): TrackChange {
  return { type, id: getAttr(el.openTag, "w:id"), author: getAttr(el.openTag, "w:author"), date: getAttr(el.openTag, "w:date") };
}

// Classify a field instruction string → the field kind we substitute live (else undefined).
function fieldKind(instr: string): "PAGE" | "NUMPAGES" | undefined {
  return /NUMPAGES/i.test(instr) ? "NUMPAGES" : /\bPAGE\b/i.test(instr) ? "PAGE" : undefined;
}

// Complex-field state (spans sibling runs): begin → instrText → separate → RESULT runs → end.
interface FieldState {
  instr: string | null;   // accumulated instruction while inside a field, else null
  start: number;          // where the field's own inlines begin
  inResult: boolean;      // true between `separate` and `end` (the displayed value)
}

// Word works these out again by itself.
const NOT_KEPT = new Set(["pPr", "proofErr"]);

function parseInlines(xml: string, from: number, to: number, track?: TrackChange): Inline[] {
  const out: Inline[] = [];
  const field: FieldState = { instr: null, start: 0, inResult: false };
  const raw = (start: number, end: number, edge?: RawInline["edge"]): void => {
    out.push({ type: "raw", xml: xml.slice(start, end), ...(edge ? { edge } : {}) });
  };
  for (const el of childElements(xml, from, to)) {
    const ln = localName(el.name);
    if (ln === "r") parseRunInto(xml, el, out, field, track);
    else if (ln === "hyperlink") {
      out.push({
        type: "hyperlink",
        rId: getAttr(el.openTag, "r:id"),
        anchor: getAttr(el.openTag, "w:anchor"),
        openTag: el.openTag,
        children: parseInlines(xml, el.innerStart, el.innerEnd, track),
      });
    } else if (ln === "ins" || ln === "del") {
      // Tracked change: tag the contained runs with the revision metadata.
      for (const c of parseInlines(xml, el.innerStart, el.innerEnd, { ...trackOf(el, ln), ...(track ? { within: track } : {}) })) out.push(c);
    } else if (!el.selfClosing && (ln === "smartTag" || ln === "sdt" || ln === "fldSimple")) {
      // Unwrap wrappers + simple fields → their runs render as content, between the wrapper's two halves. A simple
      // PAGE/NUMPAGES field tags its result runs so the paginated view substitutes live numbers.
      const content = ln === "sdt" ? childNamed(xml, "w:sdtContent", el.innerStart, el.innerEnd) : el;
      if (!content || content.selfClosing) { raw(el.outerStart, el.outerEnd); continue; }
      const kids = parseInlines(xml, content.innerStart, content.innerEnd, track);
      const fk = ln === "fldSimple" ? fieldKind(getAttr(el.openTag, "w:instr") ?? "") : undefined;
      if (fk) for (const c of kids) if (c.type === "run") c.field = fk;
      raw(el.outerStart, content.innerStart, "open");
      for (const c of kids) out.push(c);
      raw(content.innerEnd, el.outerEnd, "close");
    } else if (ln === "oMath") {
      out.push({ type: "math", omml: xml.slice(el.outerStart, el.outerEnd), ...(track ? { track } : {}) });
    } else if (!NOT_KEPT.has(ln)) raw(el.outerStart, el.outerEnd);
  }
  return out;
}

const BREAKS: Record<string, string> = { page: "\f", column: "\v" };
const CHARACTERS: Record<string, string> = { tab: "\t", cr: "\n", noBreakHyphen: "\u2011", softHyphen: "\u00AD" };

function parseRunInto(xml: string, el: ElementSpan, out: Inline[], field: FieldState, track?: TrackChange): void {
  const rPrEl = childNamed(xml, "w:rPr", el.innerStart, el.innerEnd);
  const rPr = rPrEl ? parseRunProps(inner(xml, rPrEl)) : {};
  const rPrXml = rPrEl ? xml.slice(rPrEl.outerStart, rPrEl.outerEnd) : "";
  const tracked = track ? { track } : {};
  const runWith = (c: ElementSpan): string => `<w:r>${rPrXml}${xml.slice(c.outerStart, c.outerEnd)}</w:r>`;
  const before = out.length;
  let buf = "";
  const flush = (): void => {
    const kind = field.inResult && field.instr ? fieldKind(field.instr) : undefined;
    if (buf) out.push({ type: "run", rPr, text: buf, ...tracked, ...(kind ? { field: kind } : {}) });
    buf = "";
  };
  const raw = (c: ElementSpan, edge?: RawInline["edge"]): void => {
    flush();
    out.push({ type: "raw", xml: runWith(c), ...(edge ? { edge } : {}), ...tracked });
  };
  for (const c of childElements(xml, el.innerStart, el.innerEnd)) {
    const ln = localName(c.name);
    if (ln === "t" || ln === "delText") buf += unescapeXml(inner(xml, c)); // delText: deleted run's text
    else if (ln === "br" && getAttr(c.openTag, "w:clear")) raw(c); // beside a floating picture
    else if (ln === "br") buf += BREAKS[getAttr(c.openTag, "w:type") ?? ""] ?? "\n";
    else if (CHARACTERS[ln]) buf += CHARACTERS[ln];
    else if (ln === "drawing") { flush(); out.push({ ...parseDrawing(xml, c), xml: runWith(c), ...tracked }); }
    else if (ln === "footnoteReference") { flush(); out.push({ type: "footnoteRef", id: getAttr(c.openTag, "w:id") ?? "", xml: runWith(c), ...tracked }); }
    else if (ln === "fldChar") {
      const type = getAttr(c.openTag, "w:fldCharType");
      if (type === "begin") {
        raw(c, "open");
        Object.assign(field, { instr: "", inResult: false, start: out.length });
      } else if (type === "separate") { raw(c); field.inResult = true; }
      else {
        flush();
        // A file that was never opened in Word has no cached value (the `docx` library writes none).
        // Word works the number out, so stand in a run that the paginated view can fill.
        const kind = fieldKind(field.instr ?? "");
        const hasResult = out.slice(field.start).some((r) => r.type === "run" && r.field);
        if (kind && !hasResult) out.push({ type: "run", rPr, text: "1", field: kind, placeholder: true, ...tracked });
        raw(c, "close");
        Object.assign(field, { instr: null, inResult: false });
      }
    } else if (ln === "instrText") {
      if (field.instr !== null) field.instr += inner(xml, c);
      raw(c);
    } else if (ln !== "rPr" && ln !== "lastRenderedPageBreak") raw(c);
  }
  flush();
  // An empty run says how text typed there is to look.
  if (out.length === before && rPrEl) out.push({ type: "run", rPr, text: "", ...tracked });
}

// a:srcRect l/t/r/b are ST_Percentage (100000 = 100%) cropped off each edge. Returns fractions, or
// undefined when there's no crop (all edges 0 / element absent).
function parseSrcRect(body: string): Drawing["crop"] {
  const sr = findElement(body, "a:srcRect");
  if (!sr) return undefined;
  const f = (a: string): number => (parseFloat(getAttr(sr.openTag, a) ?? "0") || 0) / 100000;
  const c = { l: f("l"), t: f("t"), r: f("r"), b: f("b") };
  return c.l || c.t || c.r || c.b ? c : undefined;
}

function parseDrawing(xml: string, el: ElementSpan): Drawing {
  const body = inner(xml, el);
  const extent = findElement(body, "wp:extent");
  const blip = findElement(body, "a:blip");
  const docPr = findElement(body, "wp:docPr");
  const anchor = findElement(body, "wp:anchor");
  // Anchored (floating) drawing: capture its posOffset (EMU) so the renderer can place it. Only
  // the posOffset form is handled (the common case for header/footer logos); align-based stays undefined.
  let anchorXEmu: number | undefined, anchorYEmu: number | undefined, behindDoc: boolean | undefined;
  if (anchor) {
    behindDoc = getAttr(anchor.openTag, "behindDoc") === "1";
    const offOf = (which: string): number | undefined => {
      const pos = findElement(body, which);
      if (!pos) return undefined;
      const sub = inner(body, pos);
      const o = findElement(sub, "wp:posOffset");
      return o ? parseMeasure(inner(sub, o).trim()) : undefined;
    };
    anchorXEmu = offOf("wp:positionH");
    anchorYEmu = offOf("wp:positionV");
  }
  return {
    type: "drawing",
    anchored: anchor !== undefined,
    rEmbed: blip ? getAttr(blip.openTag, "r:embed") : undefined,
    widthEmu: extent ? parseMeasure(getAttr(extent.openTag, "cx")) : undefined,
    heightEmu: extent ? parseMeasure(getAttr(extent.openTag, "cy")) : undefined,
    alt: docPr ? (getAttr(docPr.openTag, "descr") ?? getAttr(docPr.openTag, "name")) : undefined,
    anchorXEmu, anchorYEmu, behindDoc,
    crop: parseSrcRect(body),
  };
}

// Parse a w:tblBorders / w:tcBorders container (inside the given properties element) into a typed
// Borders set. Returns undefined when the container is absent or empty.
function parseBorders(xml: string, prEl: ElementSpan, container: "w:tblBorders" | "w:tcBorders"): Borders | undefined {
  const c = findElement(xml, container, { from: prEl.innerStart, to: prEl.innerEnd });
  if (!c) return undefined;
  const b: Borders = {};
  for (const side of childElements(xml, c.innerStart, c.innerEnd)) {
    const ln = localName(side.name);
    if (ln === "top" || ln === "left" || ln === "bottom" || ln === "right" || ln === "insideH" || ln === "insideV") {
      (b as Record<string, BorderSide>)[ln] = {
        val: getAttr(side.openTag, "w:val") ?? "single",
        sz: parseMeasure(getAttr(side.openTag, "w:sz"), 0),
        color: getAttr(side.openTag, "w:color") ?? "auto",
      };
    }
  }
  return Object.keys(b).length ? b : undefined;
}

/** Parse w:tcMar / w:tblCellMar. Word counts only widths in twips (dxa) here. */
function parseCellMargins(xml: string, prEl: ElementSpan, container: "w:tcMar" | "w:tblCellMar"): CellMargins | undefined {
  const c = findElement(xml, container, { from: prEl.innerStart, to: prEl.innerEnd });
  if (!c) return undefined;
  const margins: CellMargins = {};
  for (const el of childElements(xml, c.innerStart, c.innerEnd)) {
    const name = localName(el.name);
    const side = name === "start" ? "left" : name === "end" ? "right" : name;
    if (side !== "top" && side !== "right" && side !== "bottom" && side !== "left") continue;
    if ((getAttr(el.openTag, "w:type") ?? "dxa") === "dxa") margins[side] = Math.max(0, parseMeasure(getAttr(el.openTag, "w:w"), 0));
  }
  return Object.keys(margins).length ? margins : undefined;
}

/** The direct children, with those inside a content control in its place. */
function unwrapped(xml: string, from: number, to: number): ElementSpan[] {
  return childElements(xml, from, to).flatMap((el) => {
    if (localName(el.name) !== "sdt") return [el];
    const content = childNamed(xml, "w:sdtContent", el.innerStart, el.innerEnd);
    return content ? unwrapped(xml, content.innerStart, content.innerEnd) : [];
  });
}

function parseTable(xml: string, el: ElementSpan): Table {
  const grid: number[] = [];
  const gridEl = childNamed(xml, "w:tblGrid", el.innerStart, el.innerEnd);
  if (gridEl) {
    for (const gc of childElements(xml, gridEl.innerStart, gridEl.innerEnd)) {
      if (localName(gc.name) === "gridCol") grid.push(parseMeasure(getAttr(gc.openTag, "w:w")));
    }
  }
  // Table-level borders live in w:tblPr. Scope the search to tblPr so a cell's w:tcBorders
  // (which also sit under this w:tbl) can't be mistaken for the table's.
  let borders: Borders | undefined;
  let styleId: string | undefined;
  let cellMargins: CellMargins | undefined;
  const tblPr = childNamed(xml, "w:tblPr", el.innerStart, el.innerEnd);
  if (tblPr) {
    borders = parseBorders(xml, tblPr, "w:tblBorders");
    cellMargins = parseCellMargins(xml, tblPr, "w:tblCellMar");
    const ts = findElement(xml, "w:tblStyle", { from: tblPr.innerStart, to: tblPr.innerEnd });
    if (ts) styleId = getAttr(ts.openTag, "w:val") ?? undefined;
  }
  const rows: TableRow[] = [];
  for (const tr of unwrapped(xml, el.innerStart, el.innerEnd)) {
    if (localName(tr.name) === "tr") rows.push(parseRow(xml, tr));
  }
  return { type: "table", grid, rows, borders, styleId, cellMargins, source: { start: el.outerStart, end: el.outerEnd } };
}

function parseRow(xml: string, el: ElementSpan): TableRow {
  const trPr = childNamed(xml, "w:trPr", el.innerStart, el.innerEnd);
  const isHeader = trPr ? findElement(xml, "w:tblHeader", { from: trPr.innerStart, to: trPr.innerEnd }) !== undefined : false;
  const cells: TableCell[] = [];
  for (const tc of unwrapped(xml, el.innerStart, el.innerEnd)) {
    if (localName(tc.name) === "tc") cells.push(parseCell(xml, tc));
  }
  const gb = trPr && findElement(xml, "w:gridBefore", { from: trPr.innerStart, to: trPr.innerEnd });
  const gridBefore = gb ? parseMeasure(getAttr(gb.openTag, "w:val")) : 0;
  return { cells, isHeader, ...(gridBefore ? { gridBefore } : {}), source: { start: el.outerStart, end: el.outerEnd } };
}

function parseCell(xml: string, el: ElementSpan): TableCell {
  const props: TableCellProps = {};
  const tcPr = childNamed(xml, "w:tcPr", el.innerStart, el.innerEnd);
  if (tcPr) {
    const gs = findElement(xml, "w:gridSpan", { from: tcPr.innerStart, to: tcPr.innerEnd });
    if (gs) props.gridSpan = parseMeasure(getAttr(gs.openTag, "w:val"), 1);
    const vm = findElement(xml, "w:vMerge", { from: tcPr.innerStart, to: tcPr.innerEnd });
    if (vm) props.vMerge = getAttr(vm.openTag, "w:val") === "restart" ? "restart" : "continue";
    const tcW = findElement(xml, "w:tcW", { from: tcPr.innerStart, to: tcPr.innerEnd });
    if (tcW) props.width = { value: parseMeasure(getAttr(tcW.openTag, "w:w")), type: getAttr(tcW.openTag, "w:type") ?? "dxa" };
    props.borders = parseBorders(xml, tcPr, "w:tcBorders");
    props.margins = parseCellMargins(xml, tcPr, "w:tcMar");
    const shd = findElement(xml, "w:shd", { from: tcPr.innerStart, to: tcPr.innerEnd });
    if (shd) {
      const fill = getAttr(shd.openTag, "w:fill");
      if (fill && fill.toLowerCase() !== "auto" && /^[0-9a-f]{6}$/i.test(fill)) props.shd = fill;
    }
    const va = findElement(xml, "w:vAlign", { from: tcPr.innerStart, to: tcPr.innerEnd });
    if (va) {
      const v = getAttr(va.openTag, "w:val");
      if (v === "center" || v === "bottom" || v === "top") props.vAlign = v;
    }
  }
  return { props, blocks: parseBlocks(xml, el.innerStart, el.innerEnd), source: { start: el.outerStart, end: el.outerEnd } };
}

function parseSectPr(xml: string, el: ElementSpan): SectionProps {
  const s: SectionProps = {};
  const at = (name: string): ElementSpan | undefined => findElement(xml, name, { from: el.innerStart, to: el.innerEnd });

  const pgSz = at("w:pgSz");
  if (pgSz) {
    s.pageSize = {
      width: parseMeasure(getAttr(pgSz.openTag, "w:w")),
      height: parseMeasure(getAttr(pgSz.openTag, "w:h")),
      orient: getAttr(pgSz.openTag, "w:orient"),
    };
  }

  const pgMar = at("w:pgMar");
  if (pgMar) {
    const m = (a: string): number | undefined => {
      const v = getAttr(pgMar.openTag, a);
      return v !== undefined ? parseMeasure(v) : undefined;
    };
    s.margins = { top: m("w:top"), right: m("w:right"), bottom: m("w:bottom"), left: m("w:left"), header: m("w:header"), footer: m("w:footer"), gutter: m("w:gutter") };
  }

  const cols = at("w:cols");
  if (cols) {
    s.cols = { num: parseMeasure(getAttr(cols.openTag, "w:num"), 1), space: getAttr(cols.openTag, "w:space") !== undefined ? parseMeasure(getAttr(cols.openTag, "w:space")) : undefined };
  }

  const headerRefs: { type: string; rId: string }[] = [];
  const footerRefs: { type: string; rId: string }[] = [];
  for (const ref of childElements(xml, el.innerStart, el.innerEnd)) {
    const ln = localName(ref.name);
    const rId = getAttr(ref.openTag, "r:id");
    if (!rId) continue;
    if (ln === "headerReference") headerRefs.push({ type: getAttr(ref.openTag, "w:type") ?? "default", rId });
    else if (ln === "footerReference") footerRefs.push({ type: getAttr(ref.openTag, "w:type") ?? "default", rId });
  }
  if (headerRefs.length) s.headerRefs = headerRefs;
  if (footerRefs.length) s.footerRefs = footerRefs;

  if (at("w:titlePg")) s.titlePage = true;
  return s;
}

// ── convenience accessors ─────────────────────────────────────────────────────────────────────

/** Flatten a paragraph's inline text (runs + hyperlink runs). */
export function paragraphText(p: Paragraph): string {
  const walk = (nodes: Inline[]): string =>
    nodes.map((n) => (n.type === "run" ? n.text : n.type === "hyperlink" ? walk(n.children) : "")).join("");
  return walk(p.children);
}

/** All paragraph text in the body, in order (descends into tables). */
export function documentText(model: DocumentModel): string {
  const fromBlocks = (blocks: Block[]): string[] =>
    blocks.flatMap((b) =>
      b.type === "paragraph"
        ? [paragraphText(b)]
        : b.rows.flatMap((r) => r.cells.flatMap((c) => fromBlocks(c.blocks))),
    );
  return fromBlocks(model.body).join("\n");
}
