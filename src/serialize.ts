// Preserve-and-patch writer (ARCHITECTURE.md §3.9). The fidelity contract on write: rewrite ONLY
// the nodes the user edited, splicing fresh XML into the original document.xml at each node's
// recorded source span, so every untouched byte survives. We never re-serialise the whole part.
//
// The model is sparse, so an edited paragraph is written from two sources: the model for what it
// carries, and the raw XML kept beside it for what it doesn't (RunProps.raw, ParagraphProps.raw,
// RawInline). A property element is written anew only when its modelled value changed.
import { childElements, escapeXmlText, escapeXmlAttr } from "./xml";
import { pointsToHalfPoints } from "./units";
import { parseParagraphProps, parseRunProps, type RunProps, type ParagraphProps } from "./props";
import type { Paragraph, Run, Inline, SourceSpan, TrackChange } from "./model";

type Parts = [name: string, xml: string][];

// The order that the schema prescribes. Word can refuse a file with another one.
// The first four stand only in the properties of a paragraph mark.
const RUN_ORDER = "ins del moveFrom moveTo rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split(" ");
const PARAGRAPH_ORDER = "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split(" ");

/** The properties as they were written, with only the changed elements replaced. */
function merged(raw: string, now: Parts, before: Parts, order: string[]): string {
  const was = new Map(before);
  const is = new Map(now);
  const changed = (name: string): boolean => was.get(name) !== is.get(name);
  if (![...was.keys(), ...is.keys()].some(changed)) return raw;
  const kept: Parts = childElements(raw).filter((el) => !changed(el.name)).map((el) => [el.name, raw.slice(el.outerStart, el.outerEnd)]);
  const rank = ([name]: Parts[number]): number => {
    const at = order.indexOf(name.replace(/^w:/, ""));
    return at === -1 ? order.length - 1.5 : at;   // an extension (w14:…) stands before the record of changes
  };
  return [...kept, ...now.filter(([name]) => changed(name))].sort((a, b) => rank(a) - rank(b)).map(([, xml]) => xml).join("");
}

const wrapped = (tag: string, inner: string): string => (inner ? `<${tag}>${inner}</${tag}>` : "");

// ── run properties → <w:rPr> ────────────────────────────────────────────────────────────────────
const toggleEl = (tag: string, on: boolean): string => (on ? `<${tag}/>` : `<${tag} w:val="false"/>`);

function runParts(p: RunProps): Parts {
  const parts: Parts = [];
  if (p.styleId !== undefined) parts.push(["w:rStyle", `<w:rStyle w:val="${escapeXmlAttr(p.styleId)}"/>`]);
  if (p.fonts) {
    const a: string[] = [];
    if (p.fonts.ascii) a.push(`w:ascii="${escapeXmlAttr(p.fonts.ascii)}"`);
    if (p.fonts.hAnsi) a.push(`w:hAnsi="${escapeXmlAttr(p.fonts.hAnsi)}"`);
    if (p.fonts.eastAsia) a.push(`w:eastAsia="${escapeXmlAttr(p.fonts.eastAsia)}"`);
    if (p.fonts.cs) a.push(`w:cs="${escapeXmlAttr(p.fonts.cs)}"`);
    if (p.fonts.asciiTheme) a.push(`w:asciiTheme="${escapeXmlAttr(p.fonts.asciiTheme)}"`);
    if (p.fonts.hAnsiTheme) a.push(`w:hAnsiTheme="${escapeXmlAttr(p.fonts.hAnsiTheme)}"`);
    if (a.length) parts.push(["w:rFonts", `<w:rFonts ${a.join(" ")}/>`]);
  }
  if (p.bold !== undefined) parts.push(["w:b", toggleEl("w:b", p.bold)]);
  if (p.italic !== undefined) parts.push(["w:i", toggleEl("w:i", p.italic)]);
  if (p.caps !== undefined) parts.push(["w:caps", toggleEl("w:caps", p.caps)]);
  if (p.smallCaps !== undefined) parts.push(["w:smallCaps", toggleEl("w:smallCaps", p.smallCaps)]);
  if (p.strike !== undefined) parts.push(["w:strike", toggleEl("w:strike", p.strike)]);
  if (p.color !== undefined) parts.push(["w:color", `<w:color w:val="${escapeXmlAttr(p.color)}"/>`]);
  if (p.fontSize !== undefined) parts.push(["w:sz", `<w:sz w:val="${pointsToHalfPoints(p.fontSize)}"/>`]);
  if (p.highlight !== undefined) parts.push(["w:highlight", `<w:highlight w:val="${escapeXmlAttr(p.highlight)}"/>`]);
  if (p.underline !== undefined) parts.push(["w:u", `<w:u w:val="${escapeXmlAttr(p.underline)}"/>`]);
  if (p.shading !== undefined) parts.push(["w:shd", `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(p.shading)}"/>`]);
  if (p.vertAlign !== undefined) parts.push(["w:vertAlign", `<w:vertAlign w:val="${p.vertAlign}"/>`]);
  return parts;
}

const joined = (parts: Parts): string => parts.map(([, xml]) => xml).join("");

export function emitRunProps(p: RunProps): string {
  return wrapped("w:rPr", p.raw === undefined ? joined(runParts(p)) : merged(p.raw, runParts(p), runParts(parseRunProps(p.raw)), RUN_ORDER));
}

// ── paragraph properties → <w:pPr> ──────────────────────────────────────────────────────────────
function paragraphParts(p: ParagraphProps): Parts {
  const parts: Parts = [];
  if (p.styleId !== undefined) parts.push(["w:pStyle", `<w:pStyle w:val="${escapeXmlAttr(p.styleId)}"/>`]);
  if (p.keepNext) parts.push(["w:keepNext", `<w:keepNext/>`]);
  if (p.keepLines) parts.push(["w:keepLines", `<w:keepLines/>`]);
  if (p.pageBreakBefore) parts.push(["w:pageBreakBefore", `<w:pageBreakBefore/>`]);
  if (p.numbering) parts.push(["w:numPr", `<w:numPr><w:ilvl w:val="${p.numbering.level}"/><w:numId w:val="${p.numbering.numId}"/></w:numPr>`]);
  if (p.shading !== undefined) parts.push(["w:shd", `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(p.shading)}"/>`]);
  if (p.spacing) {
    const a: string[] = [];
    if (p.spacing.before !== undefined) a.push(`w:before="${p.spacing.before}"`);
    if (p.spacing.after !== undefined) a.push(`w:after="${p.spacing.after}"`);
    if (p.spacing.line !== undefined) a.push(`w:line="${p.spacing.line}"`);
    if (p.spacing.lineRule !== undefined) a.push(`w:lineRule="${escapeXmlAttr(p.spacing.lineRule)}"`);
    if (a.length) parts.push(["w:spacing", `<w:spacing ${a.join(" ")}/>`]);
  }
  if (p.indent) {
    const a: string[] = [];
    if (p.indent.left !== undefined) a.push(`w:left="${p.indent.left}"`);
    if (p.indent.right !== undefined) a.push(`w:right="${p.indent.right}"`);
    if (p.indent.firstLine !== undefined) a.push(`w:firstLine="${p.indent.firstLine}"`);
    if (p.indent.hanging !== undefined) a.push(`w:hanging="${p.indent.hanging}"`);
    if (a.length) parts.push(["w:ind", `<w:ind ${a.join(" ")}/>`]);
  }
  if (p.alignment !== undefined) parts.push(["w:jc", `<w:jc w:val="${p.alignment}"/>`]);
  if (p.outlineLevel !== undefined) parts.push(["w:outlineLvl", `<w:outlineLvl w:val="${p.outlineLevel}"/>`]);
  if (p.markRunProps) {
    const r = emitRunProps(p.markRunProps);
    if (r) parts.push(["w:rPr", r]);
  }
  return parts;
}

export function emitParagraphProps(p: ParagraphProps): string {
  return wrapped("w:pPr", p.raw === undefined ? joined(paragraphParts(p)) : merged(p.raw, paragraphParts(p), paragraphParts(parseParagraphProps(p.raw)), PARAGRAPH_ORDER));
}

// ── runs / inlines → XML ────────────────────────────────────────────────────────────────────────
const CHARACTERS: Record<string, string> = {
  "\t": "<w:tab/>", "\n": "<w:br/>", "\f": '<w:br w:type="page"/>', "\v": '<w:br w:type="column"/>',
  "\u2011": "<w:noBreakHyphen/>", "\u00AD": "<w:softHyphen/>",
};

function emitRunContent(text: string, isDel = false): string {
  const tag = isDel ? "w:delText" : "w:t"; // deleted runs store text in w:delText
  let out = "";
  let buf = "";
  const flush = (): void => {
    if (buf) { out += `<${tag} xml:space="preserve">${escapeXmlText(buf)}</${tag}>`; buf = ""; }
  };
  for (const ch of text) {
    if (CHARACTERS[ch]) { flush(); out += CHARACTERS[ch]; }
    else buf += ch;
  }
  flush();
  return out || `<${tag} xml:space="preserve"></${tag}>`;
}

/** The XML inside its w:ins or w:del, if it is a tracked change. */
function tracked(xml: string, t?: TrackChange): string {
  if (!t || !xml) return xml;
  const tag = t.type === "ins" ? "w:ins" : "w:del";
  const attrs =
    ` w:id="${escapeXmlAttr(t.id ?? "0")}"` +
    (t.author !== undefined ? ` w:author="${escapeXmlAttr(t.author)}"` : "") +
    (t.date !== undefined ? ` w:date="${escapeXmlAttr(t.date)}"` : "");
  return tracked(`<${tag}${attrs}>${xml}</${tag}>`, t.within);
}

const isDeleted = (t?: TrackChange): boolean => t !== undefined && (t.type === "del" || isDeleted(t.within));

export function emitRun(r: Run): string {
  if (r.placeholder) return "";
  return tracked(`<w:r>${emitRunProps(r.rPr)}${emitRunContent(r.text, isDeleted(r.track))}</w:r>`, r.track);
}

export function emitInline(n: Inline): string {
  if (n.type === "run") return emitRun(n);
  if (n.type === "raw") return tracked(n.xml, n.track);
  if (n.type === "hyperlink") {
    const attrs =
      (n.rId !== undefined ? ` r:id="${escapeXmlAttr(n.rId)}"` : "") +
      (n.anchor !== undefined ? ` w:anchor="${escapeXmlAttr(n.anchor)}"` : "");
    const open = n.openTag?.replace(/\s*\/>$/, ">") ?? `<w:hyperlink${attrs}>`;
    return `${open}${n.children.map(emitInline).join("")}</w:hyperlink>`;
  }
  if (n.type === "footnoteRef") return tracked(n.xml ?? `<w:r><w:footnoteReference w:id="${escapeXmlAttr(n.id)}"/></w:r>`, n.track);
  if (n.type === "math") return tracked(n.omml, n.track); // kept verbatim
  return tracked(n.xml ?? "", n.track); // a drawing that wasn't read from a file can't be written
}

export function emitParagraph(p: Paragraph): string {
  return `${p.openTag ?? "<w:p>"}${emitParagraphProps(p.pPr)}${p.children.map(emitInline).join("")}</w:p>`;
}

// ── splice (preserve-and-patch) ─────────────────────────────────────────────────────────────────

/** Replace the XML at `span` with `replacement`, leaving every other byte untouched. */
export function patchSpan(documentXml: string, span: SourceSpan, replacement: string): string {
  return documentXml.slice(0, span.start) + replacement + documentXml.slice(span.end);
}

/** Re-emit `paragraph` and splice it back at its recorded source span. */
export function patchParagraph(documentXml: string, paragraph: Paragraph): string {
  return patchSpan(documentXml, paragraph.source, emitParagraph(paragraph));
}

/**
 * Apply many block edits in one pass. Edits are spliced right-to-left (descending source offset) so
 * earlier offsets stay valid as later ones are replaced. Each edit pairs a source span with its new
 * XML (typically `emitParagraph(editedParagraph)`).
 */
export function patchAll(documentXml: string, edits: { span: SourceSpan; xml: string }[]): string {
  let out = documentXml;
  for (const e of [...edits].sort((a, b) => b.span.start - a.span.start)) {
    out = patchSpan(out, e.span, e.xml);
  }
  return out;
}

/** Pure model transform: a copy of `p` whose text is one run carrying the first run's formatting. */
export function setParagraphText(p: Paragraph, text: string): Paragraph {
  const firstRun = p.children.find((n): n is Run => n.type === "run");
  return { ...p, children: [{ type: "run", rPr: firstRun ? firstRun.rPr : {}, text }] };
}
