// Comments (ARCHITECTURE.md §3.13). The body marks a commented span with w:commentRangeStart/End
// (matched by w:id) and a w:commentReference; the comment bodies live in word/comments.xml. This
// module parses the comment definitions and locates the commented text in the body — enough to
// render a comments panel + highlight the ranges. (Threading/people live in commentsExtended.xml /
// people.xml; authoring + the 4-file write linkage is the next step.)
import { findElement, findElements, getAttr, unescapeXml, escapeXmlAttr, escapeXmlText } from "./xml";
import type { Inline, Paragraph } from "./model";
import { partsOf } from "./edit";
import { patchParagraph } from "./serialize";

export interface CommentDef {
  id: string;
  author?: string;
  initials?: string;
  date?: string;
  /** The comment body text (paragraphs flattened). */
  text: string;
}

const textOf = (xml: string, from: number, to: number): string =>
  findElements(xml.slice(from, to), "w:t").map((t) => unescapeXml(xml.slice(from, to).slice(t.innerStart, t.innerEnd))).join("");

/** Parse word/comments.xml into comment definitions. */
export function parseComments(commentsXml: string | undefined): CommentDef[] {
  if (!commentsXml) return [];
  return findElements(commentsXml, "w:comment").map((c) => ({
    id: getAttr(c.openTag, "w:id") ?? "",
    author: getAttr(c.openTag, "w:author"),
    initials: getAttr(c.openTag, "w:initials"),
    date: getAttr(c.openTag, "w:date"),
    text: textOf(commentsXml, c.innerStart, c.innerEnd),
  }));
}

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** Next free numeric comment id for a comments.xml part. */
export function nextCommentId(commentsXml: string | undefined): string {
  let max = -1;
  if (commentsXml) {
    for (const c of findElements(commentsXml, "w:comment")) {
      const id = parseInt(getAttr(c.openTag, "w:id") ?? "", 10);
      if (Number.isFinite(id)) max = Math.max(max, id);
    }
  }
  return String(max + 1);
}

/** Append a comment definition to comments.xml (creating the part if absent). */
export function addComment(commentsXml: string | undefined, def: CommentDef): string {
  const attrs =
    `w:id="${escapeXmlAttr(def.id)}"` +
    (def.author !== undefined ? ` w:author="${escapeXmlAttr(def.author)}"` : "") +
    (def.initials !== undefined ? ` w:initials="${escapeXmlAttr(def.initials)}"` : "") +
    (def.date !== undefined ? ` w:date="${escapeXmlAttr(def.date)}"` : "");
  const commentXml = `<w:comment ${attrs}><w:p><w:r><w:t xml:space="preserve">${escapeXmlText(def.text)}</w:t></w:r></w:p></w:comment>`;
  const root = commentsXml ? findElement(commentsXml, "w:comments") : undefined;
  if (!commentsXml || !root) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments ${W_NS}>${commentXml}</w:comments>`;
  }
  return commentsXml.slice(0, root.innerEnd) + commentXml + commentsXml.slice(root.innerEnd);
}

const marks = (id: string): [start: Inline, end: Inline, reference: Inline] => {
  const at = `w:id="${escapeXmlAttr(id)}"`;
  return [
    { type: "raw", xml: `<w:commentRangeStart ${at}/>` },
    { type: "raw", xml: `<w:commentRangeEnd ${at}/>` },
    { type: "raw", xml: `<w:r><w:commentReference ${at}/></w:r>` },
  ];
};

/**
 * Wrap a whole paragraph's content in document.xml with a comment range (commentRangeStart/End +
 * commentReference) for comment `id`. Returns the new document.xml.
 */
export function wrapParagraphComment(documentXml: string, paragraph: Paragraph, id: string): string {
  const [start, ...end] = marks(id);
  return patchParagraph(documentXml, { ...paragraph, children: [start, ...paragraph.children, ...end] });
}

/**
 * Anchor a comment on a sub-paragraph character range [start, end). Falls back to the whole paragraph
 * for one with links or pictures, or for an empty range.
 */
export function wrapCommentRange(documentXml: string, paragraph: Paragraph, start: number, end: number, id: string): string {
  const parts = start < end ? partsOf(paragraph, start, end) : null;
  if (!parts) return wrapParagraphComment(documentXml, paragraph, id);
  const [open, ...close] = marks(id);
  return patchParagraph(documentXml, { ...paragraph, children: [...parts[0], open, ...parts[1], ...close, ...parts[2]] });
}

/** For each comment id, the body text it annotates (between w:commentRangeStart/End). */
export function commentRanges(documentXml: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const start of findElements(documentXml, "w:commentRangeStart")) {
    const id = getAttr(start.openTag, "w:id");
    if (id == null) continue;
    let end: { outerStart: number; outerEnd: number } | undefined;
    let cursor = start.outerEnd;
    for (;;) {
      const e = findElement(documentXml, "w:commentRangeEnd", { from: cursor });
      if (!e) break;
      if (getAttr(e.openTag, "w:id") === id) { end = e; break; }
      cursor = e.outerEnd;
    }
    if (!end) continue;
    out.set(id, textOf(documentXml, start.outerEnd, end.outerStart));
  }
  return out;
}
