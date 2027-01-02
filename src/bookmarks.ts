// Bookmarks (ARCHITECTURE.md §3.11). Parse w:bookmarkStart/End (range markers) for navigation /
// cross-references, and insert a bookmark over a selection. Word's hidden "_GoBack" is filtered out.
import { findElements, getAttr, escapeXmlAttr } from "./xml";
import type { Inline, Paragraph } from "./model";
import { partsOf } from "./edit";
import { patchParagraph } from "./serialize";

export interface Bookmark {
  id: string;
  name: string;
}

/** All named bookmarks in the document, in order (excluding Word's _GoBack). */
export function parseBookmarks(documentXml: string): Bookmark[] {
  return findElements(documentXml, "w:bookmarkStart")
    .map((b) => ({ id: getAttr(b.openTag, "w:id") ?? "", name: getAttr(b.openTag, "w:name") ?? "" }))
    .filter((b) => b.name && b.name !== "_GoBack");
}

/** Insert a bookmark over a character range [start, end) of a paragraph. */
export function insertBookmark(documentXml: string, paragraph: Paragraph, start: number, end: number, id: string, name: string): string {
  const parts = start <= end ? partsOf(paragraph, start, end) : null;
  if (!parts) return documentXml;
  const open: Inline = { type: "raw", xml: `<w:bookmarkStart w:id="${escapeXmlAttr(id)}" w:name="${escapeXmlAttr(name)}"/>` };
  const close: Inline = { type: "raw", xml: `<w:bookmarkEnd w:id="${escapeXmlAttr(id)}"/>` };
  return patchParagraph(documentXml, { ...paragraph, children: [...parts[0], open, ...parts[1], close, ...parts[2]] });
}
