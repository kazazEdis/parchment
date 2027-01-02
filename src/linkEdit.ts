// Apply a hyperlink to a sub-paragraph selection: the content in the range goes into a w:hyperlink (the external
// target is a relationship; the caller registers it via opcParts.addRelationship and passes the rId, so this stays a
// pure string transform).
import type { Paragraph } from "./model";
import { wrapRange } from "./edit";
import { patchParagraph } from "./serialize";

export function wrapHyperlink(documentXml: string, paragraph: Paragraph, start: number, end: number, rId: string): string {
  const linked = start < end ? wrapRange(paragraph, start, end, (children) => ({ type: "hyperlink", rId, children })) : null;
  return linked ? patchParagraph(documentXml, linked) : documentXml;
}
