// Apply a hyperlink to a sub-paragraph selection: the content in the range goes into a w:hyperlink (the external
// target is a relationship; the caller registers it via opcParts.addRelationship and passes the rId, so this stays a
// pure string transform).
import type { Paragraph } from "./model";
import { partsOf } from "./edit";
import { patchParagraph } from "./serialize";

export function wrapHyperlink(documentXml: string, paragraph: Paragraph, start: number, end: number, rId: string): string {
  const parts = start < end ? partsOf(paragraph, start, end) : null;
  if (!parts) return documentXml;
  return patchParagraph(documentXml, { ...paragraph, children: [...parts[0], { type: "hyperlink", rId, children: parts[1] }, ...parts[2]] });
}
