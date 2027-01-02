// What the two read-only views share: the text of a run with its tabs and breaks, and what counts as an empty line.
import React from "react";
import type { Inline, Paragraph } from "./model";

/** Marks the place inside a paragraph where w:br w:type="page" starts a new page, for the paginated view. */
const PageBreak = (): React.ReactElement => <span data-page-break="1" style={{ display: "inline-block", width: 0, height: 0, verticalAlign: "top" }} />;

/** Tabs → a fixed gap; breaks → <br/>. `isLast`: nothing follows in the paragraph, so a break at its end needs no line. */
export function renderText(text: string, isLast = false): React.ReactNode[] {
  const out: React.ReactNode[] = [];
  const parts = text.split(/([\n\f\v\t])/);
  parts.forEach((part, i) => {
    if (part === "\t") out.push(<span key={i} style={{ display: "inline-block", width: "0.5in" }} />);
    else if (/^[\n\f\v]$/.test(part)) {
      out.push(<br key={i} />);
      if (part === "\f" && !(isLast && i >= parts.length - 2)) out.push(<PageBreak key={`p${i}`} />);
    } else if (part) out.push(<React.Fragment key={i}>{part}</React.Fragment>);
  });
  return out;
}

/** The last of a paragraph's children that shows anything. */
export const lastShown = (p: Paragraph): Inline | undefined => p.children.filter((n) => n.type !== "raw" && (n.type !== "run" || n.text)).at(-1);

/** Does the next paragraph start on a new page because this one ends with a page break? */
export function endsWithPageBreak(p: Paragraph): boolean {
  const last = lastShown(p);
  return last?.type === "run" && last.text.endsWith("\f");
}

// True when none of a paragraph's children contribute IN-FLOW height — every child is an anchored (floating) drawing
// (absolutely positioned, no line box), a run of spaces, or something that isn't shown. Word still reserves a line for
// such a paragraph (the paragraph mark), so the views emit a <br> to match; without it the paragraph collapses to 0px
// and content anchored to a LATER paragraph (e.g. a header logo's badge row) rides up over the earlier floating images.
export function isFloatingOnly(p: Paragraph): boolean {
  return p.children.length > 0 && p.children.every(
    (n) => n.type === "raw" || (n.type === "drawing" && n.anchored) || (n.type === "run" && !/[^ ]/.test(n.text)),
  );
}
