// Word-level diff → tracked-change redlines. Given an original and a revised text, produce runs
// marked w:ins / w:del so the difference renders as redlines in our viewer AND in Word/any
// OOXML-compatible tool. SuperDoc renders *existing* tracked changes; generating tracked changes as a
// diff between two arbitrary versions is a distinctive contract/offer-review capability.
import { type Run, type Paragraph, type TrackChange, paragraphText } from "./model";
import type { RunProps } from "./props";
import { isEditable, retyped, withTypedRuns } from "./edit";
import { diffTokens, tokenize } from "./words";

export { diffTokens } from "./words";

export interface RedlineMeta {
  author?: string;
  date?: string;
  id?: string;
}

/** Diff `oldText` → `newText` into runs: unchanged plain, removed as w:del, added as w:ins. */
export function redlineRuns(oldText: string, newText: string, meta: RedlineMeta = {}, rPr: RunProps = {}): Run[] {
  const mk = (text: string, type?: "ins" | "del"): Run => {
    const r: Run = { type: "run", rPr, text };
    if (type) r.track = { type, ...meta } as TrackChange;
    return r;
  };
  return diffTokens(tokenize(oldText), tokenize(newText)).map((seg) =>
    seg.type === "eq" ? mk(seg.text) : seg.type === "del" ? mk(seg.text, "del") : mk(seg.text, "ins"),
  );
}

/**
 * Replace a paragraph's text with the redlined diff of its current text vs `newText`. What stays keeps its
 * formatting, and new text takes that of the text it stands beside. Pair with serialize.patchParagraph to write it.
 * A paragraph with links or pictures becomes one run in the formatting of its first.
 */
export function redlineParagraph(p: Paragraph, newText: string, meta: RedlineMeta = {}): Paragraph {
  if (isEditable(p)) return withTypedRuns(p, retyped(p, newText), meta);
  const firstRun = p.children.find((n): n is Run => n.type === "run");
  return { ...p, children: redlineRuns(paragraphText(p), newText, meta, firstRun ? firstRun.rPr : {}) };
}
