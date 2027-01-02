"use client";

// Interactive docx web editor (the WYSIWYG layer over the headless engine). Every edit is a pure
// engine op (edit/diff/serialize/doc) applied to the model, then re-rendered — so the editor inherits
// preserve-and-patch fidelity, determinism, and the engine's test coverage.
//
// Depth features beyond paragraph-level editing:
//  • inline range selection + per-selection formatting (formatRange — splits runs at the boundary)
//  • undo/redo (a reducer keeps the document + a history of document.xml snapshots — cheap + exact)
//  • paste from Word (text/html → runs, spliced at the caret via spliceRunRange)
// The robustness trick: on any structural op we rebuild the active paragraph from the LIVE DOM
// (capturing un-committed typing) and then apply the pure op — so model and view never desync. What the paragraph
// holds and the editor doesn't show (bookmarks, field codes…) is put back from the model (edit.withTypedRuns).
//
// Paragraphs containing hyperlinks/drawings render read-only. Block-splitting (Enter→new paragraph)
// is done by splitting the paragraph. Not a full ProseMirror schema — but real inline editing, owned and light.
import React, { useCallback, useEffect, useLayoutEffect, useMemo, useReducer, useRef, useState } from "react";
import { saveAs } from "file-saver";
import { type DocxPackage, setPartText } from "./opc";
import { parseComments } from "./comments";
import { broadcastChannelTransport } from "./collab";
import { createXmlCrdt, type XmlCrdt, type PeerPresence } from "./crdt";
import { parseDocument, paragraphText, type Block, type Paragraph, type Run, type Inline } from "./model";
import { resolveTableStyleBorders, type StyleSheet } from "./styles";
import { type Numbering } from "./numbering";
import { effectiveParagraphProps, effectiveRunProps, markerRunProps, assignListNumbers } from "./resolve";
import { paragraphCss, runCss, trackCss, drawingCss } from "./cssMap";
import { resolveImageDataUrl } from "./images";
import { toggleBoolean, toggleUnderline, setAlignment, formatRange, spliceRunRange, rangeUniform, rangeUnderlined, splitParagraph, mergeParagraphs, setListLevel, paragraphLength, isEditable, lookAt, recorded, withTypedRuns } from "./edit";
import { insertRowAfter, deleteRow, appendColumn, deleteColumn, findTableContext } from "./tableEdit";
import { insertImage } from "./imageInsert";
import { wrapHyperlink } from "./linkEdit";
import { ommlToMathML } from "./math";
import { addRelationship } from "./opcParts";
import { resolveTableGrid } from "./table";
import { cellBorderStyle, cellPadding } from "./tableCss";
import type { Table } from "./model";
import { patchParagraph, patchSpan, patchAll, emitParagraph } from "./serialize";
import { twipsToPx } from "./units";
import { fromPackage, allParagraphs, replaceText, acceptAllChanges, rejectAllChanges, addCommentToParagraph, addCommentToRange, saveBlob, type Doc } from "./doc";

// Which state of a paragraph an element shows. The browser changes the element while a person types, so it is made
// anew whenever the paragraph changed, and an element that shows an older state is never read.
const versionOf = (documentXml: string, p: Paragraph): string => {
  let hash = 5381;
  for (let i = p.source.start; i < p.source.end; i++) hash = (hash * 33 + documentXml.charCodeAt(i)) | 0;
  return hash.toString(36);
};

// Scoped toolbar styling (real :hover / :active / :disabled states, uniform icon buttons, grouped
// clusters). Kept as one injected stylesheet so the package stays dependency-free (no CSS file to
// import) while looking like a proper editor chrome rather than a flat row of beige buttons.
const PML_TOOLBAR_CSS = `
.pml-editor{font:13px/1.3 system-ui,-apple-system,Segoe UI,Roboto,sans-serif;color:#2b2b2b}
.pml-tb{position:sticky;top:0;z-index:5;display:flex;flex-wrap:wrap;align-items:center;gap:3px;padding:6px 10px;background:#fff;border-bottom:1px solid #e6e1d6;box-shadow:0 1px 0 rgba(0,0,0,.02)}
.pml-grp{display:flex;align-items:center;gap:2px}
.pml-menu{position:absolute;top:100%;left:0;z-index:10;margin-top:3px;background:#fff;border:1px solid #e6e1d6;border-radius:6px;box-shadow:0 4px 16px rgba(0,0,0,.12);padding:4px;max-height:280px;overflow:auto;min-width:130px}
.pml-menu-item{display:block;width:100%;text-align:left;padding:4px 9px;border:none;background:none;cursor:pointer;border-radius:4px;font-size:13px;color:#2b2b2b;white-space:nowrap}
.pml-menu-item:hover{background:#f0ece2}
.pml-ovl{position:fixed;inset:0;z-index:9}
.pml-sep{width:1px;align-self:stretch;margin:3px 5px;background:#e6e1d6}
.pml-btn{display:inline-flex;align-items:center;justify-content:center;gap:5px;min-width:32px;height:32px;padding:0 8px;border:1px solid transparent;background:transparent;border-radius:7px;cursor:pointer;color:#2b2b2b;font:inherit;line-height:1;transition:background .12s,border-color .12s,box-shadow .12s}
.pml-btn:hover:not(:disabled){background:#F4F0E7}
.pml-btn:active:not(:disabled){background:#e8e2d4}
.pml-btn:focus-visible{outline:none;box-shadow:0 0 0 2px rgba(28,87,66,.35)}
.pml-btn:disabled{opacity:.35;cursor:default}
.pml-ico{font-size:16px;line-height:1}
.pml-text{padding:0 10px;font-size:12.5px;font-weight:500;color:#3a3a3a}
.pml-b{font-weight:700;font-size:14px}
.pml-i{font-style:italic;font-family:Georgia,serif;font-size:14px}
.pml-u{text-decoration:underline;font-size:14px}
.pml-ai{font-weight:600;color:#1C5742}
.pml-ai:hover:not(:disabled){background:#1C57420f}
.pml-field{height:32px;border:1px solid #d8d2c4;border-radius:7px;padding:0 9px;font:inherit;background:#fff;color:#2b2b2b}
.pml-field::placeholder{color:#a9a193}
.pml-field:focus{outline:none;border-color:#1C5742;box-shadow:0 0 0 2px rgba(28,87,66,.12)}
.pml-chk{display:inline-flex;align-items:center;gap:5px;padding:0 7px;height:32px;color:#5b635f;white-space:nowrap;cursor:pointer}
.pml-chk input{cursor:pointer}
.pml-status{color:#8a8378;font-size:12px;margin-right:4px;white-space:nowrap}
.pml-primary{background:#1C5742;color:#fff;border-color:#1C5742;font-weight:600;padding:0 14px}
.pml-primary:hover:not(:disabled){background:#16442f}
.pml-primary:active:not(:disabled){background:#103625}
.pml-stage{background:#ECEAE3;padding:32px 24px;min-height:70vh;display:flex;gap:16px;justify-content:center}
`;

// ── live-DOM ↔ model helpers ──────────────────────────────────────────────────────────────────

// The model text that a child of a paragraph element stands for. A pill shows a label, but means the text in data-raw.
const shownText = (node: Node): string => {
  const data = (node as HTMLElement).dataset;
  return data?.marker != null ? "" : data?.raw ?? node.textContent ?? "";
};

const textOfElement = (el: HTMLElement): string => Array.from(el.childNodes, shownText).join("");

/** Reconstruct a paragraph's runs from its contentEditable DOM (formatting-preserving). */
function runsFromDom(el: HTMLElement, original: Paragraph): Run[] {
  const originalRuns = original.children.filter((n): n is Run => n.type === "run");
  const out: Run[] = [];
  el.childNodes.forEach((node) => {
    const text = shownText(node);
    if (!text) return;
    const ri = (node as HTMLElement).dataset?.ri;
    const like = (ri != null ? originalRuns[Number(ri)] : undefined) ?? out[out.length - 1] ?? originalRuns.find((r) => r.text);
    const rPr = like?.rPr ?? lookAt(original, 0);
    const last = out[out.length - 1];
    if (last && last.rPr === rPr && last.track === like?.track) last.text += text;
    else out.push({ type: "run", rPr, text, ...(like?.track ? { track: like.track } : {}) });
  });
  return out;
}

/** Character offset of a (node, offset) DOM position within a paragraph's run text (markers excluded). */
function caretOffset(paraEl: HTMLElement, container: Node, offset: number): number {
  let total = 0;
  for (const [i, node] of Array.from(paraEl.childNodes).entries()) {
    if (container === paraEl && i >= offset) break;
    const len = shownText(node).length;
    if (container === paraEl || !node.contains(container)) { total += len; continue; }
    if (!len) break;
    if ((node as HTMLElement).dataset?.raw != null) return total + (offset > 0 ? len : 0); // one piece: before or after it
    const range = document.createRange();
    range.setStart(node, 0);
    range.setEnd(container, offset);
    return total + range.toString().length;
  }
  return total;
}

interface Sel { index: number; start: number; end: number }

/** The current selection mapped to {paragraphIndex, start, end}, or null if outside an editable paragraph. */
function currentSelection(): Sel | null {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || sel.rangeCount === 0) return null;
  const r = sel.getRangeAt(0);
  let node: Node | null = r.startContainer;
  while (node && !(node.nodeType === Node.ELEMENT_NODE && (node as HTMLElement).dataset?.pi != null)) node = node.parentNode;
  if (!node) return null;
  const paraEl = node as HTMLElement;
  if (!paraEl.contains(r.endContainer)) return null;
  const a = caretOffset(paraEl, r.startContainer, r.startOffset);
  const b = caretOffset(paraEl, r.endContainer, r.endOffset);
  return { index: Number(paraEl.dataset.pi), start: Math.min(a, b), end: Math.max(a, b) };
}

/** DOM (node, offset) for a character offset within a paragraph element. */
function locateOffset(paraEl: HTMLElement, offset: number): { node: Node; off: number } {
  let total = 0;
  for (const [i, node] of Array.from(paraEl.childNodes).entries()) {
    const len = shownText(node).length;
    if (!len || offset > total + len) { total += len; continue; }
    // A pill can't hold a caret inside it — land just before or just after the whole pill.
    if ((node as HTMLElement).dataset?.raw != null) return { node: paraEl, off: offset <= total ? i : i + 1 };
    let text: Node = node;
    while (text.firstChild) text = text.firstChild;
    return { node: text, off: Math.min(offset - total, text.textContent?.length ?? 0) };
  }
  const last = paraEl.lastChild as HTMLElement | null;
  return { node: paraEl, off: paraEl.childNodes.length - (last?.tagName === "BR" ? 1 : 0) };
}

/** Place the selection at [start, end) within paragraph element `paraEl`. */
function restoreSelection(paraEl: HTMLElement, start: number, end: number): void {
  try {
    const a = locateOffset(paraEl, start);
    const b = locateOffset(paraEl, end);
    const range = document.createRange();
    range.setStart(a.node, a.off);
    range.setEnd(b.node, b.off);
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(range);
  } catch {
    /* offsets out of range after a structural change — ignore */
  }
}

/** True if a Backspace/Delete here would remove a "locked" pill (a structural template control that
 *  must stay intact): a collapsed caret sitting against one in the delete direction, or a ranged
 *  selection that encloses one. */
function deletionHitsLocked(dir: "back" | "fwd"): boolean {
  const sel = typeof window !== "undefined" ? window.getSelection() : null;
  if (!sel || sel.rangeCount === 0) return false;
  const r = sel.getRangeAt(0);
  if (!sel.isCollapsed) return !!r.cloneContents().querySelector("[data-token='locked']");
  const node = r.startContainer;
  const off = r.startOffset;
  if (node.nodeType === Node.TEXT_NODE) {
    if (dir === "back" ? off > 0 : off < (node.textContent?.length ?? 0)) return false;
    const sib = dir === "back" ? node.previousSibling : node.nextSibling;
    return (sib as HTMLElement | null)?.dataset?.token === "locked";
  }
  const child = dir === "back" ? node.childNodes[off - 1] : node.childNodes[off];
  return (child as HTMLElement | null)?.dataset?.token === "locked";
}

/** Parse pasted text/html (Word puts rich HTML on the clipboard) into runs; falls back to plain text. */
function htmlToRuns(html: string, baseRPr: Run["rPr"]): Run[] {
  if (typeof DOMParser === "undefined") return [{ type: "run", rPr: baseRPr, text: html.replace(/<[^>]+>/g, "") }];
  const doc = new DOMParser().parseFromString(html, "text/html");
  const runs: Run[] = [];
  const walk = (node: Node, rPr: Run["rPr"]): void => {
    node.childNodes.forEach((child) => {
      if (child.nodeType === Node.TEXT_NODE) {
        const text = (child.textContent ?? "").replace(/[ \t\r\n]+/g, " ");
        const startsLine = !runs.length || runs[runs.length - 1].text.endsWith("\n");
        if (text && !(startsLine && text === " ")) runs.push({ type: "run", rPr, text });
        return;
      }
      if (child.nodeType !== Node.ELEMENT_NODE) return;
      const el = child as HTMLElement;
      const tag = el.tagName.toLowerCase();
      const r: Run["rPr"] = { ...rPr };
      if (tag === "b" || tag === "strong") r.bold = true;
      if (tag === "i" || tag === "em") r.italic = true;
      if (tag === "u") r.underline = "single";
      if (tag === "s" || tag === "strike" || tag === "del") r.strike = true;
      const st = el.style;
      if (st.fontWeight === "bold" || Number(st.fontWeight) >= 600) r.bold = true;
      if (st.fontStyle === "italic") r.italic = true;
      if ((st.textDecorationLine || st.textDecoration || "").includes("underline")) r.underline = "single";
      walk(el, r);
      if (tag === "br") runs.push({ type: "run", rPr, text: "\n" });
      else if (/^(p|div|li|tr|h[1-6])$/.test(tag) && runs.length && !runs[runs.length - 1].text.endsWith("\n")) runs.push({ type: "run", rPr, text: "\n" });
      else if (tag === "td" || tag === "th") runs.push({ type: "run", rPr, text: "\t" });
    });
  };
  walk(doc.body, baseRPr);
  while (/^[\n\t]$/.test(runs[runs.length - 1]?.text ?? "")) runs.pop(); // the end of the last paragraph is no new line
  return runs.length ? runs : [{ type: "run", rPr: baseRPr, text: "" }];
}

// ── reducer: document + undo/redo history (snapshots of document.xml) ─────────────────────────────

/** `step` counts the undone and redone steps: the page then shows the model again, whatever was typed since. */
interface EState { doc: Doc; past: string[]; future: string[]; step: number }
type EAction =
  | { type: "commit"; produce: (d: Doc) => Doc }
  | { type: "undo" }
  | { type: "redo" }
  | { type: "remote"; xml: string };

function restoreXml(doc: Doc, xml: string): Doc {
  setPartText(doc.pkg, "word/document.xml", xml);
  return { ...doc, documentXml: xml, model: parseDocument(xml) };
}

function reducer(s: EState, a: EAction): EState {
  switch (a.type) {
    case "commit": {
      const nd = a.produce(s.doc);
      if (nd === s.doc) return s;
      return { ...s, doc: nd, past: [...s.past, s.doc.documentXml].slice(-100), future: [] };
    }
    case "undo": {
      if (!s.past.length) return s;
      const xml = s.past[s.past.length - 1];
      return { doc: restoreXml(s.doc, xml), past: s.past.slice(0, -1), future: [s.doc.documentXml, ...s.future], step: s.step + 1 };
    }
    case "redo": {
      if (!s.future.length) return s;
      const xml = s.future[0];
      return { doc: restoreXml(s.doc, xml), past: [...s.past, s.doc.documentXml], future: s.future.slice(1), step: s.step + 1 };
    }
    case "remote": {
      if (a.xml === s.doc.documentXml) return s;
      return { ...s, doc: restoreXml(s.doc, a.xml) };
    }
  }
}

// A run's text split for display: plain "text" plus optional template tokens the host wants to
// highlight as inline pills — "field" (a value placeholder) or "locked" (a structural control the
// user shouldn't break). The engine stays template-agnostic: the HOST supplies `tokenize`.
// A "field"/"locked" token renders as an ATOMIC, non-editable pill: it shows `label` (falls back to
// `text`) but its MODEL text is always `text`, carried in data-raw so the DOM→model commit + caret
// math read the real {tag} regardless of the visible label. Concatenating every token's `text` MUST
// reproduce the input exactly. Locked tokens additionally can't be deleted (they'd break a loop).
export type EditorToken = { text: string; kind: "text" | "field" | "locked"; label?: string };

const TOKEN_STYLE: Record<"field" | "locked", React.CSSProperties> = {
  field:  { background: "#E8F0EC", color: "#1C5742", borderRadius: 4, padding: "0 3px", boxShadow: "inset 0 0 0 1px #C5DAD0" },
  locked: { background: "#FBF1DA", color: "#8A6A12", borderRadius: 4, padding: "0 3px", boxShadow: "inset 0 0 0 1px #E8D6A8" },
};

// Toolbar strings — host-overridable for localization (all optional; English defaults below).
export interface EditorLabels {
  undo?: string; redo?: string; bold?: string; italic?: string; underline?: string;
  alignLeft?: string; alignCenter?: string; alignRight?: string; font?: string; size?: string;
  find?: string; replace?: string; track?: string; accept?: string; reject?: string;
  comment?: string; commentPrompt?: string; ai?: string; image?: string; link?: string;
  addRow?: string; delRow?: string; addCol?: string; delCol?: string; download?: string; pageBreak?: string; columnBreak?: string;
}
const DEFAULT_LABELS: Required<EditorLabels> = {
  undo: "Undo", redo: "Redo", bold: "Bold", italic: "Italic", underline: "Underline",
  alignLeft: "Align left", alignCenter: "Align center", alignRight: "Align right", font: "Font", size: "Size",
  find: "Find", replace: "Replace", track: "Track", accept: "Accept", reject: "Reject",
  comment: "Comment", commentPrompt: "Comment:", ai: "AI", image: "Image", link: "Link",
  addRow: "Add row", delRow: "Delete row", addCol: "Add column", delCol: "Delete column", download: "Download .docx", pageBreak: "Page break", columnBreak: "Column break",
};
const FONT_CHOICES = ["Calibri", "Arial", "Times New Roman", "Georgia", "Verdana", "Cambria", "Carlito"];
const SIZE_CHOICES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

export function DocxEditor({ initialPackage, collabChannel, onAiRewrite, onChange, tokenize, labels, fonts }: { initialPackage: DocxPackage; collabChannel?: string; onAiRewrite?: (selectedText: string, instruction: string) => Promise<string>; onChange?: (doc: Doc) => void; tokenize?: (text: string) => EditorToken[]; labels?: EditorLabels; fonts?: string[] }): React.ReactElement {
  const L = { ...DEFAULT_LABELS, ...labels };
  const fontChoices = fonts && fonts.length ? fonts : FONT_CHOICES;
  const [ttMenu, setTtMenu] = useState<"font" | "size" | null>(null);   // typography dropdown open state
  const [state, dispatch] = useReducer(reducer, undefined, () => ({ doc: fromPackage(initialPackage), past: [], future: [], step: 0 }));
  const { doc } = state;
  // Notify the host of the current document on every change (initial + each edit) — lets a parent
  // drive an external Save / live preview from the edited bytes (doc.ts `save`/`saveBlob`).
  useEffect(() => { onChange?.(doc); }, [doc, onChange]);
  const [activeIndex, setActiveIndex] = useState<number | null>(null);
  const [track, setTrack] = useState(false);
  const [find, setFind] = useState("");
  const [replace, setReplace] = useState("");
  const [status, setStatus] = useState("");
  const pendingSel = useRef<Sel | null>(null);

  const ctx = useMemo(() => ({ sheet: doc.styles as StyleSheet, numbering: doc.numbering as Numbering, markers: assignListNumbers(doc.model, doc.numbering) }), [doc]);
  // A comment whose mark is gone (undone, or its text deleted) stays in its part but belongs to nothing.
  const comments = useMemo(() => parseComments(doc.commentsXml).filter((c) => doc.documentXml.includes(`<w:commentReference w:id="${c.id}"`)), [doc.commentsXml, doc.documentXml]);

  const paragraphEl = (index: number | null): HTMLElement | null =>
    index == null ? null : canvasWrapRef.current?.querySelector<HTMLElement>(`[data-pi="${index}"]`) ?? null;

  // Collaboration: CRDT (Yjs over document.xml) — concurrent edits merge conflict-free, echo-guarded.
  const crdtRef = useRef<XmlCrdt | null>(null);
  const lastRemote = useRef<string | null>(null);
  const initialXmlRef = useRef(doc.documentXml);
  const myColorRef = useRef("#1C5742");
  const [remotePeers, setRemotePeers] = useState<Map<number, PeerPresence>>(new Map());
  const canvasWrapRef = useRef<HTMLDivElement>(null);
  const [cursorRects, setCursorRects] = useState<{ id: number; color: string; name: string; top: number; left: number; height: number }[]>([]);

  useEffect(() => {
    if (!collabChannel) return;
    const crdt = createXmlCrdt(initialXmlRef.current, broadcastChannelTransport(collabChannel));
    crdtRef.current = crdt;
    myColorRef.current = `hsl(${(crdt.clientId * 47) % 360} 70% 45%)`;
    const off = crdt.onChange((xml) => { lastRemote.current = xml; dispatch({ type: "remote", xml }); });
    const offP = crdt.onPresence((peers) => setRemotePeers(new Map(peers)));
    return () => { off(); offP(); crdt.destroy(); crdtRef.current = null; setRemotePeers(new Map()); };
  }, [collabChannel]);
  useEffect(() => {
    if (crdtRef.current && doc.documentXml !== lastRemote.current) crdtRef.current.applyLocal(doc.documentXml);
  }, [doc.documentXml]);
  // Broadcast our cursor on selection change.
  useEffect(() => {
    if (!collabChannel) return;
    const onSel = (): void => { crdtRef.current?.setPresence({ name: "You", color: myColorRef.current, cursor: currentSelection() ?? undefined }); };
    document.addEventListener("selectionchange", onSel);
    return () => document.removeEventListener("selectionchange", onSel);
  }, [collabChannel]);
  // Position remote carets relative to the canvas.
  useEffect(() => {
    const wrap = canvasWrapRef.current;
    if (!wrap || remotePeers.size === 0) { setCursorRects([]); return; }
    const base = wrap.getBoundingClientRect();
    const out: typeof cursorRects = [];
    for (const [id, p] of remotePeers) {
      if (!p.cursor) continue;
      const el = wrap.querySelector<HTMLElement>(`[data-pi="${p.cursor.index}"]`);
      if (!el) continue;
      try {
        const pos = locateOffset(el, p.cursor.start);
        const range = document.createRange();
        range.setStart(pos.node, pos.off);
        range.collapse(true);
        const r = range.getBoundingClientRect();
        out.push({ id, color: p.color ?? "#888", name: p.name ?? "User", top: r.top - base.top, left: r.left - base.left, height: r.height || 16 });
      } catch { /* ignore */ }
    }
    setCursorRects(out);
  }, [remotePeers, doc]);

  const [remade, setRemade] = useState<Record<number, number>>({}); // paragraph → how often its element had to be made anew
  const readRef = useRef<Set<HTMLElement>>(new Set());               // elements whose typed text an edit has taken over
  const [, setReads] = useState(0);

  // After an edit: an element can still show what was typed although the edit changed it again, so that the paragraph is
  // what it was before (type and delete it with Enter). React sees no difference and leaves it, so make it anew. Then
  // restore the selection.
  useLayoutEffect(() => {
    const paragraphs = allParagraphs(doc.model);
    const old = [...readRef.current].filter((el) => {
      const p = paragraphs[Number(el.dataset.pi)];
      return el.isConnected && !(p && textOfElement(el) === paragraphText(p));
    });
    readRef.current.clear();
    if (old.length) {
      for (const el of old) el.dataset.v = ""; // never read again
      setRemade((r) => old.reduce((all, el) => ({ ...all, [Number(el.dataset.pi)]: (r[Number(el.dataset.pi)] ?? 0) + 1 }), r));
      return;
    }
    const s = pendingSel.current;
    if (!s) return;
    pendingSel.current = null;
    const el = paragraphEl(s.index);
    if (el) { el.focus(); restoreSelection(el, s.start, s.end); }
  });

  const commit = useCallback((produce: (d: Doc) => Doc) => dispatch({ type: "commit", produce }), []);

  /** Replace blocks of the document with new XML. */
  const write = (d: Doc, newXml: string): Doc => {
    if (newXml === d.documentXml) return d;
    setPartText(d.pkg, "word/document.xml", newXml);
    return { ...d, documentXml: newXml, model: parseDocument(newXml) };
  };

  /** The paragraph with what was typed into its element since the last commit. */
  const typedInto = (d: Doc, p: Paragraph, el: HTMLElement | null): Paragraph =>
    el && isEditable(p) && el.dataset.v === versionOf(d.documentXml, p) ? withTypedRuns(p, runsFromDom(el, p)) : p;

  /** Dispatch an edit that takes over what was typed into the element. */
  const commitRead = useCallback((el: HTMLElement | null, produce: (d: Doc) => Doc) => {
    if (el) { readRef.current.add(el); setReads((n) => n + 1); }
    commit(produce);
  }, [commit]);

  const trackMeta = () => (track ? { author: "You", date: new Date().toISOString() } : undefined);
  const runsOf = (p: Paragraph): Run[] => p.children.filter((n): n is Run => n.type === "run");

  /** The paragraph after `op` on what it shows now. With tracking on, what differs from the document is recorded. */
  const edited = (model: Paragraph, live: Paragraph, op: (live: Paragraph) => Paragraph, meta: ReturnType<typeof trackMeta>) => {
    const next = op(live);
    if (!meta) return { paragraph: next, rangeOf: (start: number, end: number): [number, number] => [start, end] };
    const { paragraph, rangeOf } = recorded(model, runsOf(next), meta);
    return { paragraph: next.pPr === model.pPr ? paragraph : { ...paragraph, pPr: next.pPr }, rangeOf };
  };

  /** Build the paragraph from the live DOM (captures un-committed typing), apply `op`, write back. `then` is a further edit
   *  of the document, with a place on the page (start, end) turned into one in the paragraph as it was written. */
  const editParagraph = useCallback((
    index: number, op: (live: Paragraph) => Paragraph = (p) => p,
    then?: (d: Doc, p: Paragraph, rangeOf: (start: number, end: number) => [number, number]) => Doc,
  ) => {
    const el = paragraphEl(index);
    const meta = trackMeta();
    const shown = allParagraphs(doc.model)[index];
    const sel = pendingSel.current;
    if (meta && shown && sel?.index === index) {
      const [start, end] = edited(shown, typedInto(doc, shown, el), op, meta).rangeOf(sel.start, sel.end);
      pendingSel.current = { index, start, end };
    }
    commitRead(el, (d) => {
      const model = allParagraphs(d.model)[index];
      if (!model) return d;
      const { paragraph, rangeOf } = edited(model, typedInto(d, model, el), op, meta);
      const isSame = paragraph.children === model.children && paragraph.pPr === model.pPr;
      const written = isSame ? d : write(d, patchParagraph(d.documentXml, paragraph));
      return then ? then(written, allParagraphs(written.model)[index], rangeOf) : written;
    });
  }, [commitRead, track, doc]);

  // Commit typed text on blur. Another window in front takes the focus too, but the caret must still be there after it.
  const commitBlur = useCallback((index: number) => {
    if (document.activeElement === paragraphEl(index)) pendingSel.current = currentSelection();
    editParagraph(index);
  }, [editParagraph]);

  // Toolbar formatting: range-aware when there is a non-empty selection, else whole paragraph.
  const format = useCallback((rangeOp: (p: Paragraph, s: number, e: number) => Paragraph, wholeOp: (p: Paragraph) => Paragraph) => {
    if (activeIndex == null) return;
    const sel = currentSelection();
    const own = sel && sel.index === activeIndex ? sel : null;
    pendingSel.current = own;
    editParagraph(activeIndex, own && own.end > own.start ? (live) => rangeOp(live, own.start, own.end) : wholeOp);
  }, [activeIndex, editParagraph]);

  const onBold = () => format((p, s, e) => formatRange(p, s, e, { bold: !rangeUniform(p, s, e, "bold") }), (p) => toggleBoolean(p, "bold"));
  const onItalic = () => format((p, s, e) => formatRange(p, s, e, { italic: !rangeUniform(p, s, e, "italic") }), (p) => toggleBoolean(p, "italic"));
  const onUnderline = () => format((p, s, e) => formatRange(p, s, e, { underline: rangeUnderlined(p, s, e) ? "none" : "single" }), (p) => toggleUnderline(p));
  // Font family / size — apply to the selection, else the whole active paragraph (formatRange both ways).
  // č, ć and đ are in "hAnsi": a font for "ascii" alone would leave them in the old one.
  const fontPatch = (name: string): Partial<Run["rPr"]> => ({ fonts: { ascii: name, hAnsi: name, cs: name } });
  const onFont = (name: string) => format((p, s, e) => formatRange(p, s, e, fontPatch(name)), (p) => formatRange(p, 0, paragraphLength(p), fontPatch(name)));
  const onFontSize = (pt: number) => format((p, s, e) => formatRange(p, s, e, { fontSize: pt }), (p) => formatRange(p, 0, paragraphLength(p), { fontSize: pt }));

  /** Put text in the place of the selection, looking like the text before it, and the caret after it. */
  const insertRuns = useCallback((index: number, sel: Sel, runsLike: (look: Run["rPr"]) => Run[]) => {
    const end = sel.start + runsLike({}).reduce((a, r) => a + r.text.length, 0);
    pendingSel.current = { index, start: end, end };
    editParagraph(index, (live) => spliceRunRange(live, sel.start, sel.end, runsLike(lookAt(live, sel.start))));
  }, [editParagraph]);

  const onPaste = useCallback((index: number, e: React.ClipboardEvent) => {
    e.preventDefault();
    const html = e.clipboardData.getData("text/html");
    const text = e.clipboardData.getData("text/plain").replace(/\r\n?/g, "\n");
    const sel = currentSelection();
    if (sel) insertRuns(index, sel, (look) => (html ? htmlToRuns(html, look) : [{ type: "run", rPr: look, text }]));
  }, [insertRuns]);

  const fileInputRef = useRef<HTMLInputElement>(null);

  // Table structure edits operate on the table containing the active paragraph (pure string ops).
  const tableOp = useCallback((fn: (xml: string, t: Table, row: number, column: number) => string) => {
    if (activeIndex == null) return;
    const idx = activeIndex;
    editParagraph(idx, undefined, (d, p) => {
      const at = findTableContext(d.model.body, p);
      return at ? write(d, fn(d.documentXml, at.table, at.rowIndex, at.columnIndex)) : d;
    });
  }, [activeIndex, editParagraph]);

  const onInsertImage = useCallback(async (file: File) => {
    if (activeIndex == null) return;
    const bytes = new Uint8Array(await file.arrayBuffer());
    const ext = (file.name.split(".").pop() ?? "png").toLowerCase();
    const cx = 2743200; // 3 inches in EMU
    let cy = Math.round(cx * 0.6);
    try { const bmp = await createImageBitmap(file); cy = Math.round(cx * (bmp.height / bmp.width)); } catch { /* keep default */ }
    const { runXml } = insertImage(doc.pkg, { bytes, ext, widthEmu: cx, heightEmu: cy, name: file.name }); // media/rel/CT: once, outside reducer
    editParagraph(activeIndex, undefined, (d, p) => write(d, patchParagraph(d.documentXml, { ...p, children: [...p.children, { type: "raw", xml: runXml }] })));
  }, [activeIndex, editParagraph, doc.pkg]);

  const onAddLink = useCallback(() => {
    if (activeIndex == null) return;
    const sel = currentSelection();
    if (!sel || sel.index !== activeIndex || sel.end <= sel.start) { window.alert("Select text to link first."); return; }
    const url = window.prompt("Link URL:");
    if (!url) return;
    const rId = addRelationship(doc.pkg, "word/_rels/document.xml.rels", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", url, "External"); // once, outside reducer
    const s = sel;
    editParagraph(s.index, undefined, (d, p, rangeOf) => write(d, wrapHyperlink(d.documentXml, p, ...rangeOf(s.start, s.end), rId)));
  }, [activeIndex, editParagraph, doc.pkg]);

  // AI assist: rewrite the selection via a product-supplied callback (wire it to Claude). Honors
  // track-changes (the rewrite lands as runs the diff/accept-reject flow can redline).
  const onAi = useCallback(async () => {
    if (activeIndex == null || !onAiRewrite) return;
    const sel = currentSelection();
    if (!sel || sel.index !== activeIndex || sel.end <= sel.start) { window.alert("Select text for the AI to rewrite."); return; }
    const model = allParagraphs(doc.model)[sel.index];
    if (!model) return;
    const selectedText = paragraphText(typedInto(doc, model, paragraphEl(sel.index))).slice(sel.start, sel.end);
    const instruction = window.prompt("AI instruction (e.g. “make it more formal”):");
    if (!instruction) return;
    let result: string;
    try { result = await onAiRewrite(selectedText, instruction); } catch { window.alert("AI request failed."); return; }
    if (result == null) return;
    insertRuns(sel.index, sel, (look) => [{ type: "run", rPr: look, text: result }]);
  }, [activeIndex, onAiRewrite, doc, insertRuns]);

  // Enter → split the active paragraph at the caret (deleting any selection first).
  const splitActive = useCallback(() => {
    if (activeIndex == null) return;
    const el = paragraphEl(activeIndex);
    const sel = currentSelection();
    const start = sel && sel.index === activeIndex ? sel.start : 0;
    const end = sel && sel.index === activeIndex ? sel.end : start;
    const idx = activeIndex;
    pendingSel.current = { index: idx + 1, start: 0, end: 0 };
    const meta = trackMeta();
    commitRead(el, (d) => {
      const model = allParagraphs(d.model)[idx];
      if (!model) return d;
      const cleared = (live: Paragraph): Paragraph => (end > start ? spliceRunRange(live, start, end, []) : live);
      const { paragraph, rangeOf } = edited(model, typedInto(d, model, el), cleared, meta);
      const [p1, p2] = splitParagraph(paragraph, rangeOf(start, start)[0]);
      return write(d, patchSpan(d.documentXml, model.source, emitParagraph(p1) + emitParagraph(p2)));
    });
    setActiveIndex(idx + 1);
  }, [activeIndex, commitRead, track]);

  // Backspace at start of a paragraph → merge it into the previous one.
  const mergeActive = useCallback(() => {
    if (activeIndex == null || activeIndex === 0) return;
    const idx = activeIndex;
    const el = paragraphEl(idx);
    const [before, active] = allParagraphs(doc.model).slice(idx - 1, idx + 1);
    // Only with its neighbour in the same place: the last paragraph of a cell can't swallow the first of the next.
    const isNext = (xml: string, prev: Paragraph, cur: Paragraph): boolean => prev.source.end <= cur.source.start && !xml.slice(prev.source.end, cur.source.start).trim();
    if (!active || !isNext(doc.documentXml, before, active)) return;
    pendingSel.current = { index: idx - 1, start: paragraphLength(before), end: paragraphLength(before) };
    const meta = trackMeta();
    commitRead(el, (d) => {
      const [prev, cur] = allParagraphs(d.model).slice(idx - 1, idx + 1);
      if (!cur || !isNext(d.documentXml, prev, cur)) return d;
      return write(d, patchAll(d.documentXml, [
        { span: prev.source, xml: emitParagraph(mergeParagraphs(prev, edited(cur, typedInto(d, cur, el), (p) => p, meta).paragraph)) },
        { span: cur.source, xml: "" },
      ]));
    });
    setActiveIndex(idx - 1);
  }, [activeIndex, commitRead, track, doc]);

  // Tab / Shift+Tab → indent / outdent (list level or left indent).
  const indentActive = useCallback((delta: number) => {
    if (activeIndex == null) return;
    pendingSel.current = currentSelection();
    editParagraph(activeIndex, (live) => setListLevel(live, delta));
  }, [activeIndex, editParagraph]);

  // What was typed and not committed yet is a step of its own, which is undone first.
  const step = useCallback((type: "undo" | "redo") => {
    pendingSel.current = currentSelection();
    if (activeIndex != null) editParagraph(activeIndex);
    dispatch({ type });
  }, [activeIndex, editParagraph]);

  const onKeyDown = useCallback((e: React.KeyboardEvent) => {
    if (!(e.target as HTMLElement).closest("[data-pi]")) return; // a key in the search field is none of the document's
    if (e.ctrlKey || e.metaKey) {
      const k = e.key.toLowerCase();
      if (k === "z" && !e.shiftKey) { e.preventDefault(); step("undo"); }
      else if (k === "y" || (k === "z" && e.shiftKey)) { e.preventDefault(); step("redo"); }
      else if (k === "b") { e.preventDefault(); onBold(); }
      else if (k === "i") { e.preventDefault(); onItalic(); }
      else if (k === "u") { e.preventDefault(); onUnderline(); }
      return;
    }
    if (activeIndex == null) return;
    if (e.key === "Enter") {
      e.preventDefault();
      const sel = currentSelection();
      if (!e.shiftKey) splitActive();
      else if (sel) insertRuns(activeIndex, sel, (look) => [{ type: "run", rPr: look, text: "\n" }]);
    }
    else if (e.key === "Tab") { e.preventDefault(); indentActive(e.shiftKey ? -1 : 1); }
    else if (e.key === "Backspace" || e.key === "Delete") {
      if (deletionHitsLocked(e.key === "Backspace" ? "back" : "fwd")) { e.preventDefault(); return; }   // protect loop controls
      if (e.key === "Backspace") {
        const sel = currentSelection();
        if (sel && sel.index === activeIndex && sel.start === 0 && sel.end === 0 && activeIndex > 0) { e.preventDefault(); mergeActive(); }
      }
    }
  }, [activeIndex, onBold, onItalic, onUnderline, splitActive, mergeActive, indentActive, insertRuns, step]);

  const doReplace = () => {
    if (!find) return;
    const r = replaceText(doc, find, replace);
    setStatus(r.count ? `Replaced ${r.count}` : "No matches");
    commit(() => r.doc);
  };
  const download = async () => saveAs(await saveBlob(doc), "document.docx");

  // ── render ──
  const sec = doc.model.section;
  const m = sec?.margins ?? {};
  const page = { width: twipsToPx(sec?.pageSize?.width ?? 11906), padding: `${twipsToPx(m.top ?? 1440)}px ${twipsToPx(m.right ?? 1440)}px ${twipsToPx(m.bottom ?? 1440)}px ${twipsToPx(m.left ?? 1440)}px` };
  let pIndex = -1;

  // Render a run's text as one or more spans, decorating host-supplied template tokens as inline
  // pills. The pill is visual only: the span stays editable and (in the editable path) carries
  // data-ri, so the DOM→model commit + caret math are identical to a single plain span. With no
  // `tokenize` (or a single "text" token) this collapses to exactly the previous one-span render.
  const runSpans = (text: string, baseStyle: React.CSSProperties, track: Run["track"], keyBase: string, ri?: number): React.ReactNode[] => {
    const segs = text.split(/([\f\v])/).flatMap((part): EditorToken[] =>
      part === "\f" ? [{ text: part, kind: "field", label: L.pageBreak }] : part === "\v" ? [{ text: part, kind: "field", label: L.columnBreak }]
      : tokenize ? tokenize(part) : [{ text: part, kind: "text" }]);
    return segs.filter((s) => s.text).map((s, si) => {
      if (s.kind === "text") {
        return <span key={`${keyBase}-${si}`} data-ri={ri} style={track ? { ...baseStyle, ...trackCss(track.type) } : baseStyle}>{s.text}</span>;
      }
      // Atomic pill: non-editable, shows the label, but carries the raw {tag} in data-raw so the
      // commit + caret math use the real model text. title surfaces the actual tag on hover.
      const style = { ...baseStyle, ...TOKEN_STYLE[s.kind], cursor: s.kind === "locked" ? "not-allowed" : "default", userSelect: "all" as const };
      return (
        <span key={`${keyBase}-${si}`} data-ri={ri} data-token={s.kind} data-raw={s.text} contentEditable={false} title={s.text}
          style={track ? { ...style, ...trackCss(track.type) } : style}>{s.label ?? s.text}</span>
      );
    });
  };

  const renderInlineStatic = (n: Inline, paraPPr: Paragraph["pPr"], key: number, tableStyleId?: string): React.ReactNode => {
    if (n.type === "run") {
      const css = runCss(effectiveRunProps(ctx.sheet, ctx.numbering, paraPPr, n.rPr, tableStyleId));
      return <React.Fragment key={key}>{runSpans(n.text, css, n.track, String(key))}</React.Fragment>;
    }
    if (n.type === "hyperlink") return <a key={key} style={{ color: "#0563C1", textDecoration: "underline" }}>{n.children.map((c, i) => renderInlineStatic(c, paraPPr, i))}</a>;
    if (n.type === "footnoteRef") return <sup key={key} style={{ color: "#1C5742", fontSize: "0.7em" }}>{n.id}</sup>;
    if (n.type === "math") return <span key={key} dangerouslySetInnerHTML={{ __html: ommlToMathML(n.omml) }} />;
    const src = n.type === "drawing" && n.rEmbed ? resolveImageDataUrl(doc.pkg, n.rEmbed, "word/_rels/document.xml.rels") : undefined;
    return src && n.type === "drawing" ? <img key={key} src={src} alt={n.alt ?? ""} style={{ maxWidth: "100%", ...drawingCss(n.widthEmu, n.heightEmu) }} /> : null;
  };

  const renderParagraph = (p: Paragraph, tableStyleId?: string): React.ReactElement => {
    pIndex += 1;
    const index = pIndex;
    const eff = effectiveParagraphProps(ctx.sheet, ctx.numbering, p.pPr, tableStyleId);
    // Dominant ascii font → the per-font single-line factor (Cambria header vs Calibri body), so cell
    // line heights match the print renderer instead of inflating against docDefaults.
    const firstRun = p.children.find((n): n is Run => n.type === "run");
    const font = effectiveRunProps(ctx.sheet, ctx.numbering, p.pPr, firstRun?.rPr ?? {}, tableStyleId).fonts?.ascii;
    const marker = ctx.markers.get(p);
    const markerEl = marker !== undefined ? <span data-marker contentEditable={false} style={{ ...runCss(markerRunProps(ctx.sheet, ctx.numbering, p.pPr)), userSelect: "none", marginRight: "0.4em" }}>{marker}</span> : null;
    const runs = p.children.filter((n): n is Run => n.type === "run");
    const text = paragraphText(p);
    const shows = { whiteSpace: "pre-wrap", tabSize: "0.5in" } as const;

    if (!isEditable(p)) {
      return <p key={index} style={{ margin: 0, ...shows, ...paragraphCss(eff, font) }}>{markerEl}{p.children.length ? p.children.map((n, i) => renderInlineStatic(n, p.pPr, i, tableStyleId)) : <br />}</p>;
    }
    const version = versionOf(doc.documentXml, p);
    return (
      <p
        key={`${index}:${version}:${state.step}:${remade[index] ?? 0}`}
        data-pi={index}
        data-v={version}
        contentEditable
        suppressContentEditableWarning
        onFocus={() => setActiveIndex(index)}
        onBlur={() => commitBlur(index)}
        onPaste={(e) => onPaste(index, e)}
        style={{ margin: 0, ...shows, outline: activeIndex === index ? "1px solid #1C5742" : "none", borderRadius: 2, ...paragraphCss(eff, font) }}
      >
        {markerEl}
        {runs.flatMap((r, i) => (r.text ? runSpans(r.text, runCss(effectiveRunProps(ctx.sheet, ctx.numbering, p.pPr, r.rPr, tableStyleId)), r.track, String(i), i) : []))}
        {(!text || text.endsWith("\n")) && <br />}
      </p>
    );
  };

  const renderBlock = (b: Block, key: number, tableStyleId?: string): React.ReactElement => {
    if (b.type === "paragraph") return <React.Fragment key={key}>{renderParagraph(b, tableStyleId)}</React.Fragment>;
    const total = b.grid.reduce((a, c) => a + c, 0);
    const grid = resolveTableGrid(b);
    // Effective table borders = table style (e.g. TableGrid) overridden by inline w:tblBorders; cell
    // w:tcBorders override per side below. Cell paragraphs cascade against the table style too — share
    // the exact resolution the print/preview renderer uses (tableCss) so the canvas matches it.
    const styleBorders = resolveTableStyleBorders(ctx.sheet, b.styleId);
    const tb: typeof b.borders = styleBorders || b.borders ? { ...styleBorders, ...b.borders } : undefined;
    const lastRow = grid.length - 1;
    const totalCols = b.grid.length;
    const cellStyleId = b.styleId ?? tableStyleId;   // nested tables keep their own style; else inherit
    return (
      <table key={key} style={{ borderCollapse: "collapse", tableLayout: "fixed", width: total ? twipsToPx(total) : "100%", margin: "0 0 8px" }}>
        {/* w:tblGrid → <colgroup>: without it table-layout:fixed spreads columns EQUALLY, ignoring the
            docx grid (a narrow label + wide content column collapse to uniform stripes). */}
        {total > 0 && (
          <colgroup>
            {b.grid.map((w, i) => <col key={i} style={{ width: `${((w / total) * 100).toFixed(3)}%` }} />)}
          </colgroup>
        )}
        <tbody>
          {grid.map((cells, ri) => {
            return (
              <tr key={ri}>{cells.map((rc, ci) => {
                const firstCol = rc.column === 0;
                const lastCol = rc.column + rc.colSpan >= totalCols;
                const borders = cellBorderStyle(tb, rc.cell.props.borders, { firstRow: ri === 0, lastRow: ri + rc.rowSpan - 1 >= lastRow, firstCol, lastCol });
                return (
                  <td key={ci} colSpan={rc.colSpan > 1 ? rc.colSpan : undefined} rowSpan={rc.rowSpan > 1 ? rc.rowSpan : undefined}
                    style={{ ...borders, background: rc.cell.props.shd ? `#${rc.cell.props.shd}` : undefined, padding: cellPadding(b.cellMargins, rc.cell.props.margins), verticalAlign: rc.cell.props.vAlign === "center" ? "middle" : (rc.cell.props.vAlign ?? "top") }}>
                    {rc.cell.blocks.map((cb, bi) => renderBlock(cb, bi, cellStyleId))}
                  </td>
                );
              })}</tr>
            );
          })}
        </tbody>
      </table>
    );
  };

  const md = (e: React.MouseEvent) => e.preventDefault(); // keep selection/focus on toolbar click
  const sep = <span className="pml-sep" />;
  // Three crisp alignment glyphs (SVG) — far cleaner than the old ⯇/≡/⯈ arrows.
  const alignIcon = (which: "left" | "center" | "right") => {
    const rows: Record<typeof which, [number, number][]> = {
      left:   [[2, 13], [2, 9], [2, 12]],
      center: [[3, 13], [5, 11], [4, 12]],
      right:  [[3, 14], [7, 14], [4, 14]],
    } as any;
    return (
      <svg width="15" height="15" viewBox="0 0 16 16" aria-hidden="true">
        <g stroke="currentColor" strokeWidth="1.5" strokeLinecap="round">
          {rows[which].map(([x1, x2], i) => <line key={i} x1={x1} y1={4 + i * 4} x2={x2} y2={4 + i * 4} />)}
        </g>
      </svg>
    );
  };

  return (
    <div className="pml-editor" onKeyDown={onKeyDown}>
      <style>{PML_TOOLBAR_CSS}</style>
      <div className="pml-tb">
        <div className="pml-grp">
          <button className="pml-btn" onMouseDown={md} onClick={() => step("undo")} disabled={!state.past.length} title={`${L.undo} (Ctrl+Z)`}><span className="pml-ico">↶</span></button>
          <button className="pml-btn" onMouseDown={md} onClick={() => step("redo")} disabled={!state.future.length} title={`${L.redo} (Ctrl+Y)`}><span className="pml-ico">↷</span></button>
        </div>
        {sep}
        <div className="pml-grp">
          <button className="pml-btn pml-b" onMouseDown={md} onClick={onBold} title={`${L.bold} (Ctrl+B)`}>B</button>
          <button className="pml-btn pml-i" onMouseDown={md} onClick={onItalic} title={`${L.italic} (Ctrl+I)`}>I</button>
          <button className="pml-btn pml-u" onMouseDown={md} onClick={onUnderline} title={`${L.underline} (Ctrl+U)`}>U</button>
        </div>
        {sep}
        <div className="pml-grp">
          <button className="pml-btn" onMouseDown={md} onClick={() => format((p) => setAlignment(p, "left"), (p) => setAlignment(p, "left"))} title={L.alignLeft}>{alignIcon("left")}</button>
          <button className="pml-btn" onMouseDown={md} onClick={() => format((p) => setAlignment(p, "center"), (p) => setAlignment(p, "center"))} title={L.alignCenter}>{alignIcon("center")}</button>
          <button className="pml-btn" onMouseDown={md} onClick={() => format((p) => setAlignment(p, "right"), (p) => setAlignment(p, "right"))} title={L.alignRight}>{alignIcon("right")}</button>
        </div>
        {sep}
        {/* Font family + size — custom dropdowns (onMouseDown preventDefault keeps the editor selection,
            so the choice applies to the current selection like B/I/U). */}
        <div className="pml-grp" style={{ position: "relative" }}>
          <button className="pml-btn pml-text" onMouseDown={(e) => { e.preventDefault(); setTtMenu(ttMenu === "font" ? null : "font"); }} title={L.font}>{L.font} ▾</button>
          <button className="pml-btn pml-text" onMouseDown={(e) => { e.preventDefault(); setTtMenu(ttMenu === "size" ? null : "size"); }} title={L.size}>{L.size} ▾</button>
          {ttMenu && <div className="pml-ovl" onMouseDown={(e) => { e.preventDefault(); setTtMenu(null); }} />}
          {ttMenu === "font" && (
            <div className="pml-menu">
              {fontChoices.map((f) => <button key={f} className="pml-menu-item" style={{ fontFamily: f }} onMouseDown={(e) => { e.preventDefault(); onFont(f); setTtMenu(null); }}>{f}</button>)}
            </div>
          )}
          {ttMenu === "size" && (
            <div className="pml-menu">
              {SIZE_CHOICES.map((s) => <button key={s} className="pml-menu-item" onMouseDown={(e) => { e.preventDefault(); onFontSize(s); setTtMenu(null); }}>{s}</button>)}
            </div>
          )}
        </div>
        {sep}
        <div className="pml-grp">
          <input className="pml-field" placeholder={L.find} value={find} onChange={(e) => setFind(e.target.value)} style={{ width: 90 }} />
          <input className="pml-field" placeholder={L.replace} value={replace} onChange={(e) => setReplace(e.target.value)} style={{ width: 90 }} />
          <button className="pml-btn pml-text" onClick={doReplace}>{L.replace}</button>
        </div>
        {sep}
        <div className="pml-grp">
          <label className="pml-chk" title="Record edits as tracked changes"><input type="checkbox" checked={track} onChange={(e) => setTrack(e.target.checked)} /> {L.track}</label>
          <button className="pml-btn pml-text" onClick={() => commit((d) => acceptAllChanges(d))} title="Accept all tracked changes">{L.accept}</button>
          <button className="pml-btn pml-text" onClick={() => commit((d) => rejectAllChanges(d))} title="Reject all tracked changes">{L.reject}</button>
          <button
            className="pml-btn"
            onMouseDown={md}
            title={L.comment}
            onClick={() => {
              if (activeIndex == null) return;
              const sel = currentSelection(); // capture before the modal prompt collapses it
              const text = window.prompt(L.commentPrompt);
              if (!text) return;
              const isRange = sel && sel.index === activeIndex && sel.end > sel.start;
              editParagraph(activeIndex, undefined, (d, _p, rangeOf) => (isRange
                ? addCommentToRange(d, activeIndex, ...rangeOf(sel.start, sel.end), { author: "You", text })
                : addCommentToParagraph(d, activeIndex, { author: "You", text })));
            }}
          ><span className="pml-ico">🗨</span></button>
        </div>
        {sep}
        <div className="pml-grp">
          {onAiRewrite && <button className="pml-btn pml-ai" onMouseDown={md} onClick={() => void onAi()} title="AI: rewrite the selection">✦ {L.ai}</button>}
          <button className="pml-btn pml-text" onMouseDown={md} onClick={() => fileInputRef.current?.click()} title={L.image}>{L.image}</button>
          <button className="pml-btn pml-text" onMouseDown={md} onClick={onAddLink} title={L.link}>{L.link}</button>
        </div>
        {sep}
        <div className="pml-grp" title="Table (inside a table cell)">
          <button className="pml-btn pml-text" onMouseDown={md} onClick={() => tableOp(insertRowAfter)} title={L.addRow}>+R</button>
          <button className="pml-btn pml-text" onMouseDown={md} onClick={() => tableOp(deleteRow)} title={L.delRow}>−R</button>
          <button className="pml-btn pml-text" onMouseDown={md} onClick={() => tableOp((x, t) => appendColumn(x, t))} title={L.addCol}>+C</button>
          <button className="pml-btn pml-text" onMouseDown={md} onClick={() => tableOp((x, t, _row, column) => deleteColumn(x, t, column))} title={L.delCol}>−C</button>
        </div>
        <input ref={fileInputRef} type="file" accept="image/*" style={{ display: "none" }} onChange={(e) => { const f = e.target.files?.[0]; if (f) void onInsertImage(f); e.target.value = ""; }} />
        <span style={{ flex: 1 }} />
        {status && <span className="pml-status">{status}</span>}
        <button className="pml-btn pml-primary" onClick={download} title={L.download}>{L.download}</button>
      </div>

      <div className="pml-stage">
        <div ref={canvasWrapRef} style={{ position: "relative" }}>
          <div id="docx-editor-canvas" style={{ width: page.width, background: "#fff", boxShadow: "0 2px 12px rgba(0,0,0,0.12)", borderRadius: 2, padding: page.padding, boxSizing: "border-box", fontFamily: "Calibri, Carlito, sans-serif", fontSize: "11pt", lineHeight: 1.15, color: "#000" }}>
            {doc.model.body.map((b, i) => renderBlock(b, i))}
          </div>
          {cursorRects.map((c) => (
            <div key={c.id} style={{ position: "absolute", top: c.top, left: c.left, pointerEvents: "none", zIndex: 4 }}>
              <div style={{ width: 2, height: c.height, background: c.color }} />
              <div style={{ position: "absolute", top: -13, left: 0, background: c.color, color: "#fff", fontSize: 9, lineHeight: "12px", padding: "0 3px", borderRadius: 2, whiteSpace: "nowrap" }}>{c.name}</div>
            </div>
          ))}
        </div>
        {comments.length > 0 && (
          <aside id="docx-comments" style={{ width: 240, fontSize: 12 }}>
            <div style={{ fontWeight: 600, color: "#5b635f", margin: "4px 0 8px" }}>Comments ({comments.length})</div>
            {comments.map((c) => (
              <div key={c.id} style={{ background: "#fff", border: "1px solid #e0dacd", borderRadius: 6, padding: "8px 10px", marginBottom: 8 }}>
                <div style={{ fontWeight: 600 }}>{c.author ?? "—"}</div>
                <div style={{ color: "#333", marginTop: 2 }}>{c.text}</div>
              </div>
            ))}
          </aside>
        )}
      </div>
    </div>
  );
}
