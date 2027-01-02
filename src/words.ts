// Word-level comparison of two texts: the base of redlines, and of putting back what the editor doesn't show.

/** Tokenize into word and whitespace tokens (whitespace kept so spacing survives the diff). */
export function tokenize(s: string): string[] {
  return s.match(/\s+|\S+/g) ?? [];
}

export type Seg = { type: "eq" | "del" | "ins"; text: string };

// A table larger than this takes seconds to fill. Then the whole middle counts as rewritten.
const MOST_COMPARED = 4_000_000;

/** Longest-common-subsequence diff over token arrays → a coalesced edit script. */
export function diffTokens(a: string[], b: string[]): Seg[] {
  const out: Seg[] = [];
  const push = (type: Seg["type"], text: string): void => {
    const last = out[out.length - 1];
    if (last && last.type === type) last.text += text;
    else out.push({ type, text });
  };
  // What is the same at both ends needs no table.
  let head = 0;
  while (head < a.length && head < b.length && a[head] === b[head]) head++;
  let tail = 0;
  while (tail < a.length - head && tail < b.length - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++;
  const n = a.length - tail;
  const m = b.length - tail;
  for (let k = 0; k < head; k++) push("eq", a[k]);
  let i = head;
  let j = head;
  if ((n - head) * (m - head) <= MOST_COMPARED) {
    const dp: number[][] = Array.from({ length: n + 1 - head }, () => new Array<number>(m + 1 - head).fill(0));
    const at = (x: number, y: number): number => dp[x - head][y - head];
    for (let x = n - 1; x >= head; x--) {
      for (let y = m - 1; y >= head; y--) dp[x - head][y - head] = a[x] === b[y] ? at(x + 1, y + 1) + 1 : Math.max(at(x + 1, y), at(x, y + 1));
    }
    while (i < n && j < m) {
      if (a[i] === b[j]) { push("eq", a[i]); i++; j++; }
      else if (at(i + 1, j) >= at(i, j + 1)) push("del", a[i++]);
      else push("ins", b[j++]);
    }
  }
  while (i < n) push("del", a[i++]);
  while (j < m) push("ins", b[j++]);
  for (let k = n; k < a.length; k++) push("eq", a[k]);
  return out;
}

export type Part = { type: "same"; length: number } | { type: "change"; removed: number; added: number };

// An emoji is two characters for the browser. Half of one is no character at all.
const splitsPair = (s: string, at: number): boolean => /[\uD800-\uDBFF]/.test(s[at - 1] ?? "") && /[\uDC00-\uDFFF]/.test(s[at] ?? "");

/** What of `a` is the same in `b`, in lengths: word by word, and within a changed word only what differs. */
export function diffWords(a: string, b: string): Part[] {
  const out: Part[] = [];
  const same = (length: number): void => {
    const last = out[out.length - 1];
    if (last?.type === "same") last.length += length;
    else if (length) out.push({ type: "same", length });
  };
  const changed = (from: string, to: string): void => {
    let head = 0;
    while (head < from.length && head < to.length && from[head] === to[head]) head++;
    while (head && (splitsPair(from, head) || splitsPair(to, head))) head--;
    let tail = 0;
    while (tail < from.length - head && tail < to.length - head && from[from.length - 1 - tail] === to[to.length - 1 - tail]) tail++;
    while (tail && (splitsPair(from, from.length - tail) || splitsPair(to, to.length - tail))) tail--;
    same(head);
    out.push({ type: "change", removed: from.length - head - tail, added: to.length - head - tail });
    same(tail);
  };
  let gone = "";
  let fresh = "";
  const settle = (): void => { if (gone || fresh) changed(gone, fresh); gone = fresh = ""; };
  for (const seg of diffTokens(tokenize(a), tokenize(b))) {
    if (seg.type === "del") gone += seg.text;
    else if (seg.type === "ins") fresh += seg.text;
    else { settle(); same(seg.text.length); }
  }
  settle();
  return out;
}
