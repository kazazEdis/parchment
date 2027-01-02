// An edited paragraph keeps everything that the edit was not about.
import { describe, expect, it } from "vitest";
import { acceptChanges, formatRange, isEditable, lookAt, recorded, mergeParagraphs, rejectChanges, replaceInParagraph, setAlignment, splitParagraph, spliceRunRange, withTypedRuns } from "../src/edit";
import { redlineParagraph } from "../src/diff";
import { wrapHyperlink } from "../src/linkEdit";
import { wrapCommentRange, wrapParagraphComment } from "../src/comments";
import { insertBookmark } from "../src/bookmarks";
import { parseDocument, paragraphText, type Paragraph, type Run } from "../src/model";
import { emitParagraph } from "../src/serialize";

const body = (inner: string): string => `<w:document><w:body>${inner}</w:body></w:document>`;
const para = (inner: string): Paragraph => parseDocument(body(`<w:p>${inner}</w:p>`)).body[0] as Paragraph;
const t = (text: string, rPr = ""): string => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const typed = (p: Paragraph, text: string): Paragraph => withTypedRuns(p, [{ type: "run", rPr: (p.children.find((n) => n.type === "run") as Run).rPr, text }]);

const TABS = `<w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs>`;
const PICT = `<w:r><w:pict><v:shape id="a"><v:imagedata r:id="rId9"/></v:shape></w:pict></w:r>`;
const DRAWING = `<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline><wp:extent cx="10" cy="20"/><a:blip r:embed="rId4"/></wp:inline></w:drawing></w:r>`;
const OPEN = `<w:bookmarkStart w:id="1" w:name="here"/>`;
const CLOSE = `<w:bookmarkEnd w:id="1"/>`;
const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instr: string, result: string): string => `${fld("begin")}<w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r>${fld("separate")}${result}${fld("end")}`;

describe("what isn't edited is written as it was read", () => {
  it.each([
    ["tab stops, borders, language", `<w:pPr><w:pStyle w:val="A"/><w:pBdr><w:top w:val="single"/></w:pBdr>${TABS}<w:contextualSpacing/><w:jc w:val="both"/></w:pPr>${t("a", `<w:b/><w:lang w:val="hr-HR"/>`)}`],
    ["an older picture", t("a") + PICT + t("b")],
    ["a picture", t("a") + DRAWING],
    ["bookmarks and comments", `${OPEN}${t("a")}${CLOSE}<w:commentRangeStart w:id="0"/>${t("b")}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`],
    ["a field and a control", field(" REF x ", t("5")) + `<w:sdt><w:sdtPr><w:tag w:val="q"/></w:sdtPr><w:sdtContent>${t("c")}</w:sdtContent></w:sdt><w:fldSimple w:instr="AUTHOR">${t("d")}</w:fldSimple>`],
    ["a symbol and breaks", `<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:noBreakHyphen/></w:r>`],
    ["a page number without a value", field("PAGE", "")],
    ["a link with a tooltip", `<w:hyperlink r:id="rId3" w:tooltip="x" w:history="1">${t("a")}</w:hyperlink>`],
    ["an empty run", t("", "<w:b/>")],
    ["a deleted picture", `<w:del w:id="3" w:author="A">${DRAWING}</w:del>`],
  ])("%s", (_, inner) => expect(emitParagraph(para(inner))).toBe(`<w:p>${inner}</w:p>`));

  it("a change of one property leaves the others, in the order Word needs", () => {
    const p = para(`<w:pPr>${TABS}<w:spacing w:after="0" w:beforeAutospacing="1"/><w:rPr><w:lang w:val="hr-HR"/></w:rPr></w:pPr>${t("a", `<w:color w:val="FF0000" w:themeColor="accent1"/><w:lang w:val="hr-HR"/>`)}`);
    const xml = emitParagraph(formatRange(setAlignment(p, "center"), 0, 1, { bold: true, fontSize: 12 }));
    expect(xml).toBe(`<w:p><w:pPr>${TABS}<w:spacing w:after="0" w:beforeAutospacing="1"/><w:jc w:val="center"/><w:rPr><w:lang w:val="hr-HR"/></w:rPr></w:pPr>${t("a", `<w:b/><w:color w:val="FF0000" w:themeColor="accent1"/><w:sz w:val="24"/><w:lang w:val="hr-HR"/>`)}</w:p>`);
  });
  it("the properties in a record of changes aren't taken for its own", () => {
    const p = para(t("a", `<w:rPrChange w:id="1" w:author="A"><w:rPr><w:b/></w:rPr></w:rPrChange>`));
    expect((p.children[0] as Run).rPr.bold).toBeUndefined();
  });
  it("a paragraph keeps its own id in the file", () => {
    const p = parseDocument(body(`<w:p w14:paraId="1A">${t("a")}</w:p>`)).body[0] as Paragraph;
    expect(emitParagraph(p)).toContain(`<w:p w14:paraId="1A">`);
    expect(splitParagraph(p, 0).map((x) => x.openTag)).toEqual([`<w:p w14:paraId="1A">`, undefined]);
  });
  it("leaves out characters that no XML file can hold", () => {
    expect(emitParagraph(typed(para(t("a")), "a\u0002\uD800b😀"))).toContain(">ab😀<");
  });
});

describe("typing", () => {
  const p = para(t("Total ") + OPEN + t("12", "<w:b/>") + CLOSE + PICT + t(" EUR"));

  it("gives the same paragraph back when nothing was typed", () => {
    expect(withTypedRuns(p, p.children.filter((n): n is Run => n.type === "run"))).toBe(p);
  });
  it("keeps what isn't shown in its place", () => {
    const xml = emitParagraph(typed(p, "Grand Total 12 EUR!"));
    expect(xml.indexOf("Total ")).toBeLessThan(xml.indexOf(OPEN));
    expect(xml.indexOf(CLOSE)).toBeLessThan(xml.indexOf(" EUR!"));
    expect(xml).toContain(CLOSE + PICT);
  });
  it("keeps it when all text is deleted, and the look for the next text", () => {
    const empty = withTypedRuns(para(t("a", "<w:b/>") + PICT), []);
    expect(emitParagraph(empty)).toBe(`<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>${PICT}</w:p>`);
  });
  it("looks like the empty run that it is typed into", () => {
    expect(lookAt(para(t("", "<w:b/>")), 0).bold).toBe(true);
  });
  it("text before a field stays outside it, a new value inside", () => {
    const f = para(t("No ") + field("REF x", t("5")));
    expect(emitParagraph(typed(f, "No. 5"))).toMatch(/No\. .*begin.*separate.*>5</);
    expect(emitParagraph(typed(f, "No 67"))).toMatch(/No .*begin.*separate.*>67<.*end/);
  });
  it("counts an emoji as the browser does", () => {
    const e = para(t("😀 {x} 😀"));
    expect(paragraphText(replaceInParagraph(e, "{x}", "1").paragraph)).toBe("😀 1 😀");
    expect(paragraphText(spliceRunRange(e, 3, 6, []))).toBe("😀  😀");
    expect(paragraphText(withTypedRuns(e, [{ type: "run", rPr: {}, text: "😁 {x} 😀" }]))).toBe("😁 {x} 😀");
  });
  it("in a deleted passage isn't deleted itself", () => {
    const d = para(`<w:del w:id="1">${`<w:r><w:delText>old</w:delText></w:r>`}</w:del>`);
    const run = d.children[0] as Run;
    const out = withTypedRuns(d, [{ ...run, text: "old new" }]);
    expect(out.children.map((n) => [(n as Run).text, (n as Run).track?.type])).toEqual([["old", "del"], [" new", undefined]]);
  });
});

describe("tracked changes", () => {
  it("keep the formatting of each part and the changes that were there", () => {
    const p = para(t("one ", "<w:b/>") + t("two ", "<w:i/>") + `<w:ins w:id="4" w:author="B">${t("three")}</w:ins>` + PICT);
    const out = redlineParagraph(p, "one 2 three", { author: "You" });
    expect(out.children.map((n) => (n.type === "run" ? [n.text, n.track?.type, n.track?.author, !!n.rPr.bold, !!n.rPr.italic] : n.type))).toEqual([
      ["one ", undefined, undefined, true, false], ["two", "del", "You", false, true], ["2", "ins", "You", false, true],
      [" ", undefined, undefined, false, true], ["three", "ins", "B", false, false], "raw",
    ]);
  });
  it("accepting and rejecting covers pictures and formatting", () => {
    const p = para(`<w:pPr><w:jc w:val="center"/><w:pPrChange w:id="1" w:author="A"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr>`
      + t("a", `<w:b/><w:rPrChange w:id="2" w:author="A"><w:rPr><w:i/></w:rPr></w:rPrChange>`) + `<w:ins w:id="3">${DRAWING}</w:ins>`);
    expect(emitParagraph(acceptChanges(p))).toBe(`<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${t("a", "<w:b/>")}${DRAWING}</w:p>`);
    expect(emitParagraph(rejectChanges(p))).toBe(`<w:p><w:pPr><w:jc w:val="left"/></w:pPr>${t("a", "<w:i/>")}</w:p>`);
  });
});

describe("find and replace", () => {
  it("leaves pictures and links, and finds text in a link and across a bookmark", () => {
    const p = para(t("{a") + OPEN + t("}") + DRAWING + `<w:hyperlink r:id="rId1">${t("see {a}")}</w:hyperlink>`);
    const { paragraph, count } = replaceInParagraph(p, "{a}", "X");
    expect(count).toBe(2);
    expect(emitParagraph(paragraph)).toBe(`<w:p>${t("X")}${OPEN}${DRAWING}<w:hyperlink r:id="rId1">${t("see X")}</w:hyperlink></w:p>`);
  });
  it("doesn't find text that a picture stands in", () => {
    expect(replaceInParagraph(para(t("a") + DRAWING + t("b")), "ab", "x").count).toBe(0);
  });
});

describe("splitting and joining", () => {
  const SECT = `<w:sectPr><w:pgSz w:w="1" w:h="2"/></w:sectPr>`;
  const sect = (inner: string): Paragraph => para(`<w:pPr><w:jc w:val="center"/>${SECT}</w:pPr>${inner}`);

  it("a section ends once, after the second half", () => {
    const [a, b] = splitParagraph(sect(t("ab")), 1).map(emitParagraph);
    expect([a, b].map((x) => x.includes(SECT))).toEqual([false, true]);
    expect(emitParagraph(mergeParagraphs(para(t("x")), sect(t("y"))))).toBe(`<w:p><w:pPr>${SECT}</w:pPr>${t("x")}${t("y")}</w:p>`);
  });
  it("a field or control that is cut becomes text, one beside the cut stays", () => {
    const p = para(field("REF x", t("12")) + t("3"));
    expect(splitParagraph(p, 1).map(emitParagraph)).toEqual([`<w:p>${t("1")}</w:p>`, `<w:p>${t("2")}${t("3")}</w:p>`]);
    expect(splitParagraph(p, 2).map(emitParagraph)).toEqual([`<w:p>${field("REF x", t("12"))}</w:p>`, `<w:p>${t("3")}</w:p>`]);
    expect(splitParagraph(p, 0).map(emitParagraph)).toEqual([`<w:p></w:p>`, `<w:p>${field("REF x", t("12"))}${t("3")}</w:p>`]);
  });
});

describe("links and comments", () => {
  const p = para(`<w:pPr>${TABS}</w:pPr>${OPEN}${t("abc")}${CLOSE}`);
  const xml = body(`<w:p><w:pPr>${TABS}</w:pPr>${OPEN}${t("abc")}${CLOSE}</w:p>`);

  it("take in the chosen text and leave the rest", () => {
    expect(isEditable(p)).toBe(true);
    expect(wrapHyperlink(xml, p, 1, 2, "rId7")).toBe(body(`<w:p><w:pPr>${TABS}</w:pPr>${OPEN}${t("a")}<w:hyperlink r:id="rId7">${t("b")}</w:hyperlink>${t("c")}${CLOSE}</w:p>`));
    expect(wrapCommentRange(xml, p, 1, 3, "5")).toContain(`${t("a")}<w:commentRangeStart w:id="5"/>${t("bc")}${CLOSE}<w:commentRangeEnd w:id="5"/>`);
  });
  it("a comment on an empty paragraph", () => {
    const empty = body("<w:p/>");
    expect(parseDocument(wrapParagraphComment(empty, parseDocument(empty).body[0] as Paragraph, "0")).body).toHaveLength(1);
    expect(wrapParagraphComment(empty, parseDocument(empty).body[0] as Paragraph, "0")).toContain("commentReference");
  });
});

describe("fields and controls stay whole", () => {
  const sdt = (inner: string): string => `<w:sdt><w:sdtPr/><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const PAGE = field("PAGE", t("1"));
  const edit = (inner: string, change: (xml: string, p: Paragraph) => string): string => {
    const out = change(body(`<w:p>${inner}</w:p>`), para(inner));
    return out.slice(body("").indexOf("</w:body>") + 5, out.lastIndexOf("</w:p>"));
  };

  it("when the cut is where an empty field ends a control", () => {
    const index = `${fld("begin")}<w:r><w:instrText>XE "T"</w:instrText></w:r>${fld("end")}`;
    expect(splitParagraph(para(sdt(t("Text") + index)), 4).map(emitParagraph)).toEqual([`<w:p>${sdt(t("Text") + index)}</w:p>`, "<w:p></w:p>"]);
  });
  it("only what the cut goes through becomes text", () => {
    expect(splitParagraph(para(sdt(t("P ") + PAGE + t(" abcd"))), 5).map(emitParagraph)).toEqual([`<w:p>${t("P ")}${PAGE}${t(" a")}</w:p>`, `<w:p>${t("bcd")}</w:p>`]);
  });
  it("around a comment, a bookmark and a link", () => {
    const inner = sdt(t("one two"));
    expect(edit(inner, (xml, p) => insertBookmark(xml, p, 0, 3, "7", "b"))).toContain(`${t("one")}<w:bookmarkEnd w:id="7"/>${t(" two")}</w:sdtContent>`);
    expect(edit(inner, (xml, p) => wrapCommentRange(xml, p, 4, 7, "7"))).toContain("</w:sdtContent></w:sdt>");
    for (const [s, e] of [[0, 3], [2, 5], [4, 7]]) expect(edit(inner, (xml, p) => wrapHyperlink(xml, p, s, e, "rId1"))).toMatch(/^<w:sdt>.*<w:sdtContent>.*<w:hyperlink.*<\/w:hyperlink>.*<\/w:sdtContent><\/w:sdt>$/);
    expect(edit(t("a") + field("REF x", t("bc")), (xml, p) => wrapHyperlink(xml, p, 1, 2, "rId1"))).toMatch(/begin.*separate.*<w:hyperlink.*>b<.*<\/w:hyperlink>.*>c<.*end/);
    expect(edit(t("a") + sdt(t("bc")), (xml, p) => wrapHyperlink(xml, p, 0, 2, "rId1"))).toBe(`<w:hyperlink r:id="rId1">${t("a")}${t("b")}</w:hyperlink>${t("c")}`);
  });
  it("when a deletion is recorded and rejected", () => {
    const inner = t("See ") + field("REF x", t("5")) + t(" now");
    for (const left of ["", "See "]) expect(emitParagraph(rejectChanges(redlineParagraph(para(inner), left, { author: "You" })))).toBe(`<w:p>${inner}</w:p>`);
    expect(emitParagraph(acceptChanges(redlineParagraph(para(inner), "See 67 now", { author: "You" })))).toBe(`<w:p>${inner.replace(">5<", ">67<")}</w:p>`);
  });
});

describe("more about tracked changes", () => {
  it("a place on the page is found again in the text with the deletions", () => {
    const { paragraph, rangeOf } = recorded(para(t("old text here")), [{ type: "run", rPr: {}, text: "text here" }], { author: "You" });
    const [s, e] = rangeOf(0, 4);
    expect(paragraphText(paragraph).slice(s, e)).toBe("text");
  });
  it("one's own proposal goes when deleted, another's stays as proposed and deleted", () => {
    const ins = (author: string): string => `<w:ins w:id="1" w:author="${author}">${t("new")}</w:ins>`;
    expect(emitParagraph(redlineParagraph(para(t("a ") + ins("You")), "a ", { author: "You" }))).toBe(`<w:p>${t("a ")}</w:p>`);
    const other = redlineParagraph(para(t("a ") + ins("Ana")), "a ", { author: "You" });
    expect(emitParagraph(other)).toMatch(/<w:ins [^>]*Ana[^>]*><w:del [^>]*You[^>]*>.*<w:delText[^>]*>new/);
    expect(emitParagraph(rejectChanges(other))).toBe(`<w:p>${t("a ")}</w:p>`);
    const again = parseDocument(body(emitParagraph(other))).body[0] as Paragraph;
    expect(emitParagraph(again)).toBe(emitParagraph(other));
  });
  it("cover formulas, and keep the record of a new paragraph first in its mark", () => {
    const math = `<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>`;
    expect(emitParagraph(acceptChanges(para(`<w:del w:id="1">${math}</w:del>`)))).toBe("<w:p></w:p>");
    const p = para(`<w:pPr><w:rPr><w:ins w:id="1"/><w:b/><w:rPrChange w:id="2"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr></w:pPr>${t("a", "<w:u/>")}`);
    expect(emitParagraph(rejectChanges(p))).toContain(`<w:rPr><w:ins w:id="1"/><w:i/></w:rPr></w:pPr>`);
    expect(emitParagraph(withTypedRuns(p, []))).toContain(`<w:pPr><w:rPr><w:ins w:id="1"/><w:u/><w:rPrChange`);
  });
});

it("a break beside a floating picture stays one", () => {
  const inner = `<w:r><w:br w:type="textWrapping" w:clear="all"/></w:r>${t("a")}`;
  expect(emitParagraph(setAlignment(para(inner), "left"))).toContain(inner);
});
