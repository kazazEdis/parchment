// Faults found by reading the whole engine, one test each.
import type { ReactElement } from "react";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { getPartText } from "../src/opc";
import { addCommentToParagraph, openDocx } from "../src/doc";
import { addComment } from "../src/comments";
import { insertImage } from "../src/imageInsert";
import { linkHref } from "../src/images";
import { renderText, endsWithPageBreak, isFloatingOnly } from "../src/inlineContent";
import { parseDocument, type Paragraph } from "../src/model";
import { addRelationship } from "../src/opcParts";
import { ommlToMathML } from "../src/math";
import { parseNumbering } from "../src/numbering";
import { assignListNumbers } from "../src/resolve";
import { unescapeXml } from "../src/xml";

const body = (inner: string): string => `<w:document><w:body>${inner}</w:body></w:document>`;

async function made(inner = "<w:p/>") {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<Types><Default Extension="xml" ContentType="application/xml"/></Types>`);
  zip.file("word/document.xml", body(inner));
  return openDocx(await zip.generateAsync({ type: "uint8array" }));
}

describe("numbering", () => {
  const lvl = (i: number, text: string, more = ""): string => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>${more}<w:lvlText w:val="${text}"/></w:lvl>`;
  const numbered = (restart: string, ...items: [num: number, level: number][]): string[] => {
    const numbering = parseNumbering(`<w:numbering><w:abstractNum w:abstractNumId="0">${lvl(0, "%1.")}${lvl(1, "%1.%2", restart)}${lvl(2, "%1.%2.%3")}</w:abstractNum>`
      + `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>`
      + `<w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>`);
    const doc = parseDocument(body(items.map(([num, level]) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${num}"/></w:numPr></w:pPr></w:p>`).join("")));
    return [...assignListNumbers(doc, numbering).values()];
  };
  it("lists of one definition count on, unless the second has its own start", () => {
    expect(numbered("", [1, 0], [2, 0], [3, 0], [3, 0])).toEqual(["1.", "2.", "1.", "2."]);
  });
  it("a level that hasn't begun shows its start", () => {
    expect(numbered("", [1, 0], [1, 1], [1, 2], [1, 0], [1, 2])).toEqual(["1.", "1.1", "1.1.1", "2.", "2.1.1"]);
  });
  it("a level that never starts again counts on", () => {
    expect(numbered(`<w:lvlRestart w:val="0"/>`, [1, 0], [1, 1], [1, 0], [1, 1])).toEqual(["1.", "1.1", "2.", "2.2"]);
  });
});

describe("new parts of the package", () => {
  it("Word finds the first comment: its part has a relationship and a type, once", async () => {
    const doc = addCommentToParagraph(addCommentToParagraph(await made(), 0, { text: "a" }), 0, { text: "b" });
    expect(getPartText(doc.pkg, "word/_rels/document.xml.rels")!.match(/comments\.xml/g)).toHaveLength(1);
    expect(getPartText(doc.pkg, "[Content_Types].xml")!.match(/PartName="\/word\/comments\.xml"/g)).toHaveLength(1);
    expect(doc.commentsXml.match(/<w:comment /g)).toHaveLength(2);
  });
  it("an empty part is filled, not followed by a second root", () => {
    const def = { id: "0", text: "a" };
    expect(addComment(`<w:comments xmlns:w="w"/>`, def)).toMatch(/^<w:comments xmlns:w="w"><w:comment .*<\/w:comment><\/w:comments>$/);
  });
  it("a new picture has a number of its own", async () => {
    const { pkg } = await made(`<w:p><w:r><w:drawing><wp:inline><wp:docPr id="7" name="a"/></wp:inline></w:drawing></w:r></w:p>`);
    expect(insertImage(pkg, { bytes: new Uint8Array(1), ext: "png", widthEmu: 1, heightEmu: 1 }).runXml).toContain(`<wp:docPr id="8"`);
  });
});

describe("page breaks", () => {
  const p = (inner: string) => parseDocument(body(`<w:p>${inner}</w:p>`)).body[0] as Paragraph;
  it("within a paragraph mark the place, at its end the paragraph", () => {
    const shape = (text: string, isLast = false) => (renderText(text, isLast) as ReactElement<{ children?: string }>[]).map((el) => el.props.children ?? (typeof el.type === "string" ? el.type : "mark"));
    expect(shape("a\fb")).toEqual(["a", "br", "mark", "b"]);
    expect(shape("a\f", true)).toEqual(["a", "br"]);
    expect(endsWithPageBreak(p(`<w:r><w:br w:type="page"/></w:r><w:bookmarkEnd w:id="1"/>`))).toBe(true);
    expect(endsWithPageBreak(p(`<w:r><w:br/></w:r>`))).toBe(false);
  });
  it("a bookmark beside a floating picture takes no line", () => {
    expect(isFloatingOnly(p(`<w:bookmarkStart w:id="1"/><w:r><w:drawing><wp:anchor/></w:drawing></w:r>`))).toBe(true);
  });
});

describe("a document can't bring code into the page", () => {
  it("in a formula", () => {
    const html = ommlToMathML(`<m:oMath><m:r><m:t>&lt;img src=x onerror=alert(1)&gt;</m:t></m:r><m:nary><m:naryPr><m:chr m:val="&lt;b&gt;"/></m:naryPr></m:nary></m:oMath>`);
    expect(html).toContain("&lt;img src=x onerror=alert(1)&gt;");
    expect(html).not.toMatch(/<(img|b)\b/);
  });
  it("in a link", async () => {
    const { pkg } = await made();
    const link = (target: string) => linkHref(pkg, { rId: addRelationship(pkg, "word/_rels/document.xml.rels", "hyperlink", target, "External") });
    expect(link("https://example.com/?a=1&b=2")).toBe("https://example.com/?a=1&b=2");
    expect(link("javascript:alert(1)")).toBeUndefined();
  });
});

it("a character that doesn't exist stays as it was written", () => {
  expect(unescapeXml("&#x110000;&#65;")).toBe("&#x110000;A");
});
