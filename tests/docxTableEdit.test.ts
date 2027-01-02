import { describe, it, expect } from "vitest";
import { parseDocument, paragraphText, type Table, type Paragraph as P } from "../src/model";
import { resolveTableGrid } from "../src/table";
import { insertRowAfter, deleteRow, appendColumn, deleteColumn, findTableContext } from "../src/tableEdit";

const DOC =
  `<w:document><w:body><w:tbl>` +
  `<w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid>` +
  `<w:tr><w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc></w:tr>` +
  `<w:tr><w:tc><w:p><w:r><w:t>A2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc></w:tr>` +
  `</w:tbl></w:body></w:document>`;

const table = (xml: string): Table => parseDocument(xml).body[0] as Table;
const cellText = (t: Table, r: number, c: number): string => paragraphText(t.rows[r].cells[c].blocks[0] as P);

describe("tableEdit: rows", () => {
  it("inserts a blank row after the given row", () => {
    const t = table(insertRowAfter(DOC, table(DOC), 0));
    expect(t.rows).toHaveLength(3);
    expect(cellText(t, 0, 0)).toBe("A1"); // original
    expect(cellText(t, 1, 0)).toBe(""); // new blank row
    expect(cellText(t, 2, 0)).toBe("A2");
  });

  it("deletes a row (keeping at least one)", () => {
    const t = table(deleteRow(DOC, table(DOC), 0));
    expect(t.rows).toHaveLength(1);
    expect(cellText(t, 0, 0)).toBe("A2");
    // never deletes the last remaining row
    const one = table(deleteRow(`<w:document><w:body><w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>`, parseDocument(`<w:document><w:body><w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>`).body[0] as Table, 0));
    expect(one.rows).toHaveLength(1);
  });
});

describe("tableEdit: columns", () => {
  it("appends a blank column (gridCol + a cell per row)", () => {
    const t = table(appendColumn(DOC, table(DOC)));
    expect(t.grid).toHaveLength(3);
    expect(t.rows[0].cells).toHaveLength(3);
    expect(cellText(t, 0, 2)).toBe("");
  });

  it("deletes a column from the grid and every row", () => {
    const t = table(deleteColumn(DOC, table(DOC), 0));
    expect(t.grid).toHaveLength(1);
    expect(t.rows[0].cells).toHaveLength(1);
    expect(cellText(t, 0, 0)).toBe("B1");
    expect(cellText(t, 1, 0)).toBe("B2");
  });
});


describe("tableEdit: merged cells and tables in cells", () => {
  const cell = (text: string, tcPr = ""): string => `<w:tc>${tcPr && `<w:tcPr>${tcPr}</w:tcPr>`}<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const make = (...rows: string[][]): string => `<w:document><w:body><w:tbl><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="200"/><w:gridCol w:w="300"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl><w:p/></w:body></w:document>`;
  const texts = (xml: string): string[][] => table(xml).rows.map((r) => r.cells.map((c) => paragraphText(c.blocks[0] as P)));
  const RESTART = `<w:vMerge w:val="restart"/>`;

  it("deletes the column of the grid, whatever the cells cover", () => {
    const xml = make([cell("a"), cell("bc", `<w:tcW w:w="500" w:type="dxa"/><w:gridSpan w:val="2"/>`)], [cell("1"), cell("2"), cell("3")]);
    const out = deleteColumn(xml, table(xml), 1);
    expect(texts(out)).toEqual([["a", "bc"], ["1", "3"]]);
    expect(table(out).rows[0].cells[1].props).toMatchObject({ width: { value: 300 } });
    expect(table(out).rows[0].cells[1].props.gridSpan).toBeUndefined();
    expect(table(out).grid).toEqual([100, 300]);
  });
  it("a row below the first of a merged cell belongs to the cell, one below the last doesn't", () => {
    const xml = make([cell("a", RESTART), cell("1"), cell("2")], [cell("", "<w:vMerge/>"), cell("3"), cell("4")]);
    const merges = (out: string) => table(out).rows.map((r) => r.cells[0].props.vMerge);
    expect(merges(insertRowAfter(xml, table(xml), 0))).toEqual(["restart", "continue", "continue"]);
    expect(merges(insertRowAfter(xml, table(xml), 1))).toEqual(["restart", "continue", undefined]);
    expect(merges(deleteRow(xml, table(xml), 0))).toEqual(["restart"]);
  });
  it("a new row is empty but looks the same, without the picture or the table of the old one", () => {
    const xml = make([`<w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:drawing/><w:t>x</w:t></w:r></w:p><w:tbl><w:tr>${cell("in")}</w:tr></w:tbl><w:p/></w:tc>`, cell("y"), cell("z")]);
    const out = insertRowAfter(xml, table(xml), 0);
    const row = table(out).rows[1];
    expect(row.cells.map((c) => c.blocks.map((b) => b.type))).toEqual([["paragraph"], ["paragraph"], ["paragraph"]]);
    expect(row.cells.map((c) => (c.blocks[0] as P).pPr.markRunProps?.bold)).toEqual([true, true, true]);
    expect(out.match(/<w:drawing/g)).toHaveLength(1);
  });
  it("finds the table that holds the paragraph, also inside a cell or a content control", () => {
    const inner = `<w:tbl><w:tblGrid><w:gridCol w:w="5"/><w:gridCol w:w="5"/></w:tblGrid><w:tr>${cell("p")}${cell("q")}</w:tr></w:tbl>`;
    const xml = make([cell("a"), `<w:tc>${inner}<w:p/></w:tc>`, cell("c")]);
    const { body } = parseDocument(xml);
    const nested = (body[0] as Table).rows[0].cells[1].blocks[0] as Table;
    expect(findTableContext(body, nested.rows[0].cells[1].blocks[0] as P)).toEqual({ table: nested, rowIndex: 0, columnIndex: 1 });
    expect(findTableContext(body, (body[0] as Table).rows[0].cells[2].blocks[0] as P)).toMatchObject({ rowIndex: 0, columnIndex: 2 });
    expect(table(appendColumn(xml, body[0] as Table)).rows[0].cells).toHaveLength(4);
    const controlled = make([`<w:sdt><w:sdtContent>${cell("a")}</w:sdtContent></w:sdt>`, cell("b"), cell("c")]);
    expect(texts(controlled)).toEqual([["a", "b", "c"]]);
  });
  it("counts the columns that a row leaves empty", () => {
    const xml = make([cell("A1"), cell("B1"), cell("C1")], [`<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="100"/></w:trPr>`, cell("B2"), cell("C2")]);
    const { body } = parseDocument(xml);
    expect(findTableContext(body, (body[0] as Table).rows[1].cells[0].blocks[0] as P)).toMatchObject({ columnIndex: 1 });
    expect(resolveTableGrid(body[0] as Table)[1].map(({ column, colSpan, cell: c }) => [column, colSpan, c.blocks.length])).toEqual([[0, 1, 0], [1, 1, 1], [2, 1, 1]]);
    expect(texts(deleteColumn(xml, body[0] as Table, 1))).toEqual([["A1", "C1"], ["C2"]]);
    const first = deleteColumn(xml, body[0] as Table, 0);
    expect(texts(first)).toEqual([["B1", "C1"], ["B2", "C2"]]);
    expect(first).not.toMatch(/gridBefore|wBefore/);
  });
  it("shows black as a fill", () => {
    expect(table(make([cell("a", `<w:shd w:val="clear" w:fill="000000"/>`)])).rows[0].cells[0].props.shd).toBe("000000");
  });
});
