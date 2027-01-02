// Table structure editing (insert/delete rows + columns). Operates on the table's original XML in
// document.xml and splices — so every w:tblPr / row / cell property (borders, shading, widths,
// styles) is preserved verbatim (preserve-and-patch), unlike re-emitting from the sparse model.
// Rows and cells are taken from the model's source spans, so those of a table inside a cell are left alone.
import { childElements, childNamed, type ElementSpan } from "./xml";
import type { Block, Paragraph, Table, TableCell, TableRow, SourceSpan } from "./model";
import { lookAt } from "./edit";
import { columnsOf } from "./table";
import { emitParagraphProps, patchAll } from "./serialize";

const clamp = (n: number, lo: number, hi: number): number => Math.max(lo, Math.min(n, hi));

type Edit = { span: SourceSpan; xml: string };
const at = (pos: number, xml: string): Edit => ({ span: { start: pos, end: pos }, xml });
/** The innermost table that holds the paragraph, with its row and grid column there. */
export function findTableContext(body: Block[], paragraph: Paragraph): { table: Table; rowIndex: number; columnIndex: number } | null {
  const holds = ({ source }: { source: SourceSpan }): boolean => source.start <= paragraph.source.start && paragraph.source.end <= source.end;
  for (const b of body) {
    if (b.type !== "table" || !holds(b)) continue;
    const rowIndex = b.rows.findIndex(holds);
    const found = b.rows[rowIndex] && columnsOf(b, b.rows[rowIndex]).find(({ cell }) => holds(cell));
    if (!found) return null;
    return findTableContext(found.cell.blocks, paragraph) ?? { table: b, rowIndex, columnIndex: found.column };
  }
  return null;
}

/** The property element (w:tcPr) of a cell, with one of its children replaced, taken away or added. */
function withCellProp(cellXml: string, name: string, value: string): string {
  const cell = childElements(cellXml)[0];
  const tcPr = childNamed(cellXml, "w:tcPr", cell.innerStart, cell.innerEnd);
  if (!tcPr) return value ? cellXml.slice(0, cell.innerStart) + `<w:tcPr>${value}</w:tcPr>` + cellXml.slice(cell.innerStart) : cellXml;
  const old = childNamed(cellXml, name, tcPr.innerStart, tcPr.innerEnd);
  return old ? cellXml.slice(0, old.outerStart) + value + cellXml.slice(old.outerEnd) : cellXml;
}

/** An empty cell like this one: its properties, and one paragraph with the formatting of its first. */
function blankCell(cell: TableCell, cellXml: string, mergesOn: boolean): string {
  const el = childElements(cellXml)[0];
  const tcPr = childNamed(cellXml, "w:tcPr", el.innerStart, el.innerEnd);
  const first = cell.blocks.find((b): b is Paragraph => b.type === "paragraph");
  const pPr = first ? { ...first.pPr, markRunProps: lookAt(first, 0) } : {};
  const blank = `<w:tc>${tcPr ? cellXml.slice(tcPr.outerStart, tcPr.outerEnd) : ""}<w:p>${emitParagraphProps(pPr)}</w:p></w:tc>`;
  return withCellProp(blank, "w:vMerge", mergesOn ? "<w:vMerge/>" : "");
}

/** Insert a blank copy of row `rowIndex` directly after it. Cells merged downwards across that place stay merged. */
export function insertRowAfter(documentXml: string, table: Table, rowIndex: number): string {
  if (!table.rows.length) return documentXml;
  const idx = clamp(rowIndex, 0, table.rows.length - 1);
  const row = table.rows[idx];
  const below = new Set(table.rows[idx + 1] ? columnsOf(table, table.rows[idx + 1]).filter(({ cell }) => cell.props.vMerge === "continue").map(({ column }) => column) : []);
  const rowXml = documentXml.slice(row.source.start, row.source.end);
  const el = childElements(rowXml)[0];
  const props = ["w:tblPrEx", "w:trPr"].map((name) => childNamed(rowXml, name, el.innerStart, el.innerEnd)).map((p) => (p ? rowXml.slice(p.outerStart, p.outerEnd) : "")).join("");
  const cells = columnsOf(table, row).map(({ cell, column }) => blankCell(cell, documentXml.slice(cell.source.start, cell.source.end), below.has(column)));
  return patchAll(documentXml, [at(row.source.end, `<w:tr>${props}${cells.join("")}</w:tr>`)]);
}

/** Delete row `rowIndex` (keeps at least one row). A merged cell that began there begins in the next row. */
export function deleteRow(documentXml: string, table: Table, rowIndex: number): string {
  if (table.rows.length <= 1) return documentXml;
  const idx = clamp(rowIndex, 0, table.rows.length - 1);
  const edits: Edit[] = [{ span: table.rows[idx].source, xml: "" }];
  const began = new Set(columnsOf(table, table.rows[idx]).filter(({ cell }) => cell.props.vMerge === "restart").map(({ column }) => column));
  for (const { cell, column } of table.rows[idx + 1] ? columnsOf(table, table.rows[idx + 1]) : []) {
    if (cell.props.vMerge === "continue" && began.has(column)) {
      edits.push({ span: cell.source, xml: withCellProp(documentXml.slice(cell.source.start, cell.source.end), "w:vMerge", `<w:vMerge w:val="restart"/>`) });
    }
  }
  return patchAll(documentXml, edits);
}

const gridOf = (documentXml: string, table: Table): ElementSpan | undefined => {
  const el = childElements(documentXml, table.source.start, table.source.end)[0];
  return childNamed(documentXml, "w:tblGrid", el.innerStart, el.innerEnd);
};

/** Append a blank column: a w:gridCol + a blank w:tc on every row. */
export function appendColumn(documentXml: string, table: Table): string {
  const w = table.grid.length ? Math.round(table.grid.reduce((a, b) => a + b, 0) / table.grid.length) : 1000;
  const grid = gridOf(documentXml, table);
  const edits = table.rows.filter((row) => row.cells.length).map((row) =>
    at(row.cells[row.cells.length - 1].source.end, `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`));
  if (grid && !grid.selfClosing) edits.push(at(grid.innerEnd, `<w:gridCol w:w="${w}"/>`));
  return patchAll(documentXml, edits);
}

/** The row leaves one column less empty at its start. */
function fewerBefore(documentXml: string, row: TableRow): Edit[] {
  const el = childElements(documentXml, row.source.start, row.source.end)[0];
  const trPr = childNamed(documentXml, "w:trPr", el.innerStart, el.innerEnd);
  const left = (row.gridBefore ?? 0) - 1;
  return childElements(documentXml, trPr?.innerStart, trPr?.innerEnd).flatMap(({ name, outerStart, outerEnd }): Edit[] => {
    if (name !== "w:gridBefore" && (left || name !== "w:wBefore")) return [];
    return [{ span: { start: outerStart, end: outerEnd }, xml: left ? `<w:gridBefore w:val="${left}"/>` : "" }];
  });
}

/** Delete grid column `colIndex`: its gridCol + the matching w:tc on each row. A cell over several columns gets narrower. */
export function deleteColumn(documentXml: string, table: Table, colIndex: number): string {
  if (table.grid.length <= 1) return documentXml;
  const idx = clamp(colIndex, 0, table.grid.length - 1);
  const edits: Edit[] = [];
  for (const row of table.rows) {
    const found = columnsOf(table, row).find(({ column, colSpan }) => column <= idx && idx < column + colSpan);
    if (idx < (row.gridBefore ?? 0)) edits.push(...fewerBefore(documentXml, row));
    if (!found) continue;
    const { cell } = found;
    const span = found.colSpan;
    if (span > 1) {
      let xml = documentXml.slice(cell.source.start, cell.source.end);
      if (cell.props.gridSpan) xml = withCellProp(xml, "w:gridSpan", span > 2 ? `<w:gridSpan w:val="${span - 1}"/>` : "");
      if (cell.props.width?.type === "dxa") xml = withCellProp(xml, "w:tcW", `<w:tcW w:w="${Math.max(0, cell.props.width.value - table.grid[idx])}" w:type="dxa"/>`);
      edits.push({ span: cell.source, xml });
    } else edits.push({ span: row.cells.length > 1 ? cell.source : row.source, xml: "" }); // a row without cells can't be
  }
  const grid = gridOf(documentXml, table);
  const col = grid && childElements(documentXml, grid.innerStart, grid.innerEnd)[idx];
  if (col) edits.push({ span: { start: col.outerStart, end: col.outerEnd }, xml: "" });
  return patchAll(documentXml, edits);
}
