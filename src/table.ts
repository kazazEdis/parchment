// Resolve OOXML table spans into an HTML-style render grid (ARCHITECTURE.md §3.7).
//
// OOXML encodes spans two ways: horizontal via w:gridSpan (a single w:tc covering N columns) and
// vertical via w:vMerge — a "restart" cell begins a vertical merge and each subsequent row repeats a
// "continue" w:tc in that column. HTML uses colSpan/rowSpan with the covered cells omitted. This
// pure pass converts the former to the latter: continue-cells are folded into the restart cell's
// rowSpan and dropped, so each output row lists only the cells to actually render.
import type { Table, TableCell, TableRow } from "./model";

export interface RenderCell {
  cell: TableCell;
  /** The grid column in which it begins. */
  column: number;
  colSpan: number;
  rowSpan: number;
}

// How many grid columns a cell covers when it has no explicit w:gridSpan: Word derives the span from
// the cell's width (w:tcW) — a cell as wide as N grid columns occupies N of them. Without this a wide
// cell (e.g. a description column the template widened instead of setting gridSpan) collapses to one
// column and every following cell in the row shifts left, misaligning the data under its headers.
function inferColSpan(grid: number[], col: number, cellWidthTwips: number | undefined): number {
  if (!cellWidthTwips || col >= grid.length) return 1;
  // Accumulate grid columns from `col` until their total reaches the cell's width (10-twip tolerance
  // for rounding). Stop at the first column that meets/exceeds it; never overruns the grid.
  let acc = 0;
  let n = 0;
  for (let c = col; c < grid.length; c++) {
    acc += grid[c];
    n += 1;
    if (acc >= cellWidthTwips - 10) break;
  }
  return Math.max(1, n);
}

/** The cells of a row with the grid column in which each begins, and how many it covers. */
export function columnsOf(table: Table, row: TableRow): { cell: TableCell; column: number; colSpan: number }[] {
  let next = row.gridBefore ?? 0;
  return row.cells.map((cell) => {
    const column = next;
    const colSpan = Math.max(1, cell.props.gridSpan ?? (cell.props.width?.type === "dxa" ? inferColSpan(table.grid, column, cell.props.width.value) : 1));
    next += colSpan;
    return { cell, column, colSpan };
  });
}

const NONE = { val: "nil", sz: 0, color: "auto" };
/** Stands for the columns that a row leaves empty before its first cell: HTML has no such thing. */
const gap = (row: TableRow): TableCell => ({ props: { borders: { top: NONE, bottom: NONE, left: NONE, right: NONE } }, blocks: [], source: row.source });

export function resolveTableGrid(table: Table): RenderCell[][] {
  const openSpan: (RenderCell | null)[] = []; // per grid column → the restart cell currently spanning down
  const result = table.rows.map((row) => {
    const cells: RenderCell[] = row.gridBefore ? [{ cell: gap(row), column: 0, colSpan: row.gridBefore, rowSpan: 1 }] : [];
    for (const { cell, column, colSpan } of columnsOf(table, row)) {
      if (cell.props.vMerge === "continue" && openSpan[column]) {
        openSpan[column]!.rowSpan += 1; // covered by the restart above — extend it, emit nothing
        continue;
      }
      const rc: RenderCell = { cell, column, colSpan, rowSpan: 1 };
      cells.push(rc);
      for (let c = column; c < column + colSpan; c++) openSpan[c] = cell.props.vMerge === "restart" ? rc : null;
    }
    return cells;
  });
  return result;
}
