import type { Editor } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { type EditorState, TextSelection, type Transaction } from "@tiptap/pm/state";

// What the table handles, the Table tab and the panel do to the row or column at the cursor:
// move, duplicate, sort, clear, align, color. The commands of the table extension cover
// insert, delete, merge and header toggles.
//
// Each command reads the rows as one flat list, builds the new list and replaces the rows.
// TableRowGroups.ts regroups them afterwards if cells span rows.
// shortcut: move, duplicate and sort are off for tables with merged cells (the columns of a
// row no longer line up by index). Give rows a real grid map when that is needed.

export type Axis = "row" | "column";

interface Place {
  table: ProseMirrorNode;
  pos: number; // position of the table
  rows: ProseMirrorNode[];
  row: number;
  column: number;
  // No merged cells: every row has the same number of plain cells.
  simple: boolean;
  // Rows at the top made of header cells. They stay at the top.
  headerRows: number;
}

const isCell = (node: ProseMirrorNode) => node.type.name === "tableCell" || node.type.name === "tableHeader";

export function tablePlace(state: EditorState): Place | null {
  const { $from } = state.selection;
  let tableDepth = -1;
  let cellDepth = -1;
  for (let depth = $from.depth; depth > 0; depth--) {
    const node = $from.node(depth);
    if (cellDepth < 0 && isCell(node)) cellDepth = depth;
    if (node.type.name === "table") {
      tableDepth = depth;
      break;
    }
  }
  if (tableDepth < 0 || cellDepth < 0) return null;

  const table = $from.node(tableDepth);
  const rowNode = $from.node(cellDepth - 1);
  const rows: ProseMirrorNode[] = [];
  table.forEach((child) => (child.type.name === "tableRowGroup" ? child.forEach((row) => rows.push(row)) : rows.push(child)));
  const width = rows[0]?.childCount ?? 0;
  const simple = rows.every((row) => {
    let plain = row.childCount === width;
    row.forEach((cell) => (plain &&= (cell.attrs.colspan || 1) === 1 && (cell.attrs.rowspan || 1) === 1));
    return plain;
  });
  const isHeaderRow = (row: ProseMirrorNode) => {
    let all = row.childCount > 0;
    row.forEach((cell) => (all &&= cell.type.name === "tableHeader"));
    return all;
  };
  const firstBody = rows.findIndex((row) => !isHeaderRow(row));

  return {
    table,
    pos: $from.before(tableDepth),
    rows,
    row: rows.indexOf(rowNode),
    column: $from.index(cellDepth - 1),
    simple,
    headerRows: firstBody < 0 ? rows.length : firstBody,
  };
}

// What the menus enable.
export function tableAbilities(state: EditorState) {
  const place = tablePlace(state);
  if (!place) return null;
  const { row, column, rows, simple, headerRows } = place;
  const inHeader = row < headerRows;
  return {
    row,
    column,
    canMoveUp: simple && !inHeader && row > headerRows,
    canMoveDown: simple && !inHeader && row < rows.length - 1,
    canMoveLeft: simple && column > 0,
    canMoveRight: simple && column < (rows[0]?.childCount ?? 0) - 1,
    canDuplicate: simple,
    canSort: simple && rows.length - headerRows > 1,
    headerRow: headerRows > 0,
    headerColumn: rows.every((line) => line.firstChild?.type.name === "tableHeader"),
    evenColumns: !place.table.attrs.columnSize,
  };
}

// Replaces the rows of the table and puts the cursor in the given cell.
function apply(editor: Editor, place: Place, rows: ProseMirrorNode[], row: number, column: number, edit?: (tr: Transaction) => void) {
  const { state, view } = editor;
  const tr = state.tr.replaceWith(place.pos + 1, place.pos + place.table.nodeSize - 1, rows);
  edit?.(tr);
  let cell = place.pos + 2; // inside the table, inside the first row
  for (let index = 0; index < row; index++) cell += rows[index]!.nodeSize;
  for (let index = 0; index < column; index++) cell += rows[row]!.child(index).nodeSize;
  tr.setSelection(TextSelection.near(tr.doc.resolve(cell + 1)));
  view.dispatch(tr.scrollIntoView());
  view.focus();
  return true;
}

const withCells = (row: ProseMirrorNode, change: (cells: ProseMirrorNode[]) => ProseMirrorNode[]) => {
  const cells: ProseMirrorNode[] = [];
  row.forEach((cell) => cells.push(cell));
  return row.type.create(row.attrs, change(cells));
};

const swap = <T>(list: T[], a: number, b: number) => {
  const copy = [...list];
  [copy[a], copy[b]] = [copy[b]!, copy[a]!];
  return copy;
};

// The "25,50,25" column widths of the table, changed along with its columns.
const setColumnSizes = (place: Place, change: (sizes: string[]) => string[]) => (tr: Transaction) => {
  const sizes = String(place.table.attrs.columnSize ?? "").split(",").filter(Boolean);
  if (sizes.length) tr.setNodeAttribute(place.pos, "columnSize", change(sizes).join(","));
};

export function moveRow(editor: Editor, by: 1 | -1) {
  const place = tablePlace(editor.state);
  if (!place?.simple) return false;
  const target = place.row + by;
  if (place.row < place.headerRows || target < place.headerRows || target >= place.rows.length) return false;
  return apply(editor, place, swap(place.rows, place.row, target), target, place.column);
}

export function moveColumn(editor: Editor, by: 1 | -1) {
  const place = tablePlace(editor.state);
  if (!place?.simple) return false;
  const target = place.column + by;
  if (target < 0 || target >= (place.rows[0]?.childCount ?? 0)) return false;
  const rows = place.rows.map((row) => withCells(row, (cells) => swap(cells, place.column, target)));
  return apply(editor, place, rows, place.row, target, setColumnSizes(place, (sizes) => swap(sizes, place.column, target)));
}

export function duplicateRow(editor: Editor) {
  const place = tablePlace(editor.state);
  if (!place?.simple) return false;
  const { schema } = editor.state;
  // A copy of a header row is a normal row: one header row is enough.
  const copy = withCells(place.rows[place.row]!, (cells) => cells.map((cell) => schema.nodes.tableCell!.create(cell.attrs, cell.content)));
  const at = Math.max(place.row + 1, place.headerRows);
  return apply(editor, place, [...place.rows.slice(0, at), copy, ...place.rows.slice(at)], at, place.column);
}

export function duplicateColumn(editor: Editor) {
  const place = tablePlace(editor.state);
  if (!place?.simple) return false;
  const rows = place.rows.map((row) => withCells(row, (cells) => [...cells.slice(0, place.column + 1), cells[place.column]!, ...cells.slice(place.column + 1)]));
  // Back to equal widths, there is no room to keep the old ones.
  return apply(editor, place, rows, place.row, place.column + 1, (tr) => tr.setNodeAttribute(place.pos, "columnSize", ""));
}

// Sorts the body rows by the text of the column at the cursor. Numbers sort as numbers.
export function sortColumn(editor: Editor, descending: boolean) {
  const place = tablePlace(editor.state);
  if (!place?.simple) return false;
  const text = (row: ProseMirrorNode) => row.child(place.column).textContent.trim();
  const body = place.rows
    .slice(place.headerRows)
    .sort((a, b) => text(a).localeCompare(text(b), undefined, { numeric: true, sensitivity: "base" }) * (descending ? -1 : 1));
  return apply(editor, place, [...place.rows.slice(0, place.headerRows), ...body], Math.max(place.row, 0), place.column);
}

// Runs `change` on every cell of the row or column at the cursor.
function eachCell(editor: Editor, axis: Axis, change: (cell: ProseMirrorNode) => ProseMirrorNode) {
  const place = tablePlace(editor.state);
  if (!place) return false;
  const rows = place.rows.map((row, rowIndex) =>
    withCells(row, (cells) => cells.map((cell, column) => ((axis === "row" ? rowIndex === place.row : column === place.column) ? change(cell) : cell))),
  );
  return apply(editor, place, rows, place.row, place.column);
}

export const clearCells = (editor: Editor, axis: Axis) =>
  eachCell(editor, axis, (cell) => cell.type.createAndFill(cell.attrs)!);

export const colorCells = (editor: Editor, axis: Axis, color: string | null) =>
  eachCell(editor, axis, (cell) => cell.type.create({ ...cell.attrs, background: color }, cell.content));

export const alignCells = (editor: Editor, axis: Axis, align: string | null) =>
  eachCell(editor, axis, (cell) => {
    const blocks: ProseMirrorNode[] = [];
    cell.forEach((block) => blocks.push("textAlign" in block.attrs ? block.type.create({ ...block.attrs, textAlign: align }, block.content, block.marks) : block));
    return cell.type.create(cell.attrs, blocks);
  });

// All columns the same width again.
export function distributeColumns(editor: Editor) {
  const place = tablePlace(editor.state);
  if (!place) return false;
  editor.view.dispatch(editor.state.tr.setNodeAttribute(place.pos, "columnSize", ""));
  return true;
}
