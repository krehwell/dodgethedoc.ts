import type { Editor } from "@tiptap/core";
import { useEditorState } from "@tiptap/react";
import {
  ArrowDown,
  ArrowDownAZ,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ArrowUpAZ,
  Copy,
  Eraser,
  GripHorizontal,
  GripVertical,
  Trash2,
} from "lucide-react";
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import {
  type Axis,
  alignCells,
  clearCells,
  colorCells,
  duplicateColumn,
  duplicateRow,
  moveColumn,
  moveRow,
  sortColumn,
  tableAbilities,
} from "../editor/tableCommands";
import { ALIGN_ICONS } from "../ribbon/HomeTab";
import { MenuItem, Swatches, ToolbarMenu } from "../ribbon/controls";
import { HIGHLIGHT_COLORS } from "../ribbon/options";

// How close to a table the pointer may be and still count as "on it". The grips sit just
// outside the table: without this they would jump away while the pointer travels to them.
const REACH = 30;
// The grips sit this far outside the table edge, clear of the column resize dots on the edge.
const GRIP_OFFSET = 11;

interface Band {
  start: number;
  end: number;
}

// The columns (or rows) of a table as stretches on the screen, from the edges of its cells.
// A merged cell adds no edges of its own, so it never counts as a column.
function bands(boxes: DOMRect[], from: "left" | "top", to: "right" | "bottom"): Band[] {
  const edges = boxes.flatMap((box) => [box[from], box[to]]).sort((a, b) => a - b);
  // Cell borders overlap by a pixel: edges that close are the same edge.
  const distinct = edges.filter((edge, index) => index === 0 || edge - edges[index - 1]! > 3);
  return distinct
    .slice(1)
    .map((end, index) => ({ start: distinct[index]!, end }))
    // The gap where a table goes on at the next page is not a row.
    .filter((band) => boxes.some((box) => box[from] < (band.start + band.end) / 2 && box[to] > (band.start + band.end) / 2));
}

const bandAt = (list: Band[], value: number) =>
  Math.max(0, list.findIndex((band, index) => value < band.end || index === list.length - 1));

// The cells of this table only, not those of a table inside one of its cells.
function tableGrid(wrapper: Element) {
  const table = wrapper.querySelector(".table-plus");
  const cells = [...wrapper.querySelectorAll("td, th")].filter((cell) => cell.closest(".table-plus") === table);
  const boxes = cells.map((cell) => cell.getBoundingClientRect());
  return { cells, boxes, columns: bands(boxes, "left", "right"), rows: bands(boxes, "top", "bottom") };
}

const wrapperOf = (cell: Element | null | undefined) => cell?.closest(".table-plus")?.parentElement ?? null;

interface Spot {
  // Middle and length of the column and of the row, in page pixels.
  columnX: number;
  columnWidth: number;
  rowY: number;
  rowHeight: number;
  // Top left corner of the table.
  tableX: number;
  tableY: number;
}

// Two small grips outside the table under the pointer: one above the column, one left of the
// row the pointer is in. A click opens what can be done with that column or row. A line along
// the table edge shows which column and row they stand for.
// Columns and rows are found from where the pointer is, not from the cell under it: over a
// merged cell the grips still stand for one column and one row.
// shortcut: no dragging a grip to move the row or column, the menu has "Move". Add drag
// when moving by menu turns out too slow.
// Rendered inside the zoomed page area, so positions are in page pixels.
export function TableHandles({ editor, zoom }: { editor: Editor; zoom: number }) {
  const abilities = useEditorState({
    editor,
    selector: ({ editor }) => tableAbilities(editor.state),
    equalityFn: (a, b) => JSON.stringify(a) === JSON.stringify(b),
  });
  // Any change can move the table: measure again after each one.
  const version = useEditorState({ editor, selector: ({ transactionNumber }) => transactionNumber });
  // The column and row under the pointer. Without them the grips stand for the cursor's cell.
  const [hover, setHover] = useState<{ table: Element; column: number; row: number } | null>(null);
  const [spot, setSpot] = useState<Spot | null>(null);
  // The cells a press on a grip puts the cursor in: one that lies in that column or row only.
  const targets = useRef<{ column: Element | null; row: Element | null }>({ column: null, row: null });

  useEffect(() => {
    const area = editor.view.dom.parentElement?.parentElement; // .pages, it also holds the grips
    if (!area) return;
    const onMove = (event: MouseEvent) => {
      const target = event.target as Element;
      // On a grip or with its menu open: the grips stay where they are.
      if (target.closest?.(".th") || document.querySelector(".th [aria-expanded='true']")) return;
      const table = wrapperOf(target.closest?.("td, th"));
      setHover((old) => {
        if (table) {
          const grid = tableGrid(table);
          const next = { table, column: bandAt(grid.columns, event.clientX), row: bandAt(grid.rows, event.clientY) };
          return old && old.table === next.table && old.column === next.column && old.row === next.row ? old : next;
        }
        if (!old?.table.isConnected) return null;
        const box = old.table.getBoundingClientRect();
        const near = event.clientX > box.left - REACH && event.clientX < box.right + REACH && event.clientY > box.top - REACH && event.clientY < box.bottom + REACH;
        return near ? old : null;
      });
    };
    area.addEventListener("mousemove", onMove);
    return () => area.removeEventListener("mousemove", onMove);
  }, [editor]);

  const cursorCell = () => {
    if (!abilities) return null;
    const start = editor.view.domAtPos(editor.state.selection.$from.pos).node;
    return (start instanceof Element ? start : start.parentElement)?.closest("td, th") ?? null;
  };

  useLayoutEffect(() => {
    const measure = () => {
      const area = editor.view.dom.parentElement?.parentElement;
      const table = hover?.table.isConnected ? hover.table : wrapperOf(cursorCell());
      if (!table || !area) return setSpot(null);
      const grid = tableGrid(table);
      if (!grid.columns.length || !grid.rows.length) return setSpot(null);

      // From the pointer, or else from the middle of the cell the cursor is in.
      const cursor = table === hover?.table ? null : cursorCell()?.getBoundingClientRect();
      const column = grid.columns[cursor ? bandAt(grid.columns, cursor.left + 4) : Math.min(hover!.column, grid.columns.length - 1)]!;
      const row = grid.rows[cursor ? bandAt(grid.rows, cursor.top + 4) : Math.min(hover!.row, grid.rows.length - 1)]!;

      // A cell that is exactly this column (or row), best the one where both meet.
      const inside = (box: DOMRect, band: Band, from: "left" | "top", to: "right" | "bottom") => Math.abs(box[from] - band.start) < 4 && Math.abs(box[to] - band.end) < 4;
      const overlaps = (box: DOMRect, band: Band, from: "left" | "top", to: "right" | "bottom") => box[from] < band.end - 2 && box[to] > band.start + 2;
      const pick = (own: Band, other: Band, from: "left" | "top", to: "right" | "bottom", otherFrom: "left" | "top", otherTo: "right" | "bottom") => {
        const exact = grid.cells.filter((_, index) => inside(grid.boxes[index]!, own, from, to));
        const crossing = exact.find((cell) => overlaps(cell.getBoundingClientRect(), other, otherFrom, otherTo));
        return crossing ?? exact[0] ?? grid.cells.find((_, index) => overlaps(grid.boxes[index]!, own, from, to)) ?? null;
      };
      targets.current = { column: pick(column, row, "left", "right", "top", "bottom"), row: pick(row, column, "top", "bottom", "left", "right") };

      const origin = area.getBoundingClientRect();
      const tableBox = table.getBoundingClientRect();
      const next: Spot = {
        columnX: ((column.start + column.end) / 2 - origin.left) / zoom,
        columnWidth: (column.end - column.start) / zoom,
        rowY: ((row.start + row.end) / 2 - origin.top) / zoom,
        rowHeight: (row.end - row.start) / zoom,
        tableX: (tableBox.left - origin.left) / zoom,
        tableY: (Math.min(...grid.boxes.map((box) => box.top)) - origin.top) / zoom,
      };
      setSpot((old) => (JSON.stringify(old) === JSON.stringify(next) ? old : next));
    };
    measure();
    // The pages are laid out a moment after a change.
    const timer = setTimeout(measure, 120);
    return () => clearTimeout(timer);
  }, [editor, hover, version, zoom]);

  // Pressing a grip puts the cursor in a cell of its column or row first, so the menu acts on it.
  const enterCell = (axis: Axis) => () => {
    const cell = targets.current[axis];
    if (!cell || cell === cursorCell()) return;
    editor.commands.setTextSelection(editor.view.posAtDOM(cell, 0) + 1);
  };

  if (!spot) return null;
  const able = abilities ?? { canMoveUp: false, canMoveDown: false, canMoveLeft: false, canMoveRight: false, canDuplicate: false, canSort: false };
  const chain = () => editor.chain().focus();

  const shared = (axis: Axis, close: () => void) => (
    <>
      <MenuItem onClick={() => (close(), clearCells(editor, axis))}><Eraser size={16} /> Clear content</MenuItem>
      <div className="th-line" role="group" aria-label="Alignment">
        {(["left", "center", "right"] as const).map((align) => (
          <button
            key={align}
            type="button"
            aria-label={`Align ${axis} ${align}`}
            title={`Align ${align}`}
            onClick={() => (close(), alignCells(editor, axis, align === "left" ? null : align))}
          >
            {ALIGN_ICONS[align]}
          </button>
        ))}
      </div>
      <div className="th-caption">Cell color</div>
      <Swatches colors={HIGHLIGHT_COLORS} onPick={(color) => (close(), colorCells(editor, axis, color))} />
      <MenuItem onClick={() => (close(), colorCells(editor, axis, null))}>No color</MenuItem>
      <hr />
    </>
  );

  return (
    <>
      <div className="th-mark" style={{ left: spot.columnX - spot.columnWidth / 2, top: spot.tableY - 1, width: spot.columnWidth, height: 2 }} />
      <div className="th-mark" style={{ left: spot.tableX - 1, top: spot.rowY - spot.rowHeight / 2, width: 2, height: spot.rowHeight }} />
      <div className="th th--column" style={{ left: spot.columnX, top: spot.tableY - GRIP_OFFSET }} onMouseDownCapture={enterCell("column")}>
        <ToolbarMenu label="Column options" icon={<GripHorizontal size={14} />}>
          {(close) => (
            <>
              <MenuItem onClick={() => (close(), chain().addColumnBefore().run())}>Insert column left</MenuItem>
              <MenuItem onClick={() => (close(), chain().addColumnAfter().run())}>Insert column right</MenuItem>
              <hr />
              <MenuItem disabled={!able.canMoveLeft} onClick={() => (close(), moveColumn(editor, -1))}><ArrowLeft size={16} /> Move column left</MenuItem>
              <MenuItem disabled={!able.canMoveRight} onClick={() => (close(), moveColumn(editor, 1))}><ArrowRight size={16} /> Move column right</MenuItem>
              <MenuItem disabled={!able.canDuplicate} onClick={() => (close(), duplicateColumn(editor))}><Copy size={16} /> Duplicate column</MenuItem>
              <hr />
              <MenuItem disabled={!able.canSort} onClick={() => (close(), sortColumn(editor, false))}><ArrowDownAZ size={16} /> Sort ascending</MenuItem>
              <MenuItem disabled={!able.canSort} onClick={() => (close(), sortColumn(editor, true))}><ArrowUpAZ size={16} /> Sort descending</MenuItem>
              <hr />
              {shared("column", close)}
              <MenuItem onClick={() => (close(), chain().deleteColumn().run())}><span className="th-danger"><Trash2 size={16} /> Delete column</span></MenuItem>
            </>
          )}
        </ToolbarMenu>
      </div>
      <div className="th th--row" style={{ left: spot.tableX - GRIP_OFFSET, top: spot.rowY }} onMouseDownCapture={enterCell("row")}>
        <ToolbarMenu label="Row options" icon={<GripVertical size={14} />}>
          {(close) => (
            <>
              <MenuItem onClick={() => (close(), chain().addRowBefore().run())}>Insert row above</MenuItem>
              <MenuItem onClick={() => (close(), chain().addRowAfter().run())}>Insert row below</MenuItem>
              <hr />
              <MenuItem disabled={!able.canMoveUp} onClick={() => (close(), moveRow(editor, -1))}><ArrowUp size={16} /> Move row up</MenuItem>
              <MenuItem disabled={!able.canMoveDown} onClick={() => (close(), moveRow(editor, 1))}><ArrowDown size={16} /> Move row down</MenuItem>
              <MenuItem disabled={!able.canDuplicate} onClick={() => (close(), duplicateRow(editor))}><Copy size={16} /> Duplicate row</MenuItem>
              <hr />
              {shared("row", close)}
              <MenuItem onClick={() => (close(), chain().deleteRow().run())}><span className="th-danger"><Trash2 size={16} /> Delete row</span></MenuItem>
            </>
          )}
        </ToolbarMenu>
      </div>
    </>
  );
}
