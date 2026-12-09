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
import { useEffect, useLayoutEffect, useState } from "react";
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

// Two small grips on the table under the pointer: one above the column, one left of the row.
// A click opens what can be done with that column or row.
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
  // The cell under the pointer. The grips follow it; without one they sit at the cursor's cell.
  const [hovered, setHovered] = useState<Element | null>(null);
  const [spot, setSpot] = useState<{ columnX: number; columnY: number; rowX: number; rowY: number } | null>(null);

  useEffect(() => {
    const page = editor.view.dom;
    const onMove = (event: MouseEvent) => {
      // An open menu belongs to its column or row: keep the grips where they are.
      if (document.querySelector(".th [aria-expanded='true']")) return;
      setHovered((event.target as Element).closest?.("td, th") ?? null);
    };
    page.addEventListener("mousemove", onMove);
    return () => page.removeEventListener("mousemove", onMove);
  }, [editor]);

  const cursorCell = () => {
    if (!abilities) return null;
    const start = editor.view.domAtPos(editor.state.selection.$from.pos).node;
    return (start instanceof Element ? start : start.parentElement)?.closest("td, th") ?? null;
  };
  const cell = hovered?.isConnected ? hovered : cursorCell();

  useLayoutEffect(() => {
    const measure = () => {
      // The <table> itself has no box (display: contents), its wrapper has.
      const table = cell?.closest("table")?.parentElement;
      const area = editor.view.dom.parentElement?.parentElement; // .pages
      if (!cell || !table || !area) return setSpot(null);
      const origin = area.getBoundingClientRect();
      const cellBox = cell.getBoundingClientRect();
      const tableBox = table.getBoundingClientRect();
      const next = {
        columnX: (cellBox.left + cellBox.width / 2 - origin.left) / zoom,
        columnY: (tableBox.top - origin.top) / zoom,
        rowX: (tableBox.left - origin.left) / zoom,
        rowY: (cellBox.top + cellBox.height / 2 - origin.top) / zoom,
      };
      setSpot((old) => (JSON.stringify(old) === JSON.stringify(next) ? old : next));
    };
    measure();
    // The pages are laid out a moment after a change.
    const timer = setTimeout(measure, 120);
    return () => clearTimeout(timer);
  }, [editor, cell, version, zoom]);

  // Pressing a grip puts the cursor in its cell first, so the menu acts on that column or row.
  const enterCell = () => {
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
      <div className="th th--column" style={{ left: spot.columnX, top: spot.columnY }} onMouseDownCapture={enterCell}>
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
      <div className="th th--row" style={{ left: spot.rowX, top: spot.rowY }} onMouseDownCapture={enterCell}>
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
