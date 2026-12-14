import type { Editor } from "@tiptap/core";
import { ArrowDownToLine, ArrowUpToLine, Hash, ImagePlus, Link, Minus, PanelBottom, PanelTop, SeparatorHorizontal, SquareMenu, Table, Bookmark } from "lucide-react";
import { useState } from "react";
import type { NoteKind } from "../editor/Note";
import { focusNote } from "../editor/NotesList";
import { insertTable } from "../editor/insertTable";
import { EDGE_SLOTS, type Edge, type PageSetup, edgeText } from "../editor/pageSetup";
import { Divider, MenuItem, RibbonGroup, ToolbarButton, ToolbarMenu } from "./controls";
import { BookmarkForm, LinkForm, insertImage } from "./forms";
import type { ToolState } from "./toolState";

const ICON = 22;
const EMPTY_EDGE: Edge = { left: [], center: [], right: [] };

interface Props {
  editor: Editor;
  state: ToolState;
  pageSetup: PageSetup;
  onPageSetup: (setup: PageSetup) => void;
  // Opens the header and footer settings in the properties panel.
  onEditEdges: () => void;
}

export function InsertTab({ editor, state, pageSetup, onPageSetup, onEditEdges }: Props) {
  const chain = () => editor.chain().focus();
  // The new note's number is just before the cursor: go to its text at the end of the document.
  const insertNote = (kind: NoteKind) => chain().insertNote(kind).run() && focusNote(editor, editor.state.selection.from - 1);

  const edgeMenu = (edge: "header" | "footer", close: () => void) => (
    <>
      <MenuItem onClick={() => (close(), onEditEdges())}>Edit {edge}</MenuItem>
      <MenuItem onClick={() => (close(), onPageSetup({ ...pageSetup, [edge]: EMPTY_EDGE }))}>Remove {edge}</MenuItem>
    </>
  );
  const pageNumber = (edge: "header" | "footer", slot: (typeof EDGE_SLOTS)[number]) =>
    onPageSetup({ ...pageSetup, [edge]: { ...pageSetup[edge], [slot]: edgeText("{page}") } });
  // Takes "{page}" and "{total}" text out of both edges.
  const removePageNumbers = () => {
    const clean = (edge: Edge) =>
      Object.fromEntries(EDGE_SLOTS.map((slot) => [slot, edge[slot].filter((node) => !/\{(page|total)\}/.test(node.text ?? ""))])) as unknown as Edge;
    onPageSetup({ ...pageSetup, header: clean(pageSetup.header), footer: clean(pageSetup.footer) });
  };

  return (
    <>
      <RibbonGroup label="Pages">
        <ToolbarButton label="Page break" caption="Page break" onClick={() => chain().insertPageBreak().run()}><SeparatorHorizontal size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Tables">
        <ToolbarMenu label="Table" caption="Table" icon={<Table size={ICON} />}>
          {(close) => <TableGrid onPick={(rows, columns) => (close(), insertTable(editor, rows, columns))} />}
        </ToolbarMenu>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Media">
        <ToolbarButton label="Image" caption="Image" onClick={() => insertImage(editor)}><ImagePlus size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Links">
        <ToolbarMenu label="Link" caption="Link" icon={<Link size={ICON} />} active={state.link !== null}>
          {(close) => <LinkForm editor={editor} current={state.link} close={close} />}
        </ToolbarMenu>
        <ToolbarMenu label="Bookmark" caption="Bookmark" icon={<Bookmark size={ICON} />}>
          {(close) => <BookmarkForm editor={editor} close={close} />}
        </ToolbarMenu>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Header & footer">
        <ToolbarMenu label="Header" caption="Header" icon={<PanelTop size={ICON} />}>{(close) => edgeMenu("header", close)}</ToolbarMenu>
        <ToolbarMenu label="Footer" caption="Footer" icon={<PanelBottom size={ICON} />}>{(close) => edgeMenu("footer", close)}</ToolbarMenu>
        <ToolbarMenu label="Page number" caption="Page number" icon={<Hash size={ICON} />}>
          {(close) => (
            <>
              {(["header", "footer"] as const).map((edge) =>
                EDGE_SLOTS.map((slot) => (
                  <MenuItem key={edge + slot} onClick={() => (close(), pageNumber(edge, slot))}>
                    {edge === "header" ? "Top" : "Bottom"} of page, {slot}
                  </MenuItem>
                )),
              )}
              <hr />
              <MenuItem onClick={() => (close(), removePageNumbers())}>Remove page numbers</MenuItem>
            </>
          )}
        </ToolbarMenu>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Elements">
        <ToolbarButton label="Divider" caption="Divider" onClick={() => chain().setHorizontalRule().run()}><Minus size={ICON} /></ToolbarButton>
        <ToolbarButton label="Text box" caption="Text box" onClick={() => chain().insertTextBox().run()}><SquareMenu size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Notes">
        <ToolbarButton label="Footnote" caption="Footnote" onClick={() => insertNote("footnote")}><ArrowDownToLine size={ICON} /></ToolbarButton>
        <ToolbarButton label="Endnote" caption="Endnote" onClick={() => insertNote("endnote")}><ArrowUpToLine size={ICON} /></ToolbarButton>
      </RibbonGroup>
    </>
  );
}

// Move over the squares to choose the size of the new table.
function TableGrid({ onPick }: { onPick: (rows: number, columns: number) => void }) {
  const [size, setSize] = useState({ rows: 3, columns: 3 });
  return (
    <div className="rb-grid-picker">
      <div className="rb-grid" onMouseLeave={() => setSize({ rows: 3, columns: 3 })}>
        {Array.from({ length: 8 * 8 }, (_, index) => {
          const rows = Math.floor(index / 8) + 1;
          const columns = (index % 8) + 1;
          return (
            <button
              key={index}
              type="button"
              aria-label={`${columns} by ${rows} table`}
              data-on={rows <= size.rows && columns <= size.columns}
              onMouseEnter={() => setSize({ rows, columns })}
              onFocus={() => setSize({ rows, columns })}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => onPick(rows, columns)}
            />
          );
        })}
      </div>
      <div className="rb-grid-size">{size.columns} × {size.rows} table</div>
    </div>
  );
}
