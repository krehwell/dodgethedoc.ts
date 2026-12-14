import type { Editor } from "@tiptap/core";
import {
  ArrowDown,
  ArrowDownAZ,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ArrowUpAZ,
  BetweenHorizontalEnd,
  BetweenHorizontalStart,
  BetweenVerticalEnd,
  BetweenVerticalStart,
  Columns3,
  Copy,
  Grid2x2,
  PanelLeft,
  PanelTop,
  TableCellsMerge,
  TableCellsSplit,
  Trash2,
} from "lucide-react";
import { distributeColumns, duplicateColumn, duplicateRow, moveColumn, moveRow, sortColumn } from "../editor/tableCommands";
import { Divider, RibbonGroup, ToolbarButton } from "./controls";
import type { ToolState } from "./toolState";

// Small buttons without captions (their names show on hover): the tab holds many tools.
const ICON = 18;

// Shown while the cursor is in a table.
export function TableTab({ editor, state }: { editor: Editor; state: ToolState }) {
  const chain = () => editor.chain().focus();
  const able = state.table;
  return (
    <>
      <RibbonGroup label="Rows">
        <ToolbarButton label="Insert row above" onClick={() => chain().addRowBefore().run()}><BetweenVerticalStart size={ICON} style={{ rotate: "90deg" }} /></ToolbarButton>
        <ToolbarButton label="Insert row below" onClick={() => chain().addRowAfter().run()}><BetweenVerticalEnd size={ICON} style={{ rotate: "90deg" }} /></ToolbarButton>
        <ToolbarButton label="Move row up" disabled={!able?.canMoveUp} onClick={() => moveRow(editor, -1)}><ArrowUp size={ICON} /></ToolbarButton>
        <ToolbarButton label="Move row down" disabled={!able?.canMoveDown} onClick={() => moveRow(editor, 1)}><ArrowDown size={ICON} /></ToolbarButton>
        <ToolbarButton label="Duplicate row" disabled={!able?.canDuplicate} onClick={() => duplicateRow(editor)}><Copy size={ICON} /></ToolbarButton>
        <ToolbarButton label="Delete row" onClick={() => chain().deleteRow().run()}><Trash2 size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Columns">
        <ToolbarButton label="Insert column left" onClick={() => chain().addColumnBefore().run()}><BetweenHorizontalStart size={ICON} style={{ rotate: "90deg" }} /></ToolbarButton>
        <ToolbarButton label="Insert column right" onClick={() => chain().addColumnAfter().run()}><BetweenHorizontalEnd size={ICON} style={{ rotate: "90deg" }} /></ToolbarButton>
        <ToolbarButton label="Move column left" disabled={!able?.canMoveLeft} onClick={() => moveColumn(editor, -1)}><ArrowLeft size={ICON} /></ToolbarButton>
        <ToolbarButton label="Move column right" disabled={!able?.canMoveRight} onClick={() => moveColumn(editor, 1)}><ArrowRight size={ICON} /></ToolbarButton>
        <ToolbarButton label="Duplicate column" disabled={!able?.canDuplicate} onClick={() => duplicateColumn(editor)}><Copy size={ICON} /></ToolbarButton>
        <ToolbarButton label="Sort ascending" disabled={!able?.canSort} onClick={() => sortColumn(editor, false)}><ArrowDownAZ size={ICON} /></ToolbarButton>
        <ToolbarButton label="Sort descending" disabled={!able?.canSort} onClick={() => sortColumn(editor, true)}><ArrowUpAZ size={ICON} /></ToolbarButton>
        <ToolbarButton label="Delete column" onClick={() => chain().deleteColumn().run()}><Trash2 size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Cells">
        <ToolbarButton label="Merge cells" disabled={!state.canMerge} onClick={() => chain().mergeCells().run()}><TableCellsMerge size={ICON} /></ToolbarButton>
        <ToolbarButton label="Split cell" disabled={!state.canSplit} onClick={() => chain().splitCell().run()}><TableCellsSplit size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Headers">
        <ToolbarButton label="Header row" active={able?.headerRow} onClick={() => chain().toggleHeaderRow().run()}><PanelTop size={ICON} /></ToolbarButton>
        <ToolbarButton label="Header column" active={able?.headerColumn} onClick={() => chain().toggleHeaderColumn().run()}><PanelLeft size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Table">
        <ToolbarButton label="Border lines" active={!state.tableBorderless} onClick={() => chain().updateAttributes("table", { borderless: !state.tableBorderless }).run()}><Grid2x2 size={ICON} /></ToolbarButton>
        <ToolbarButton label="Distribute columns evenly" disabled={able?.evenColumns} onClick={() => distributeColumns(editor)}><Columns3 size={ICON} /></ToolbarButton>
        <ToolbarButton label="Delete table" onClick={() => chain().deleteTable().run()}><Trash2 size={ICON} /></ToolbarButton>
      </RibbonGroup>
    </>
  );
}
