import { Extension } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { Plugin, PluginKey } from "@tiptap/pm/state";

// tiptap-table-plus draws a table with vertically merged cells as "row groups": rows that
// share a merged cell are wrapped in one tableRowGroup, so a page break never cuts through
// a merged cell. Its own plugin that keeps those groups up to date has two bugs:
//   - with more than one table to regroup it uses stale positions and eats nearby text
//   - it rebuilds the table node and loses the column widths
// This plugin does the same regrouping correctly and runs first, so the library's plugin
// always finds the groups already right and does nothing.
export const TableRowGroups = Extension.create({
  name: "tableRowGroups",
  priority: 1000,

  addProseMirrorPlugins() {
    const { schema } = this.editor;
    return [
      new Plugin({
        key: new PluginKey("tableRowGroups"),
        appendTransaction(transactions, _oldState, newState) {
          if (!transactions.some((transaction) => transaction.docChanged)) return null;
          const tr = newState.tr;

          newState.doc.descendants((table, pos) => {
            if (table.type.name !== "table") return true;

            const rows: ProseMirrorNode[] = [];
            const current: number[] = []; // rows per child, as the table is now
            table.forEach((child) => {
              if (child.type.name === "tableRowGroup") {
                current.push(child.childCount);
                child.forEach((row) => rows.push(row));
              } else {
                current.push(1);
                rows.push(child);
              }
            });

            const groups = groupRows(rows);
            const wanted = groups.map((group) => group.length);
            if (wanted.join() !== current.join()) {
              // Once one group holds several rows, every row sits in a group.
              const grouped = wanted.some((size) => size > 1);
              const children = grouped ? groups.map((group) => schema.nodes.tableRowGroup!.create(null, group)) : rows;
              // Replace the rows only: the table node keeps its attributes.
              const start = tr.mapping.map(pos);
              tr.replaceWith(start + 1, start + table.nodeSize - 1, children);
            }
            return false;
          });

          return tr.docChanged ? tr : null;
        },
      }),
    ];
  },
});

// Consecutive rows that are tied together by a cell spanning several rows.
function groupRows(rows: ProseMirrorNode[]): ProseMirrorNode[][] {
  const groups: ProseMirrorNode[][] = [];
  let groupEnd = -1; // index of the last row the current group must still include
  rows.forEach((row, index) => {
    let span = 1;
    row.forEach((cell) => (span = Math.max(span, cell.attrs.rowspan || 1)));
    if (index > groupEnd) groups.push([]);
    groups.at(-1)!.push(row);
    groupEnd = Math.max(groupEnd, Math.min(index + span - 1, rows.length - 1));
  });
  return groups;
}
