import type { Editor } from "@tiptap/core";
import { TextSelection } from "@tiptap/pm/state";

// Inserts a table with a header row and puts the cursor in its first cell.
// Tiptap's own insertTable leaves an empty line above the table and, with the paginated
// table, the cursor somewhere else, so typing right after inserting went to the wrong place.
export function insertTable(editor: Editor, rows: number, columns: number) {
  return editor
    .chain()
    .focus()
    .command(({ tr, state, dispatch }) => {
      const { table, tableRow, tableHeader, tableCell } = state.schema.nodes;
      if (!table || !tableRow || !tableHeader || !tableCell) return false;

      const row = (cell: typeof tableCell) =>
        tableRow.create(null, Array.from({ length: columns }, () => cell.createAndFill()!));
      const node = table.create(null, [row(tableHeader), ...Array.from({ length: rows - 1 }, () => row(tableCell))]);

      const { $from } = state.selection;
      const inEmptyLine = $from.parent.isTextblock && $from.parent.content.size === 0;
      // An empty line is replaced by the table, otherwise the table goes below the current block.
      const pos = inEmptyLine ? $from.before() : $from.after();
      if (dispatch) {
        if (inEmptyLine) tr.replaceWith(pos, $from.after(), node);
        else tr.insert(pos, node);
        tr.setSelection(TextSelection.near(tr.doc.resolve(pos + 1))).scrollIntoView();
      }
      return true;
    })
    .run();
}
