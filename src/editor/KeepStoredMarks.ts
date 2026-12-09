import { Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { ReplaceStep } from "@tiptap/pm/transform";

// Pick a font (or bold, a color...) on an empty line, then change the alignment, the line
// spacing or the list type, and ProseMirror forgets the font: any change to the document
// clears the formatting waiting for the next typed character. Word keeps it, so this does too.
// Typing and deleting (ReplaceStep) still clear it as usual.
export const KeepStoredMarks = Extension.create({
  name: "keepStoredMarks",

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey("keepStoredMarks"),
        appendTransaction(transactions, oldState, newState) {
          // A text style with every attribute cleared ("Default color") carries nothing.
          const marks = oldState.storedMarks?.filter(
            (mark) => mark.type.name !== "textStyle" || Object.values(mark.attrs).some((value) => value != null),
          );
          if (!marks?.length || newState.storedMarks || !newState.selection.empty) return null;
          const changes = transactions.filter((transaction) => transaction.docChanged);
          const onlyBlockChanges =
            changes.length > 0 &&
            changes.every((transaction) => transaction.steps.every((step) => !(step instanceof ReplaceStep)));
          return onlyBlockChanges ? newState.tr.setStoredMarks(marks) : null;
        },
      }),
    ];
  },
});
