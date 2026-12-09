import { Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";

// Clicking the blank part of a page (below the last line) focuses the editor, but when the
// focus came from a field that has just been removed (a sidebar input) the browser has no
// caret anywhere, and everything typed is thrown away. Put the caret back where it was.
export const RestoreCaret = Extension.create({
  name: "restoreCaret",

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey("restoreCaret"),
        props: {
          handleDOMEvents: {
            focus(view) {
              // After the browser and ProseMirror had their turn to place the caret.
              setTimeout(() => {
                if (view.isDestroyed || !view.hasFocus()) return;
                const selection = view.dom.ownerDocument.getSelection();
                if (!selection || (selection.rangeCount && view.dom.contains(selection.anchorNode))) return;
                const anchor = view.domAtPos(view.state.selection.anchor);
                const head = view.domAtPos(view.state.selection.head);
                selection.setBaseAndExtent(anchor.node, anchor.offset, head.node, head.offset);
              });
              return false;
            },
          },
        },
      }),
    ];
  },
});
