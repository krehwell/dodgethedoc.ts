import { Node, mergeAttributes } from "@tiptap/core";
import { TextSelection } from "@tiptap/pm/state";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    textBox: {
      insertTextBox: () => ReturnType;
    };
  }
}

export const TEXT_BOX_WIDTH = 240;
export const TEXT_BOX_BORDER = "#222325";

// Word's text box: a frame with its own paragraphs, tables and images in it.
// shortcut: it sits in the line of the text. Word can also float one anywhere on the page
// with the text flowing around it, the pagination layer has no place for that.
export const TextBox = Node.create({
  name: "textBox",
  group: "block",
  content: "block+",
  isolating: true,
  defining: true,

  addAttributes() {
    return {
      width: {
        default: TEXT_BOX_WIDTH,
        parseHTML: (element) => parseFloat(element.style.width) || TEXT_BOX_WIDTH,
        renderHTML: (attrs) => ({ style: `width: ${attrs.width}px` }),
      },
      // Colors, null for "no fill" and "no line".
      fill: {
        default: null,
        parseHTML: (element) => element.style.backgroundColor || null,
        renderHTML: (attrs) => (attrs.fill ? { style: `background-color: ${attrs.fill}` } : {}),
      },
      border: {
        default: TEXT_BOX_BORDER,
        parseHTML: (element) => element.dataset.border || null,
        renderHTML: (attrs) => (attrs.border ? { "data-border": attrs.border, style: `border-color: ${attrs.border}` } : {}),
      },
    };
  },

  parseHTML() {
    return [{ tag: "div[data-text-box]" }];
  },

  renderHTML({ HTMLAttributes }) {
    return ["div", mergeAttributes(HTMLAttributes, { "data-text-box": "", class: "text-box" }), 0];
  },

  addCommands() {
    return {
      insertTextBox:
        () =>
        ({ state, tr, dispatch }) => {
          // After the paragraph the cursor is in (not in the middle of it), cursor in the box.
          const { $from } = state.selection;
          const box = this.type.createAndFill();
          const index = $from.indexAfter($from.depth - 1);
          if (!box || !$from.depth || !$from.node($from.depth - 1).canReplaceWith(index, index, this.type)) return false;
          const pos = $from.after();
          if (dispatch) dispatch(tr.insert(pos, box).setSelection(TextSelection.near(tr.doc.resolve(pos + 1))).scrollIntoView());
          return true;
        },
    };
  },
});
