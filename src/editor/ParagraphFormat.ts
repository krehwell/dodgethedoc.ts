import { Extension } from "@tiptap/core";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    paragraphFormat: {
      // Moves the left indent of the selected paragraphs by `steps` tab widths (negative: back).
      indentBlocks: (steps: number) => ReturnType;
    };
  }
}

const BLOCKS = ["paragraph", "heading"];
// Word's default tab width: half an inch.
export const INDENT_STEP = 48;

const px = (property: string) => ({
  default: null,
  parseHTML: (element: HTMLElement) => parseFloat(element.style.getPropertyValue(property)) || null,
});

// Word's paragraph settings that are not alignment or line spacing: indents (px), the space
// before and after (pt) and the background color. All null means "the editor's own look".
export const ParagraphFormat = Extension.create({
  name: "paragraphFormat",

  addGlobalAttributes() {
    return [
      {
        types: BLOCKS,
        attributes: {
          indentLeft: { ...px("margin-left"), renderHTML: (attrs) => (attrs.indentLeft ? { style: `margin-left: ${attrs.indentLeft}px` } : {}) },
          indentRight: { ...px("margin-right"), renderHTML: (attrs) => (attrs.indentRight ? { style: `margin-right: ${attrs.indentRight}px` } : {}) },
          // Negative is a hanging indent.
          indentFirst: { ...px("text-indent"), renderHTML: (attrs) => (attrs.indentFirst ? { style: `text-indent: ${attrs.indentFirst}px` } : {}) },
          // Padding, not margin: the space above a heading is padding in document.css too.
          spaceBefore: {
            default: null,
            parseHTML: (element) => (element.style.paddingTop ? parseFloat(element.style.paddingTop) : null),
            renderHTML: (attrs) => (attrs.spaceBefore === null ? {} : { style: `padding-top: ${attrs.spaceBefore}pt` }),
          },
          spaceAfter: {
            default: null,
            parseHTML: (element) => (element.style.marginBottom ? parseFloat(element.style.marginBottom) : null),
            renderHTML: (attrs) => (attrs.spaceAfter === null ? {} : { style: `margin-bottom: ${attrs.spaceAfter}pt` }),
          },
          shade: {
            default: null,
            parseHTML: (element) => element.style.backgroundColor || null,
            renderHTML: (attrs) => (attrs.shade ? { style: `background-color: ${attrs.shade}` } : {}),
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      indentBlocks:
        (steps) =>
        ({ state, tr, dispatch }) => {
          let changed = false;
          state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos) => {
            if (!BLOCKS.includes(node.type.name)) return;
            const next = Math.max(0, (node.attrs.indentLeft ?? 0) + steps * INDENT_STEP) || null;
            if (next === node.attrs.indentLeft) return;
            changed = true;
            tr.setNodeAttribute(pos, "indentLeft", next);
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
    };
  },
});
