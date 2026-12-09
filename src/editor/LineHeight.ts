import { Extension } from "@tiptap/core";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    blockLineHeight: {
      setBlockLineHeight: (lineHeight: string) => ReturnType;
      unsetBlockLineHeight: () => ReturnType;
    };
  }
}

const BLOCKS = ["paragraph", "heading"];

// Line spacing as a block attribute (like Word's paragraph spacing), not a text mark.
export const LineHeight = Extension.create({
  name: "blockLineHeight",

  addGlobalAttributes() {
    return [
      {
        types: BLOCKS,
        attributes: {
          lineHeight: {
            default: null,
            parseHTML: (element) => element.style.lineHeight || null,
            renderHTML: (attributes) =>
              attributes.lineHeight ? { style: `line-height: ${attributes.lineHeight}` } : {},
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      setBlockLineHeight:
        (lineHeight) =>
        ({ commands }) =>
          BLOCKS.map((type) => commands.updateAttributes(type, { lineHeight })).some(Boolean),
      unsetBlockLineHeight:
        () =>
        ({ commands }) =>
          BLOCKS.map((type) => commands.resetAttributes(type, "lineHeight")).some(Boolean),
    };
  },
});
