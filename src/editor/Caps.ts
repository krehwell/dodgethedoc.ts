import { Extension } from "@tiptap/core";

// Word's "All caps" and "Small caps": how the text is shown, the letters stay as typed.
// Kept on the text style mark, next to color and font.
export const Caps = Extension.create({
  name: "caps",

  addGlobalAttributes() {
    return [
      {
        types: ["textStyle"],
        attributes: {
          caps: {
            default: null,
            parseHTML: (element) => (element.style.textTransform === "uppercase" ? "all" : element.style.fontVariant === "small-caps" ? "small" : null),
            renderHTML: (attrs) =>
              attrs.caps === "all" ? { style: "text-transform: uppercase" } : attrs.caps === "small" ? { style: "font-variant: small-caps" } : {},
          },
        },
      },
    ];
  },
});
