import { Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";

// Background color of a table cell, the `background` attribute.
// The cells of the paginated table draw themselves and ignore HTML attributes, so the color
// is put on with a decoration.
export const CellColor = Extension.create({
  name: "cellColor",

  addGlobalAttributes() {
    return [
      {
        types: ["tableCell", "tableHeader"],
        attributes: {
          background: {
            default: null,
            parseHTML: (element) => element.style.backgroundColor || null,
            renderHTML: (attrs) => (attrs.background ? { style: `background-color: ${attrs.background}` } : {}),
          },
        },
      },
    ];
  },

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey("cellColor"),
        props: {
          decorations(state) {
            const colored: Decoration[] = [];
            state.doc.descendants((node, pos) => {
              if (node.attrs.background) colored.push(Decoration.node(pos, pos + node.nodeSize, { style: `background-color: ${node.attrs.background}` }));
              // Only tables hold cells: skip the inside of everything else.
              return node.type.name.startsWith("table") || node.type.name === "doc";
            });
            return DecorationSet.create(state.doc, colored);
          },
        },
      }),
    ];
  },
});
