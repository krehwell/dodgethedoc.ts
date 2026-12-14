import { Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";

// A table without border lines, the kind Word files use to lay out a resume or a form.
// The paginated table draws itself and ignores HTML attributes (see CellColor.ts), so the
// class that hides the lines is put on with a decoration.
export const TableBorders = Extension.create({
  name: "tableBorders",

  addGlobalAttributes() {
    return [
      {
        types: ["table"],
        attributes: {
          borderless: {
            default: false,
            parseHTML: (element) => element.dataset.borderless === "true",
            renderHTML: (attrs) => (attrs.borderless ? { "data-borderless": "true" } : {}),
          },
        },
      },
    ];
  },

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey("tableBorders"),
        props: {
          decorations(state) {
            const tables: Decoration[] = [];
            state.doc.descendants((node, pos) => {
              if (node.type.name === "table" && node.attrs.borderless) tables.push(Decoration.node(pos, pos + node.nodeSize, { class: "table--borderless" }));
              // A table can sit in a cell or a text box: look inside everything but text blocks.
              return !node.isTextblock;
            });
            return DecorationSet.create(state.doc, tables);
          },
        },
      }),
    ];
  },
});
