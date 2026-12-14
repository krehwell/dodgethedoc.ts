import { Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";

// A table without border lines, the kind Word files use to lay out a resume or a form, and
// the color of the lines of a table that has them (Word draws black ones, the editor's own
// tables have light ones).
// The paginated table draws itself and ignores HTML attributes (see CellColor.ts), so the
// class that hides the lines and the color are put on with a decoration.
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
          lineColor: {
            default: null,
            parseHTML: (element) => element.dataset.lineColor ?? null,
            renderHTML: (attrs) => (attrs.lineColor ? { "data-line-color": attrs.lineColor } : {}),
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
              if (node.type.name === "table" && (node.attrs.borderless || node.attrs.lineColor)) {
                // Black lines follow the text color, so they stay visible on a dark page.
                const color = node.attrs.lineColor === "#000000" ? "var(--page-text)" : node.attrs.lineColor;
                tables.push(
                  Decoration.node(pos, pos + node.nodeSize, {
                    ...(node.attrs.borderless ? { class: "table--borderless" } : {}),
                    ...(color ? { style: `--table-border: ${color}` } : {}),
                  }),
                );
              }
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
