import { Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";

// The look of a table cell: its background color, where its text sits between top and bottom,
// and the sides it has no line on ("tb" = none at the top and the bottom).
// The cells of the paginated table draw themselves and ignore HTML attributes, so the look
// is put on with a decoration.
export const CELL_SIDES = { t: "top", r: "right", b: "bottom", l: "left" } as const;

// True for a "#rrggbb" color that dark text reads well on.
function isLight(color: string): boolean {
  const [red = 0, green = 0, blue = 0] = (color.match(/^#(..)(..)(..)$/) ?? []).slice(1).map((part) => parseInt(part, 16));
  return 0.299 * red + 0.587 * green + 0.114 * blue > 150;
}

function cellLook(attrs: Record<string, unknown>): { style?: string; class?: string } {
  const sides = [...String(attrs.noLines ?? "")].filter((side) => side in CELL_SIDES);
  const classes = [...sides.map((side) => `cell--no-${side}`), ...(attrs.valign ? [`cell--${attrs.valign}`] : [])];
  return {
    // On a light fill the text is dark, also on the dark page.
    ...(attrs.background ? { style: `background-color: ${attrs.background}${isLight(String(attrs.background)) ? "; color: #222325" : ""}` } : {}),
    ...(classes.length ? { class: classes.join(" ") } : {}),
  };
}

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
          valign: {
            default: null,
            parseHTML: (element) => (["middle", "bottom"].includes(element.style.verticalAlign) ? element.style.verticalAlign : null),
            renderHTML: (attrs) => (attrs.valign ? { style: `vertical-align: ${attrs.valign}` } : {}),
          },
          noLines: {
            default: null,
            parseHTML: (element) => element.dataset.noLines ?? null,
            renderHTML: (attrs) => (attrs.noLines ? { "data-no-lines": attrs.noLines } : {}),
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
              const look = node.type.name === "tableCell" || node.type.name === "tableHeader" ? cellLook(node.attrs) : {};
              if (look.style || look.class) colored.push(Decoration.node(pos, pos + node.nodeSize, look));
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
