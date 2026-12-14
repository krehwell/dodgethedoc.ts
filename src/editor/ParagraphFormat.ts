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

// A line on one side of a paragraph: its width and its distance from the text in pt.
export interface ParagraphBorder {
  width: number;
  color: string;
  style: "solid" | "double" | "dotted" | "dashed";
  space: number;
}
export const BORDER_SIDES = ["top", "bottom", "left", "right"] as const;
export type ParagraphBorders = Partial<Record<(typeof BORDER_SIDES)[number], ParagraphBorder>>;

function readBorders(element: HTMLElement): ParagraphBorders | null {
  try {
    return element.dataset.borders ? JSON.parse(element.dataset.borders) : null;
  } catch {
    return null;
  }
}

// CSS needs 3 lines' worth of width to draw a double line.
const cssWidth = (border: ParagraphBorder) => (border.style === "double" ? Math.max(border.width * 3, 2.25) : border.width);
// Word's default tab width: half an inch.
export const INDENT_STEP = 48;

const px = (property: string) => ({
  default: null,
  parseHTML: (element: HTMLElement) => parseFloat(element.style.getPropertyValue(property)) || null,
});

// Word's paragraph settings that are not alignment or line spacing: indents (px), the space
// before and after (pt), the background color and the border lines. All null means "the
// editor's own look".
export const ParagraphFormat = Extension.create({
  name: "paragraphFormat",

  addGlobalAttributes() {
    // The bullet or number of a list item is as big as the text of its first paragraph.
    const markSize = {
      default: null,
      parseHTML: (element: HTMLElement) => (element.style.fontSize.endsWith("pt") ? parseFloat(element.style.fontSize) : null),
      renderHTML: (attrs: Record<string, unknown>) => (attrs.markSize ? { style: `font-size: ${attrs.markSize}pt` } : {}),
    };
    // The font of that text: bullets, numbers and heading numbers are written in it.
    const markFont = {
      default: null,
      parseHTML: (element: HTMLElement) => element.dataset.font ?? null,
      renderHTML: (attrs: Record<string, unknown>) => (attrs.markFont ? { "data-font": attrs.markFont, style: `font-family: ${JSON.stringify(attrs.markFont)}` } : {}),
    };
    return [
      { types: ["listItem"], attributes: { markSize, markFont } },
      {
        // The number Word gives a numbered heading ("1.2", "CHAPTER 3"), shown in front of it.
        // shortcut: read from the file and not counted on: a new heading has no number. Count
        // them here when headings get a "numbered" switch.
        types: ["heading"],
        attributes: {
          number: {
            default: null,
            parseHTML: (element: HTMLElement) => element.dataset.number ?? null,
            renderHTML: (attrs: Record<string, unknown>) => (attrs.number ? { "data-number": attrs.number } : {}),
          },
        },
      },
      {
        types: BLOCKS,
        attributes: {
          indentLeft: { ...px("margin-left"), renderHTML: (attrs) => (attrs.indentLeft ? { style: `margin-left: ${attrs.indentLeft}px` } : {}) },
          // A right tab stop (the page numbers of a table of contents) sits in the right indent,
          // where CSS lets no text go. So such a paragraph is shown without its right indent.
          // shortcut: a title too long for its line then wraps at the margin, not at the indent.
          indentRight: {
            default: null,
            parseHTML: (element) => Number(element.dataset.indentRight) || null,
            renderHTML: (attrs) => {
              if (!attrs.indentRight) return {};
              const reachesMargin = (attrs.tabs as { align: string }[] | null)?.some((stop) => stop.align === "right");
              return { "data-indent-right": attrs.indentRight, ...(reachesMargin ? {} : { style: `margin-right: ${attrs.indentRight}px` }) };
            },
          },
          // Negative is a hanging indent. Such a paragraph is a closed box of a set width: its
          // first line reaches out to the left, and would else slip into the gap beside the float
          // that ends a page.
          // shortcut: so it moves to the next page as a whole instead of line by line.
          indentFirst: {
            ...px("text-indent"),
            renderHTML: (attrs) => {
              if (!attrs.indentFirst) return {};
              const reachesMargin = (attrs.tabs as { align: string }[] | null)?.some((stop) => stop.align === "right");
              const sides = (attrs.indentLeft ?? 0) + (reachesMargin ? 0 : (attrs.indentRight ?? 0));
              const closed = attrs.indentFirst < 0 ? `; display: flow-root; box-sizing: border-box; width: calc(100% - ${sides}px)` : "";
              return { style: `text-indent: ${attrs.indentFirst}px${closed}` };
            },
          },
          // Padding, not margin: the space above a heading is padding in document.css too.
          // With a background or a line above, the space must stay outside of them: a margin.
          spaceBefore: {
            default: null,
            parseHTML: (element) => (element.dataset.before ? Number(element.dataset.before) : null),
            renderHTML: (attrs) =>
              attrs.spaceBefore === null
                ? {}
                : { "data-before": attrs.spaceBefore, style: `${attrs.shade || attrs.borders ? "margin-top" : "padding-top"}: ${attrs.spaceBefore}pt` },
          },
          spaceAfter: {
            default: null,
            parseHTML: (element) => (element.style.marginBottom ? parseFloat(element.style.marginBottom) : null),
            renderHTML: (attrs) => (attrs.spaceAfter === null ? {} : { style: `margin-bottom: ${attrs.spaceAfter}pt` }),
          },
          // The text size the lines of the paragraph are made for (pt), Word's size of the
          // paragraph mark. Without it a paragraph of small text would keep lines for 12 pt.
          markSize,
          markFont,
          shade: {
            default: null,
            parseHTML: (element) => element.style.backgroundColor || null,
            renderHTML: (attrs) => (attrs.shade ? { style: `background-color: ${attrs.shade}` } : {}),
          },
          borders: {
            default: null,
            parseHTML: readBorders,
            renderHTML: (attrs) => {
              const borders = attrs.borders as ParagraphBorders | null;
              if (!borders) return {};
              const style = BORDER_SIDES.flatMap((side) => {
                const border = borders[side];
                return border ? [`border-${side}: ${cssWidth(border)}pt ${border.style} ${border.color}`, `padding-${side}: ${border.space}pt`] : [];
              });
              return { "data-borders": JSON.stringify(borders), style: style.join("; ") };
            },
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
