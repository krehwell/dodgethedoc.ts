import { Extension } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet, type EditorView } from "@tiptap/pm/view";

// Where a tab in a paragraph jumps to: the distance from the left page margin (px), how the
// text after the tab sits at that place, and what fills the gap.
export interface TabStop {
  pos: number;
  align: "left" | "center" | "right";
  leader?: "dot" | "hyphen" | "underscore";
}

// Word's tab stops when a paragraph sets none: every half inch.
const DEFAULT_STEP = 48;
// A tab is never thinner than this, also when the text after it does not fit before its stop.
const MIN_WIDTH = 4;
// How often one change is measured again. Each pass can move the text after a tab.
const MAX_PASSES = 4;

interface Tab {
  width: number;
  leader?: TabStop["leader"];
}
// Position of a tab character in the document -> how wide it is drawn.
type Tabs = Map<number, Tab>;

const key = new PluginKey<{ tabs: Tabs; decorations: DecorationSet }>("tabStops");

// Paragraphs whose tabs do not fall on the default stops: with stops of their own, or with a
// hanging indent (the indent is a stop too). All other tabs are left to CSS `tab-size`.
const hasStops = (node: ProseMirrorNode) => node.isTextblock && (node.attrs.tabs?.length > 0 || node.attrs.indentFirst < 0);

function decorate(doc: ProseMirrorNode, tabs: Tabs): DecorationSet {
  const decorations: Decoration[] = [];
  doc.descendants((node, pos) => {
    if (!hasStops(node)) return true;
    node.forEach((child, offset) => {
      if (!child.isText) return;
      for (let index = child.text!.indexOf("\t"); index >= 0; index = child.text!.indexOf("\t", index + 1)) {
        const at = pos + 1 + offset + index;
        const tab = tabs.get(at);
        decorations.push(
          Decoration.inline(at, at + 1, {
            class: "tab",
            style: `tab-size: ${tab?.width ?? DEFAULT_STEP}px`,
            ...(tab?.leader ? { "data-leader": tab.leader } : {}),
          }),
        );
      }
    });
    return false;
  });
  return DecorationSet.create(doc, decorations);
}

// The stop a tab at `x` jumps to.
function nextStop(stops: TabStop[], x: number): TabStop {
  return stops.find((stop) => stop.pos > x + 0.5) ?? { pos: (Math.floor(x / DEFAULT_STEP) + 1) * DEFAULT_STEP, align: "left" };
}

// How wide every tab has to be so the text after it starts (or ends, or is centered) at its
// stop. Only reads the page: the widths are applied as decorations by the plugin.
function measure(view: EditorView): Tabs {
  const tabs: Tabs = new Map();
  const blocks = new Map<Element, HTMLElement[]>();
  for (const span of view.dom.querySelectorAll<HTMLElement>(".tab")) {
    const block = span.closest("p, h1, h2, h3, h4, h5, h6");
    if (block) blocks.set(block, [...(blocks.get(block) ?? []), span]);
  }

  for (const [block, spans] of blocks) {
    const node = view.state.doc.resolve(view.posAtDOM(block, 0)).parent;
    const box = block.getBoundingClientRect();
    // The page can be zoomed: lengths on screen / scale = lengths in the document.
    const scale = box.width / ((block as HTMLElement).offsetWidth || box.width) || 1;
    const indent = Number(node.attrs.indentLeft) || 0;
    const origin = box.left / scale - indent;
    const edge = box.right / scale - origin;
    const stops: TabStop[] = [...((node.attrs.tabs as TabStop[] | null) ?? [])];
    if (node.attrs.indentFirst < 0) stops.push({ pos: indent, align: "left" });
    stops.sort((a, b) => a.pos - b.pos);

    let previous: { box: DOMRect; end: number } | undefined;
    spans.forEach((span, index) => {
      const at = view.posAtDOM(span, 0);
      const rect = span.getBoundingClientRect();
      // After another tab on the same line, the place of this one follows from the new
      // width of that tab and the text between the two.
      const sameLine = previous && Math.abs(previous.box.bottom - rect.bottom) < 3;
      const x = sameLine ? previous!.end + (rect.left - previous!.box.right) / scale : rect.left / scale - origin;
      const stop = nextStop(stops, x);

      // A stop past the right edge of the paragraph would push the text after it to the next line.
      let width = Math.min(stop.pos, edge) - x;
      if (stop.align !== "left") {
        // The text up to the next tab or the end of the paragraph.
        const range = document.createRange();
        range.setStartAfter(span);
        const next = spans[index + 1];
        if (next) range.setEndBefore(next);
        else range.setEnd(block, block.childNodes.length);
        const text = [...range.getClientRects()].reduce((sum, piece) => sum + piece.width, 0) / scale;
        // One pixel short: text widths are fractions, and a line that is too long by one wraps.
        width = Math.floor(width - (stop.align === "right" ? text : text / 2)) - 1;
      }
      width = Math.max(MIN_WIDTH, Math.round(width * 10) / 10);
      tabs.set(at, { width, leader: stop.leader });
      previous = { box: rect, end: x + width };
    });
  }
  return tabs;
}

const same = (a: Tabs, b: Tabs) => a.size === b.size && [...a].every(([at, tab]) => Math.abs((b.get(at)?.width ?? -99) - tab.width) < 0.5 && b.get(at)?.leader === tab.leader);

// Word's tab stops: a tab jumps to the next stop of its paragraph, with the text after it
// left, centered or right at that place and dots or a line in the gap. A table of contents
// and the dates at the right edge of a CV are made this way.
export const TabStops = Extension.create({
  name: "tabStops",

  addGlobalAttributes() {
    return [
      {
        types: ["paragraph", "heading"],
        attributes: {
          tabs: {
            default: null,
            parseHTML: (element) => {
              try {
                return element.dataset.tabs ? JSON.parse(element.dataset.tabs) : null;
              } catch {
                return null;
              }
            },
            renderHTML: (attrs) => (attrs.tabs?.length ? { "data-tabs": JSON.stringify(attrs.tabs) } : {}),
          },
        },
      },
    ];
  },

  addProseMirrorPlugins() {
    return [
      new Plugin({
        key,
        state: {
          init: (_, state) => ({ tabs: new Map(), decorations: decorate(state.doc, new Map()) }),
          apply(tr, value) {
            const measured = tr.getMeta(key) as Tabs | undefined;
            if (measured) return { tabs: measured, decorations: decorate(tr.doc, measured) };
            if (!tr.docChanged) return value;
            // Until they are measured again the tabs keep their width at their new place.
            const tabs: Tabs = new Map([...value.tabs].map(([at, tab]) => [tr.mapping.map(at), tab]));
            return { tabs, decorations: decorate(tr.doc, tabs) };
          },
        },
        props: { decorations: (state) => key.getState(state)?.decorations },
        view(view) {
          let frame = 0;
          let passes = 0;
          const run = () => {
            frame = 0;
            if (view.isDestroyed) return;
            const tabs = measure(view);
            if (same(tabs, key.getState(view.state)!.tabs)) return void (passes = 0);
            if (passes++ >= MAX_PASSES) return void (passes = 0);
            view.dispatch(view.state.tr.setMeta(key, tabs).setMeta("addToHistory", false));
          };
          const schedule = () => (frame ||= requestAnimationFrame(run));
          // The page width, the zoom and the fonts change where the text sits.
          const resize = new ResizeObserver(schedule);
          resize.observe(view.dom);
          void document.fonts?.ready.then(schedule);
          return {
            update: schedule,
            destroy() {
              cancelAnimationFrame(frame);
              resize.disconnect();
            },
          };
        },
      }),
    ];
  },
});
