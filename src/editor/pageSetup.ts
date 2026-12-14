// Page geometry and header/footer content. One object travels through the whole app:
// the editor paginates with it, the DOCX export writes it, the DOCX import reads it back.
// All lengths are CSS px at 96 dpi (1 inch = 96 px).

import type { JSONContent } from "@tiptap/core";

export interface PageSetup {
  size: PageSizeName;
  // Width and height (portrait) of a sheet that is none of the named sizes. Wins over `size`.
  custom?: { width: number; height: number };
  landscape: boolean;
  marginTop: number;
  marginBottom: number;
  marginLeft: number;
  marginRight: number;
  header: Edge;
  footer: Edge;
}

// A header or footer: three slots on one line, like Word's default tab stops.
// Each slot holds the inline content of one paragraph (text with bold, color, font...).
// The text "{page}" and "{total}" is replaced with the page number and page count.
// shortcut: text only, no images or several lines. Add them when a logo in the header is needed.
export interface Edge {
  left: JSONContent[];
  center: JSONContent[];
  right: JSONContent[];
}
export const EDGE_SLOTS = ["left", "center", "right"] as const;

export const edgeText = (text: string): JSONContent[] => (text ? [{ type: "text", text }] : []);

export type PageSizeName = "A4" | "Letter" | "Legal" | "A5";

export const PAGE_SIZES: Record<PageSizeName, { width: number; height: number }> = {
  A4: { width: 794, height: 1123 },
  Letter: { width: 816, height: 1056 },
  Legal: { width: 816, height: 1344 },
  A5: { width: 559, height: 794 },
};

export const DEFAULT_PAGE_SETUP: PageSetup = {
  size: "A4",
  landscape: false,
  marginTop: 96,
  marginBottom: 96,
  marginLeft: 96,
  marginRight: 96,
  header: { left: [], center: [], right: [] },
  footer: { left: [], center: [], right: edgeText("{page} of {total}") },
};

// Width and height of the sheet, turned when the page is landscape.
export function pageDimensions(setup: Pick<PageSetup, "size" | "landscape" | "custom">) {
  const { width, height } = setup.custom ?? PAGE_SIZES[setup.size];
  return setup.landscape ? { width: height, height: width } : { width, height };
}

// Word's margin presets, in px.
export const MARGIN_PRESETS = [
  { label: "Normal", hint: "2.54 cm on all sides", vertical: 96, horizontal: 96 },
  { label: "Narrow", hint: "1.27 cm on all sides", vertical: 48, horizontal: 48 },
  { label: "Wide", hint: "Top and bottom 2.54 cm, sides 3.81 cm", vertical: 96, horizontal: 144 },
] as const;

// How far (px) a sheet may be off a named size and still be that size.
const SIZE_TOLERANCE = 6;

// The named size of a portrait sheet (width below height), or its own size when it is none of them.
export function pageSizeOf(width: number, height: number): Pick<PageSetup, "size" | "custom"> {
  const size = closestPageSize(width, height);
  const named = PAGE_SIZES[size];
  const fits = Math.abs(named.width - width) <= SIZE_TOLERANCE && Math.abs(named.height - height) <= SIZE_TOLERANCE;
  return fits ? { size } : { size, custom: { width, height } };
}

function closestPageSize(width: number, height: number): PageSizeName {
  let best: PageSizeName = "A4";
  let bestDistance = Infinity;
  for (const [name, size] of Object.entries(PAGE_SIZES) as [PageSizeName, { width: number; height: number }][]) {
    const distance = Math.abs(size.width - width) + Math.abs(size.height - height);
    if (distance < bestDistance) {
      best = name;
      bestDistance = distance;
    }
  }
  return best;
}
