import type { Editor, JSONContent } from "@tiptap/core";
import type { PaginationPlusOptions } from "tiptap-pagination-plus";
import { EDGE_SLOTS, type Edge, type PageSetup, pageDimensions } from "./pageSetup";

export type { PageSetup };

export const PAGE_GAP = 16;

const escape = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const MARK_TAGS: Record<string, string> = { bold: "strong", italic: "em", underline: "u", strike: "s" };
const STYLE_NAMES: Record<string, string> = {
  color: "color",
  backgroundColor: "background-color",
  fontFamily: "font-family",
  fontSize: "font-size",
};

function slotHtml(nodes: JSONContent[]) {
  return nodes
    .map((node) => {
      let html = escape(node.text ?? "");
      for (const mark of node.marks ?? []) {
        const tag = MARK_TAGS[mark.type];
        if (tag) html = `<${tag}>${html}</${tag}>`;
        if (mark.type !== "textStyle") continue;
        const style = Object.entries(mark.attrs ?? {})
          .filter(([name, value]) => value && STYLE_NAMES[name])
          .map(([name, value]) => `${STYLE_NAMES[name]}: ${escape(String(value))}`)
          .join("; ");
        if (style) html = `<span style="${style}">${html}</span>`;
      }
      return html;
    })
    .join("");
}

// "{page}" is filled in by the pagination extension, "{total}" by the --page-total CSS
// variable that syncPageTotal keeps up to date.
function edgeHtml(edge: Edge) {
  if (EDGE_SLOTS.every((slot) => edge[slot].length === 0)) return "";
  const slots = EDGE_SLOTS.map((slot) => `<div>${slotHtml(edge[slot])}</div>`).join("");
  return `<div class="edge">${slots}</div>`.replace(/\{total\}/g, '<span class="page-total"></span>');
}

export function syncPageTotal(editor: Editor) {
  const pages = editor.view.dom.querySelectorAll(".rm-page-break").length || 1;
  editor.view.dom.style.setProperty("--page-total", `"${pages}"`);
  return pages;
}

export function paginationOptions(setup: PageSetup): Partial<PaginationPlusOptions> {
  const { width, height } = pageDimensions(setup);
  return {
    pageWidth: width,
    pageHeight: height,
    pageGap: PAGE_GAP,
    pageGapBorderSize: 1,
    pageGapBorderColor: "var(--page-border)",
    pageBreakBackground: "var(--canvas)",
    // The header and footer sit inside the page margin, the body text starts below it.
    marginTop: Math.round(setup.marginTop / 2),
    marginBottom: Math.round(setup.marginBottom / 2),
    contentMarginTop: Math.round(setup.marginTop / 4),
    contentMarginBottom: Math.round(setup.marginBottom / 4),
    marginLeft: setup.marginLeft,
    marginRight: setup.marginRight,
    // All three slots go into the library's left part, document.css stretches it over the line.
    headerLeft: edgeHtml(setup.header),
    headerRight: "",
    footerLeft: edgeHtml(setup.footer),
    footerRight: "",
  };
}

export function applyPageSetup(editor: Editor, setup: PageSetup) {
  const options = paginationOptions(setup);
  editor
    .chain()
    .updatePageWidth(options.pageWidth!)
    .updatePageHeight(options.pageHeight!)
    .updateMargins({
      top: options.marginTop!,
      bottom: options.marginBottom!,
      left: options.marginLeft!,
      right: options.marginRight!,
    })
    .updateContentMargins({ top: options.contentMarginTop!, bottom: options.contentMarginBottom! })
    .updateHeaderContent(options.headerLeft!, options.headerRight!)
    .updateFooterContent(options.footerLeft!, options.footerRight!)
    .run();
}
