import { Node, mergeAttributes } from "@tiptap/core";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    pageBreak: {
      insertPageBreak: () => ReturnType;
    };
  }
}

// A manual page break. The node view stretches itself to the end of the current page,
// so whatever follows starts at the top of the next one.
export const PageBreak = Node.create({
  name: "pageBreak",
  group: "block",
  atom: true,
  selectable: true,

  parseHTML() {
    return [{ tag: "div[data-page-break]" }];
  },

  renderHTML({ HTMLAttributes }) {
    return ["div", mergeAttributes(HTMLAttributes, { "data-page-break": "" })];
  },

  addCommands() {
    return {
      insertPageBreak:
        () =>
        ({ chain }) =>
          chain().insertContent([{ type: this.name }, { type: "paragraph" }]).run(),
    };
  },

  addKeyboardShortcuts() {
    return { "Mod-Enter": () => this.editor.commands.insertPageBreak() };
  },

  addNodeView() {
    // `view` and not `editor.view`: node views are built while the editor is still mounting.
    return ({ editor, view }) => {
      const dom = document.createElement("div");
      dom.dataset.pageBreak = "";
      dom.contentEditable = "false";

      const fit = () => {
        dom.style.height = "0px";
        const top = dom.getBoundingClientRect().top;
        // The pagination layer marks the end of each page's content area with ".breaker".
        const breakers = view.dom.querySelectorAll<HTMLElement>(".rm-page-break .breaker");
        for (const breaker of breakers) {
          const breakerTop = breaker.getBoundingClientRect().top;
          if (breakerTop > top + 1) {
            // Rects are in screen px, the height is set in layout px: undo the page zoom.
            const zoom = dom.getBoundingClientRect().width / (dom.offsetWidth || 1) || 1;
            dom.style.height = `${Math.max(0, (breakerTop - top) / zoom - 1)}px`;
            return;
          }
        }
      };

      // Layout above the break changes on every edit, so re-fit after each one.
      const schedule = () => requestAnimationFrame(fit);
      editor.on("transaction", schedule);
      const observer = new ResizeObserver(schedule);
      observer.observe(view.dom);
      schedule();

      return {
        dom,
        destroy() {
          editor.off("transaction", schedule);
          observer.disconnect();
        },
      };
    };
  },
});
