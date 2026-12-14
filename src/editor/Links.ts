import { type Editor, Mark, mergeAttributes } from "@tiptap/core";
import Link from "@tiptap/extension-link";
import { Plugin, PluginKey } from "@tiptap/pm/state";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    bookmark: {
      setBookmark: (name: string) => ReturnType;
      removeBookmark: (name: string) => ReturnType;
    };
  }
}

const MAC = typeof navigator !== "undefined" && /Mac|iPhone|iPad/.test(navigator.platform);
export const FOLLOW_KEY = MAC ? "⌘" : "Ctrl";
// What a link may open. Anything else (javascript:, file:, data:) is never followed.
const OPENABLE = /^(https?:|mailto:|tel:)/i;
// The page asks the link bubble to open its edit field (Ctrl+K).
export const EDIT_LINK_EVENT = "dodgethedoc:edit-link";

// A link is internal when it points to a bookmark of this document: "#name".
export const bookmarkOf = (href: string) => (href.startsWith("#") ? decodeURIComponent(href.slice(1)) : null);

// What was typed as an address, made into one: "example.com/page" gets https://, an email
// address gets mailto:, like Word does. "#name", a full address or a file path stay as typed.
export function linkAddress(typed: string): string {
  const text = typed.trim();
  if (/^[a-z][a-z0-9+.-]*:(?!\d)/i.test(text)) return text; // has a scheme already ("host:8080" has not)
  if (/^[^\s@/]+@[^\s@/]+\.[a-z]{2,}$/i.test(text)) return `mailto:${text}`;
  if (/^(www\.|[a-z0-9-]+(\.[a-z0-9-]+)*\.[a-z]{2,}([/:?#]|$))/i.test(text) && !/\.(docx?|pdf|xlsx?|pptx?|txt)(#|$)/i.test(text)) return `https://${text}`;
  return text;
}

// Word allows letters, digits and underscores in a bookmark name, starting with a letter.
export const bookmarkName = (text: string) => text.trim().replace(/[^\p{L}\p{N}_]+/gu, "_").replace(/^(?=[^\p{L}])/u, "b_").slice(0, 40);

// A named place in the text that a link can jump to, Word's bookmark. Not shown on the page.
export const Bookmark = Mark.create({
  name: "bookmark",
  inclusive: false,
  excludes: "",

  addAttributes() {
    return { name: { default: "", parseHTML: (el) => el.dataset.bookmark ?? "", renderHTML: (attrs) => ({ "data-bookmark": attrs.name }) } };
  },
  parseHTML: () => [{ tag: "span[data-bookmark]" }],
  renderHTML: ({ HTMLAttributes }) => ["span", mergeAttributes(HTMLAttributes, { class: "bookmark" }), 0],

  addCommands() {
    return {
      setBookmark:
        (name) =>
        ({ state, commands }) =>
          !state.selection.empty && !!name && commands.setMark(this.name, { name }),
      removeBookmark:
        (name) =>
        ({ state, tr, dispatch }) => {
          state.doc.descendants((node, pos) => {
            const mark = node.marks.find((item) => item.type === this.type && item.attrs.name === name);
            if (mark) tr.removeMark(pos, pos + node.nodeSize, mark);
          });
          if (dispatch) dispatch(tr);
          return true;
        },
    };
  },
});

// Every bookmark with where it starts, in document order.
export function listBookmarks(editor: Editor): { name: string; pos: number }[] {
  const found = new Map<string, number>();
  editor.state.doc.descendants((node, pos) => {
    for (const mark of node.marks) if (mark.type.name === "bookmark" && !found.has(mark.attrs.name)) found.set(mark.attrs.name, pos);
  });
  return [...found].map(([name, pos]) => ({ name, pos }));
}

// Goes where the link points: to the bookmark for "#name", else to a new tab.
// False when there is nowhere to go.
export function followLink(editor: Editor, href: string): boolean {
  const name = bookmarkOf(href);
  if (name !== null) {
    const target = listBookmarks(editor).find((bookmark) => bookmark.name === name);
    if (!target) return false;
    return editor.chain().focus().setTextSelection(target.pos).scrollIntoView().run();
  }
  if (!OPENABLE.test(href)) return false;
  window.open(href, "_blank", "noopener,noreferrer");
  return true;
}

// Links the way Word has them: a click puts the cursor in the text, Ctrl+click follows the
// link, Ctrl+K edits it, and text typed right after a link is plain again.
export const WordLink = Link.extend({
  inclusive: false,

  renderHTML({ HTMLAttributes, mark }) {
    const place = bookmarkOf(mark.attrs.href ?? "");
    const title = `${place === null ? mark.attrs.href : `Place in this document: ${place}`}\n${FOLLOW_KEY}+click to follow`;
    return ["a", mergeAttributes(this.options.HTMLAttributes, HTMLAttributes, { title }), 0];
  },

  addKeyboardShortcuts() {
    return { "Mod-k": () => this.editor.view.dom.dispatchEvent(new CustomEvent(EDIT_LINK_EVENT)) };
  },

  addProseMirrorPlugins() {
    const { editor } = this;
    return [
      ...(this.parent?.() ?? []),
      new Plugin({
        key: new PluginKey("followLink"),
        props: {
          handleClick(_view, _pos, event) {
            if (!(event.metaKey || event.ctrlKey)) return false;
            const href = (event.target as Element).closest?.("a")?.getAttribute("href");
            return !!href && followLink(editor, href);
          },
        },
      }),
    ];
  },
});
