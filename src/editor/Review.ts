import { type Editor, Extension, Mark, mergeAttributes } from "@tiptap/core";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    review: {
      // Both work on the changes in the selection, or on all of them when it holds none.
      acceptChanges: () => ReturnType;
      rejectChanges: () => ReturnType;
      addComment: (author: string) => ReturnType;
      updateComment: (id: string, text: string) => ReturnType;
      removeComment: (id: string) => ReturnType;
    };
  }
}

const who = {
  author: { default: "", parseHTML: (el: HTMLElement) => el.dataset.author ?? "", renderHTML: (attrs: { author: string }) => ({ "data-author": attrs.author }) },
  date: { default: "", parseHTML: (el: HTMLElement) => el.dataset.date ?? "", renderHTML: (attrs: { date: string }) => ({ "data-date": attrs.date }) },
};
const byline = (attrs: { author?: string; date?: string }) =>
  [attrs.author, attrs.date && new Date(attrs.date).toLocaleDateString()].filter(Boolean).join(", ");

// Word's tracked changes: text someone added, and text someone removed that is still shown
// struck through until the change is accepted.
const change = (name: "insertion" | "deletion", tag: "ins" | "del", verb: string) =>
  Mark.create({
    name,
    inclusive: false,
    addAttributes: () => who,
    parseHTML: () => [{ tag }],
    renderHTML: ({ HTMLAttributes, mark }) => [tag, mergeAttributes(HTMLAttributes, { title: `${verb} ${byline(mark.attrs)}`.trim() }), 0],
  });

export const Insertion = change("insertion", "ins", "Added by");
export const Deletion = change("deletion", "del", "Removed by");

// A Word comment. The text of the comment lives on the mark, like a note's text lives on
// its number (Note.ts). Two comments may cover the same words.
export const Comment = Mark.create({
  name: "comment",
  inclusive: false,
  excludes: "",

  addAttributes() {
    return {
      id: { default: "", parseHTML: (el) => el.dataset.comment ?? "", renderHTML: (attrs) => ({ "data-comment": attrs.id }) },
      ...who,
      text: { default: "", parseHTML: (el) => el.dataset.text ?? "", renderHTML: (attrs) => ({ "data-text": attrs.text, title: attrs.text }) },
    };
  },
  parseHTML: () => [{ tag: "span[data-comment]" }],
  renderHTML: ({ HTMLAttributes }) => ["span", mergeAttributes(HTMLAttributes, { class: "comment" }), 0],
});

export interface CommentInfo {
  id: string;
  author: string;
  date: string;
  text: string;
  // The words the comment is about, and where they start.
  quote: string;
  pos: number;
}

export function listComments(editor: Editor): CommentInfo[] {
  const comments = new Map<string, CommentInfo>();
  editor.state.doc.descendants((node, pos) => {
    for (const mark of node.marks) {
      if (mark.type.name !== "comment") continue;
      const known = comments.get(mark.attrs.id);
      if (known) known.quote += node.text ?? "";
      else comments.set(mark.attrs.id, { ...(mark.attrs as Omit<CommentInfo, "quote" | "pos">), quote: node.text ?? "", pos });
    }
  });
  return [...comments.values()];
}

export function countChanges(editor: Editor): number {
  let count = 0;
  let previous = "";
  // One change per run of text by the same person, like Word counts them.
  editor.state.doc.descendants((node) => {
    if (!node.isInline) return;
    const mark = node.marks.find(isChange);
    const key = mark ? `${mark.type.name}|${mark.attrs.author}|${mark.attrs.date}` : "";
    if (key && key !== previous) count++;
    previous = key;
  });
  return count;
}

const isChange = (mark: { type: { name: string } }) => mark.type.name === "insertion" || mark.type.name === "deletion";

// Where Accept and Reject work: the selection when it holds a change, else the whole document.
export function changeScope(state: Editor["state"]): { from: number; to: number; selected: boolean } {
  const { from, to, empty } = state.selection;
  let selected = false;
  if (!empty) state.doc.nodesBetween(from, to, (node) => !(selected ||= node.marks.some(isChange)));
  return selected ? { from, to, selected } : { from: 0, to: state.doc.content.size, selected };
}

export const Review = Extension.create({
  name: "review",

  addExtensions: () => [Insertion, Deletion, Comment],

  addCommands() {
    // Accepting keeps the insertions and drops the deleted text, rejecting is the opposite.
    const resolve =
      (keep: "insertion" | "deletion") =>
      () =>
      ({ state, tr, dispatch }: { state: Editor["state"]; tr: Editor["state"]["tr"]; dispatch?: unknown }) => {
        const { from: start, to: end } = changeScope(state);
        const drop: [number, number][] = [];
        state.doc.nodesBetween(start, end, (node, pos) => {
          if (!node.isInline) return;
          const mark = node.marks.find(isChange);
          if (!mark) return;
          const range: [number, number] = [Math.max(pos, start), Math.min(pos + node.nodeSize, end)];
          if (mark.type.name === keep) tr.removeMark(range[0], range[1], mark.type);
          else drop.push(range);
        });
        // Back to front, so the positions before a cut stay right.
        for (const [a, b] of drop.reverse()) tr.delete(tr.mapping.map(a, -1), tr.mapping.map(b, 1));
        if (!tr.docChanged) return false;
        if (dispatch) (dispatch as (transaction: typeof tr) => void)(tr);
        return true;
      };

    const eachComment = (state: Editor["state"], id: string, visit: (from: number, to: number, attrs: Record<string, unknown>) => void) =>
      state.doc.descendants((node, pos) => {
        const mark = node.marks.find((item) => item.type.name === "comment" && item.attrs.id === id);
        if (mark) visit(pos, pos + node.nodeSize, mark.attrs);
      });

    return {
      acceptChanges: resolve("insertion"),
      rejectChanges: resolve("deletion"),
      addComment:
        (author) =>
        ({ state, commands }) => {
          if (state.selection.empty) return false;
          let highest = 0;
          state.doc.descendants((node) => {
            for (const mark of node.marks) if (mark.type.name === "comment") highest = Math.max(highest, Number(mark.attrs.id) + 1 || 0);
          });
          return commands.setMark("comment", { id: String(highest), author, date: new Date().toISOString(), text: "" });
        },
      updateComment:
        (id, text) =>
        ({ state, tr, dispatch }) => {
          const type = state.schema.marks.comment!;
          eachComment(state, id, (from, to, attrs) => {
            // Take off this comment only: another one may cover the same words.
            tr.removeMark(from, to, type.create(attrs)).addMark(from, to, type.create({ ...attrs, text }));
          });
          if (dispatch) dispatch(tr);
          return true;
        },
      removeComment:
        (id) =>
        ({ state, tr, dispatch }) => {
          const type = state.schema.marks.comment!;
          eachComment(state, id, (from, to, attrs) => tr.removeMark(from, to, type.create(attrs)));
          if (dispatch) dispatch(tr);
          return true;
        },
    };
  },
});
