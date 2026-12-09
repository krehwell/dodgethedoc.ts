import { Node, mergeAttributes } from "@tiptap/core";
import type { Editor } from "@tiptap/core";

export type NoteKind = "footnote" | "endnote";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    note: {
      insertNote: (kind: NoteKind) => ReturnType;
      updateNote: (pos: number, text: string) => ReturnType;
    };
  }
}

export interface NoteInfo {
  kind: NoteKind;
  text: string;
  pos: number;
  // 1-based, counted per kind.
  number: number;
}

// A footnote or endnote reference. It shows as a small raised number (CSS counters number
// them). The note text is an attribute, edited in the list at the end of the document
// (NotesList.tsx).
export const Note = Node.create({
  name: "note",
  group: "inline",
  inline: true,
  atom: true,

  addAttributes() {
    return {
      kind: { default: "footnote", parseHTML: (el) => el.dataset.note, renderHTML: (attrs) => ({ "data-note": attrs.kind }) },
      text: { default: "", parseHTML: (el) => el.dataset.text ?? "", renderHTML: (attrs) => ({ "data-text": attrs.text, title: attrs.text }) },
    };
  },

  parseHTML() {
    // Above the default priority, or the superscript mark claims every <sup>.
    return [{ tag: "sup[data-note]", priority: 60 }];
  },

  renderHTML({ HTMLAttributes }) {
    return ["sup", mergeAttributes(HTMLAttributes, { class: "note" })];
  },

  addCommands() {
    return {
      insertNote:
        (kind) =>
        ({ commands }) =>
          commands.insertContent({ type: this.name, attrs: { kind, text: "" } }),
      updateNote:
        (pos, text) =>
        ({ tr, dispatch }) => {
          if (tr.doc.nodeAt(pos)?.type !== this.type) return false;
          if (dispatch) tr.setNodeAttribute(pos, "text", text);
          return true;
        },
    };
  },
});

export function listNotes(editor: Editor): NoteInfo[] {
  const notes: NoteInfo[] = [];
  const counts: Record<NoteKind, number> = { footnote: 0, endnote: 0 };
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name !== "note") return;
    const kind = node.attrs.kind as NoteKind;
    notes.push({ kind, text: node.attrs.text, pos, number: ++counts[kind] });
  });
  return notes;
}
