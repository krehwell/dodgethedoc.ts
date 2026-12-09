import { type Editor, Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import { useEditorState } from "@tiptap/react";
import { X } from "lucide-react";
import { createRoot } from "react-dom/client";
import { type NoteInfo, listNotes } from "./Note";

// The footnotes and endnotes, listed after the last line of the document and edited right
// there. The list is drawn by the editor (a widget), it is not part of the document: the
// text of a note lives on its number in the text (see Note.ts).
// shortcut: all notes are at the end of the document, not at the bottom of the page of
// their number. The pagination library cannot reserve space per page. The .docx file has
// real footnotes, Word puts them at the page bottom.
export const NotesList = Extension.create({
  name: "notesList",

  addProseMirrorPlugins() {
    const { editor } = this;
    const hasNotes = (doc: Editor["state"]["doc"]) => {
      let found = false;
      doc.descendants((node) => !(found ||= node.type.name === "note"));
      return found;
    };

    return [
      new Plugin<boolean>({
        key: new PluginKey("notesList"),
        state: {
          init: (_, state) => hasNotes(state.doc),
          apply: (tr, shown) => (tr.docChanged ? hasNotes(tr.doc) : shown),
        },
        props: {
          decorations(state) {
            if (!this.getState(state)) return null;
            const widget = Decoration.widget(
              state.doc.content.size,
              () => {
                const element = document.createElement("div");
                element.className = "notes-list";
                element.contentEditable = "false";
                const root = createRoot(element);
                // Not now: the editor may be drawing inside a React render.
                queueMicrotask(() => root.render(<Notes editor={editor} />));
                // The editor may drop the element while React is rendering.
                (element as HTMLElement & { unmount?: () => void }).unmount = () => setTimeout(() => root.unmount());
                return element;
              },
              {
                side: 1,
                key: "notes-list", // same key: the element is kept while the document changes
                stopEvent: () => true, // typing in a note is not typing in the document
                ignoreSelection: true,
                destroy: (element) => (element as HTMLElement & { unmount?: () => void }).unmount?.(),
              },
            );
            return DecorationSet.create(state.doc, [widget]);
          },
          // A click on a note number goes to its text.
          handleClickOn(_view, _pos, node, nodePos) {
            if (node.type.name !== "note") return false;
            focusNote(editor, nodePos);
            return true;
          },
        },
      }),
    ];
  },
});

// Puts the cursor in the text field of the note whose number sits at this position.
export function focusNote(editor: Editor, pos: number) {
  // The list is drawn a moment after the document changed.
  setTimeout(() => editor.view.dom.querySelector<HTMLTextAreaElement>(`.notes-list textarea[data-pos="${pos}"]`)?.focus(), 50);
}

const ROMAN = ["", "i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x"];
const roman = (number: number) => "x".repeat(Math.floor(number / 10)) + ROMAN[number % 10];

const fitHeight = (field: HTMLTextAreaElement | null) => {
  if (!field) return;
  field.style.height = "0";
  field.style.height = `${field.scrollHeight}px`;
};

function Notes({ editor }: { editor: Editor }) {
  const notes = useEditorState({
    editor,
    selector: ({ editor }) => listNotes(editor),
    equalityFn: (a, b) => JSON.stringify(a) === JSON.stringify(b),
  });

  const section = (title: string, items: NoteInfo[]) =>
    items.length > 0 && (
      <section aria-label={title}>
        <h6>{title}</h6>
        {items.map((note) => {
          const label = `${title.slice(0, -1)} ${note.number}`;
          return (
            <div className="notes-item" key={note.number}>
              <button
                type="button"
                className="notes-number"
                title="Show where this note is in the text"
                onClick={() => editor.chain().focus().setNodeSelection(note.pos).scrollIntoView().run()}
              >
                {note.kind === "endnote" ? roman(note.number) : note.number}
              </button>
              <textarea
                ref={(field) => fitHeight(field)} // every render: the text may have changed
                rows={1}
                data-pos={note.pos}
                aria-label={label}
                placeholder="Type the note here"
                value={note.text}
                onChange={(event) => editor.commands.updateNote(note.pos, event.target.value)}
              />
              <button
                type="button"
                className="notes-delete"
                aria-label={`Delete ${label.toLowerCase()}`}
                title="Delete this note"
                onClick={() => editor.chain().deleteRange({ from: note.pos, to: note.pos + 1 }).run()}
              >
                <X size={14} />
              </button>
            </div>
          );
        })}
      </section>
    );

  return (
    <>
      {section("Footnotes", notes.filter((note) => note.kind === "footnote"))}
      {section("Endnotes", notes.filter((note) => note.kind === "endnote"))}
    </>
  );
}
