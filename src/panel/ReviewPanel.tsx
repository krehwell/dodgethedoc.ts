import type { Editor } from "@tiptap/core";
import { useEditorState } from "@tiptap/react";
import { Check, MessageSquarePlus, Trash2, Undo2 } from "lucide-react";
import { useState } from "react";
import { changeScope, countChanges, listComments } from "../editor/Review";
import { Section } from "./SelectionPanel";

const AUTHOR_KEY = "dodgethedoc.author";
export const commentAuthor = () => localStorage.getItem(AUTHOR_KEY) || "Me";

const day = (date: string) => (Number.isNaN(Date.parse(date)) ? "" : new Date(date).toLocaleDateString(undefined, { day: "numeric", month: "short", year: "numeric" }));

// Word's review tools: the tracked changes someone left in the file, and the comments.
export function ReviewPanel({ editor }: { editor: Editor }) {
  const [author, setAuthor] = useState(commentAuthor);
  const state = useEditorState({
    editor,
    selector: ({ editor }) => ({ comments: listComments(editor), changes: countChanges(editor), selected: !editor.state.selection.empty, scoped: changeScope(editor.state).selected }),
    equalityFn: (a, b) => JSON.stringify(a) === JSON.stringify(b),
  });
  const scope = state.scoped ? "selected" : "all";

  return (
    <>
      <Section title="Tracked changes">
        {state.changes === 0 ? (
          <p className="empty">No tracked changes in this document.</p>
        ) : (
          <>
            <p className="review-count">
              <strong>{state.changes}</strong> {state.changes === 1 ? "change" : "changes"}. Added text is underlined, removed text is struck through.
            </p>
            <div className="field-actions">
              <button type="button" onClick={() => editor.chain().focus().acceptChanges().run()}><Check size={14} /> Accept {scope}</button>
              <button type="button" onClick={() => editor.chain().focus().rejectChanges().run()}><Undo2 size={14} /> Reject {scope}</button>
            </div>
          </>
        )}
      </Section>

      <Section title="Comments">
        <label className="field">
          <span>Your name on new comments</span>
          <input
            type="text"
            value={author}
            onChange={(event) => {
              setAuthor(event.target.value);
              localStorage.setItem(AUTHOR_KEY, event.target.value);
            }}
          />
        </label>
        <div className="field-actions">
          <button type="button" disabled={!state.selected} title={state.selected ? "" : "Select the text to comment on first"} onClick={() => editor.chain().focus().addComment(commentAuthor()).run()}>
            <MessageSquarePlus size={14} /> Comment on the selection
          </button>
        </div>
        {state.comments.map((comment) => (
          <article className="comment-card" key={comment.id}>
            <header>
              <strong>{comment.author || "Unknown"}</strong>
              <time>{day(comment.date)}</time>
              <button type="button" aria-label="Delete comment" title="Delete comment" onClick={() => editor.commands.removeComment(comment.id)}><Trash2 size={13} /></button>
            </header>
            <button
              type="button"
              className="comment-quote"
              title="Show where this comment is in the text"
              onClick={() => editor.chain().focus().setTextSelection({ from: comment.pos, to: comment.pos + comment.quote.length }).scrollIntoView().run()}
            >
              {comment.quote}
            </button>
            <textarea
              rows={2}
              aria-label={`Comment by ${comment.author || "unknown"}`}
              placeholder="Write the comment"
              value={comment.text}
              onChange={(event) => editor.commands.updateComment(comment.id, event.target.value)}
            />
          </article>
        ))}
      </Section>
    </>
  );
}
