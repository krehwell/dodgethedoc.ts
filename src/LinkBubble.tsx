import type { Editor } from "@tiptap/core";
import { useEditorState } from "@tiptap/react";
import { ArrowUpRight, Bookmark, Link2, Pencil, Unlink } from "lucide-react";
import { useEffect, useLayoutEffect, useState } from "react";
import { EDIT_LINK_EVENT, FOLLOW_KEY, bookmarkOf, followLink, linkAddress, listBookmarks } from "./editor/Links";

// A small card under the link the cursor is in: where it goes, follow it, change it, remove it.
// Ctrl+K opens it with the address field, also to turn the selected text into a link.
// Rendered inside the zoomed page area, so positions are in page pixels.
export function LinkBubble({ editor, zoom }: { editor: Editor; zoom: number }) {
  const state = useEditorState({
    editor,
    selector: ({ editor, transactionNumber }) => ({
      href: editor.isActive("link") ? ((editor.getAttributes("link").href as string | undefined) ?? "") : null,
      from: editor.state.selection.from,
      empty: editor.state.selection.empty,
      focused: editor.isFocused,
      transactionNumber,
    }),
    equalityFn: (a, b) => JSON.stringify(a) === JSON.stringify(b),
  });
  // The address being typed, null while only looking at the link.
  const [draft, setDraft] = useState<string | null>(null);
  const [spot, setSpot] = useState<{ left: number; top: number } | null>(null);
  const shown = draft !== null || (state.href !== null && state.empty && state.focused);

  useEffect(() => {
    const page = editor.view.dom;
    const edit = () => setDraft(editor.isActive("link") ? (editor.getAttributes("link").href ?? "") : "");
    page.addEventListener(EDIT_LINK_EVENT, edit);
    return () => page.removeEventListener(EDIT_LINK_EVENT, edit);
  }, [editor]);

  useLayoutEffect(() => {
    const area = editor.view.dom.parentElement?.parentElement; // .pages
    if (!shown || !area) return setSpot(null);
    const origin = area.getBoundingClientRect();
    const line = editor.view.coordsAtPos(state.from);
    setSpot({ left: (line.left - origin.left) / zoom, top: (line.bottom - origin.top) / zoom + 6 });
  }, [editor, shown, state.from, state.transactionNumber, zoom]);

  if (!shown || !spot) return null;

  const apply = () => {
    const href = linkAddress(draft ?? "");
    setDraft(null);
    const chain = editor.chain().focus().extendMarkRange("link");
    if (!href) return chain.unsetLink().run();
    // Nothing selected and no link here: the address itself becomes the linked text.
    if (state.empty && state.href === null) return chain.insertContent({ type: "text", text: (draft ?? "").trim(), marks: [{ type: "link", attrs: { href } }] }).run();
    return chain.setLink({ href }).run();
  };
  const keep = (event: React.MouseEvent) => event.preventDefault(); // the cursor stays in the text
  const place = state.href === null ? null : bookmarkOf(state.href);

  return (
    <div className="link-bubble" style={{ left: spot.left, top: spot.top }} role="dialog" aria-label="Link">
      {draft !== null ? (
        <form onSubmit={(event) => (event.preventDefault(), apply())}>
          <input
            autoFocus
            type="text"
            aria-label="Link address"
            placeholder="https://example.com or #bookmark"
            list="link-places"
            value={draft}
            onChange={(event) => setDraft(event.target.value)}
            onKeyDown={(event) => event.key === "Escape" && (setDraft(null), editor.commands.focus())}
            onBlur={(event) => !event.currentTarget.form?.contains(event.relatedTarget) && setDraft(null)}
          />
          <datalist id="link-places">
            {listBookmarks(editor).map((bookmark) => <option key={bookmark.name} value={`#${bookmark.name}`}>Place in this document</option>)}
          </datalist>
          <button type="submit">Apply</button>
        </form>
      ) : (
        <>
          <button type="button" className="link-bubble-target" title={`Follow link (${FOLLOW_KEY}+click on the text does the same)`} onMouseDown={keep} onClick={() => followLink(editor, state.href ?? "")}>
            {place === null ? <Link2 size={14} /> : <Bookmark size={14} />}
            <span>{place ?? state.href}</span>
            <ArrowUpRight size={13} />
          </button>
          <button type="button" aria-label="Edit link" title={`Edit link (${FOLLOW_KEY}+K)`} onMouseDown={keep} onClick={() => setDraft(state.href ?? "")}><Pencil size={14} /></button>
          <button type="button" aria-label="Remove link" title="Remove link" onMouseDown={keep} onClick={() => editor.chain().focus().extendMarkRange("link").unsetLink().run()}><Unlink size={14} /></button>
        </>
      )}
    </div>
  );
}
