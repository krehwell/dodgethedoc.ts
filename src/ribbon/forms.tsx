import type { Editor } from "@tiptap/core";
import { useState } from "react";
import { bookmarkName, followLink, linkAddress, listBookmarks } from "../editor/Links";
import { readAsDataUrl } from "../files/fileStore";

export function LinkForm({ editor, current, close }: { editor: Editor; current: string | null; close: () => void }) {
  const [href, setHref] = useState(current ?? "");
  const apply = () => {
    const chain = editor.chain().focus().extendMarkRange("link");
    if (href.trim()) chain.setLink({ href: linkAddress(href) }).run();
    else chain.unsetLink().run();
    close();
  };
  return (
    <form className="tb-form" onSubmit={(event) => (event.preventDefault(), apply())}>
      <input autoFocus type="text" placeholder="https://example.com" value={href} onChange={(event) => setHref(event.target.value)} />
      <div className="tb-form-actions">
        {current !== null && (
          <button type="button" onClick={() => (editor.chain().focus().extendMarkRange("link").unsetLink().run(), close())}>Remove</button>
        )}
        <button type="submit" className="primary">Apply</button>
      </div>
    </form>
  );
}

// Names the selected text as a place links can jump to, and lists the places there are.
export function BookmarkForm({ editor, close }: { editor: Editor; close: () => void }) {
  const [name, setName] = useState("");
  const bookmarks = listBookmarks(editor);
  const selected = !editor.state.selection.empty;
  return (
    <form className="tb-form" onSubmit={(event) => (event.preventDefault(), editor.chain().focus().setBookmark(bookmarkName(name)).run(), close())}>
      <input autoFocus type="text" placeholder={selected ? "Name of this place" : "Select some text first"} disabled={!selected} value={name} onChange={(event) => setName(event.target.value)} />
      <div className="tb-form-actions">
        <button type="submit" className="primary" disabled={!selected || !bookmarkName(name)}>Add bookmark</button>
      </div>
      {bookmarks.map((bookmark) => (
        <div className="tb-form-row" key={bookmark.name}>
          <button type="button" title="Go to this place" onClick={() => (followLink(editor, `#${bookmark.name}`), close())}>{bookmark.name}</button>
          <button type="button" aria-label={`Remove bookmark ${bookmark.name}`} title="Remove bookmark" onClick={() => editor.commands.removeBookmark(bookmark.name)}>×</button>
        </div>
      ))}
    </form>
  );
}

// Asks for an image file and inserts it at the cursor.
export function insertImage(editor: Editor) {
  const input = document.createElement("input");
  input.type = "file";
  input.accept = "image/*";
  input.onchange = async () => {
    const file = input.files?.[0];
    if (!file) return;
    const src = await readAsDataUrl(file);
    const picture = new Image();
    picture.src = src;
    await picture.decode();
    // Start at the natural size, but never wider than the text area of the page.
    const style = getComputedStyle(editor.view.dom);
    const room = editor.view.dom.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
    const scale = Math.min(1, room / picture.naturalWidth);
    editor
      .chain()
      .focus()
      .setImage({ src, width: Math.round(picture.naturalWidth * scale), height: Math.round(picture.naturalHeight * scale) })
      .run();
  };
  input.click();
}
