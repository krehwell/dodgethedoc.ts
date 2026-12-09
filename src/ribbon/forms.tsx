import type { Editor } from "@tiptap/core";
import { useState } from "react";
import { readAsDataUrl } from "../files/fileStore";

export function LinkForm({ editor, current, close }: { editor: Editor; current: string | null; close: () => void }) {
  const [href, setHref] = useState(current ?? "");
  const apply = () => {
    const chain = editor.chain().focus().extendMarkRange("link");
    if (href.trim()) chain.setLink({ href: href.trim() }).run();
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
