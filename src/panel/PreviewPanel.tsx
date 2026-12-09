import type { Editor } from "@tiptap/core";
import { useEffect, useRef, useState } from "react";
import { exportDocx } from "../docx/exportDocx";
import type { PageSetup } from "../editor/pageSetup";

// Shows the .docx file that "Save" would write, drawn by docx-preview.
// Useful to check what Word will get before saving.
export function PreviewPanel({ editor, pageSetup }: { editor: Editor; pageSetup: PageSetup }) {
  const container = useRef<HTMLDivElement>(null);
  const [status, setStatus] = useState("Rendering…");

  useEffect(() => {
    let cancelled = false;
    const render = async () => {
      try {
        const [{ renderAsync }, blob] = await Promise.all([import("docx-preview"), exportDocx(editor.getJSON(), pageSetup)]);
        if (cancelled || !container.current) return;
        await renderAsync(blob, container.current, undefined, { inWrapper: true, ignoreLastRenderedPageBreak: true });
        setStatus("");
      } catch (error) {
        setStatus(`Preview failed: ${error instanceof Error ? error.message : String(error)}`);
      }
    };
    // Re-render a moment after the last edit, not on every key press.
    let timer = setTimeout(render, 0);
    const onUpdate = () => {
      clearTimeout(timer);
      timer = setTimeout(render, 600);
    };
    editor.on("update", onUpdate);
    return () => {
      cancelled = true;
      clearTimeout(timer);
      editor.off("update", onUpdate);
    };
  }, [editor, pageSetup]);

  return (
    <>
      {status && <p className="empty">{status}</p>}
      <div className="preview" ref={container} />
    </>
  );
}
