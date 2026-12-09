import type { Editor, JSONContent } from "@tiptap/core";
import { EditorContent, useEditor, useEditorState } from "@tiptap/react";
import { Baseline, Bold, Italic, Underline } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { EDGE_EXTENSIONS, slotContent, slotDocument } from "../editor/edgeExtensions";
import { EDGE_SLOTS, type Edge } from "../editor/pageSetup";
import { MenuItem, Swatches, ToolbarButton, ToolbarMenu, ToolbarSelect } from "../ribbon/controls";
import { DEFAULT_FONT_SIZE, FONT_FAMILIES, FONT_SIZES, TEXT_COLORS } from "../ribbon/options";

interface Props {
  header: Edge;
  footer: Edge;
  onChange: (patch: { header: Edge } | { footer: Edge }) => void;
}

// Header and footer: three boxes each, placed like on the page (left, center, right).
// The formatting bar works on the box that was clicked last.
export function EdgeEditor({ header, footer, onChange }: Props) {
  const [active, setActive] = useState<Editor | null>(null);

  const row = (title: string, edge: Edge, change: (edge: Edge) => void) => (
    <>
      <div className="edge-title">{title}</div>
      <div className="edge-row">
        {EDGE_SLOTS.map((slot) => (
          <Slot
            key={slot}
            label={`${title} ${slot}`}
            value={edge[slot]}
            active={active}
            onActive={setActive}
            onChange={(content) => change({ ...edge, [slot]: content })}
          />
        ))}
      </div>
    </>
  );

  return (
    <>
      <FormatBar editor={active} />
      {row("Header", header, (edge) => onChange({ header: edge }))}
      {row("Footer", footer, (edge) => onChange({ footer: edge }))}
      <p className="edge-hint">Left, center and right of the page. Click a box, then type or use the buttons above.</p>
    </>
  );
}

interface SlotProps {
  label: string;
  value: JSONContent[];
  active: Editor | null;
  onActive: (editor: Editor) => void;
  onChange: (content: JSONContent[]) => void;
}

function Slot({ label, value, active, onActive, onChange }: SlotProps) {
  // The editor keeps the callbacks of its first render, so they go through a ref.
  const latest = useRef({ onActive, onChange });
  latest.current = { onActive, onChange };

  const editor = useEditor({
    extensions: EDGE_EXTENSIONS,
    content: slotDocument(value),
    editorProps: { attributes: { "aria-label": label, class: "edge-slot" } },
    onFocus: ({ editor }) => latest.current.onActive(editor),
    onUpdate: ({ editor }) => latest.current.onChange(slotContent(editor.getJSON())),
  });

  // A file was opened or a new document started: show its header.
  useEffect(() => {
    if (JSON.stringify(slotContent(editor.getJSON())) !== JSON.stringify(value)) {
      editor.commands.setContent(slotDocument(value), { emitUpdate: false });
    }
  }, [editor, value]);

  return <EditorContent editor={editor} className={active === editor ? "edge-box edge-box--active" : "edge-box"} />;
}

function FormatBar({ editor }: { editor: Editor | null }) {
  const state = useEditorState({
    editor,
    selector: ({ editor }) => {
      const style = editor?.getAttributes("textStyle") ?? {};
      return {
        bold: !!editor?.isActive("bold"),
        italic: !!editor?.isActive("italic"),
        underline: !!editor?.isActive("underline"),
        font: (style.fontFamily as string) ?? "",
        size: String(parseFloat(style.fontSize) || DEFAULT_FONT_SIZE),
      };
    },
  });
  const chain = () => editor!.chain().focus();
  const off = !editor;

  return (
    <div className="edge-bar" role="toolbar" aria-label="Header and footer formatting">
      <ToolbarButton label="Bold" active={state?.bold} disabled={off} onClick={() => chain().toggleBold().run()}><Bold size={16} /></ToolbarButton>
      <ToolbarButton label="Italic" active={state?.italic} disabled={off} onClick={() => chain().toggleItalic().run()}><Italic size={16} /></ToolbarButton>
      <ToolbarButton label="Underline" active={state?.underline} disabled={off} onClick={() => chain().toggleUnderline().run()}><Underline size={16} /></ToolbarButton>
      <ToolbarMenu label="Text color" icon={<Baseline size={16} />} disabled={off}>
        {(close) => (
          <>
            <Swatches colors={TEXT_COLORS} onPick={(color) => (close(), chain().setColor(color).run())} />
            <MenuItem onClick={() => (close(), chain().unsetColor().run())}>Default color</MenuItem>
          </>
        )}
      </ToolbarMenu>
      <ToolbarSelect
        label="Font family"
        value={state?.font ?? ""}
        options={FONT_FAMILIES}
        onChange={(font) => editor && (font ? chain().setFontFamily(font).run() : chain().unsetFontFamily().run())}
        width={92}
      />
      <ToolbarSelect
        label="Font size"
        value={state?.size ?? String(DEFAULT_FONT_SIZE)}
        options={FONT_SIZES.map((size) => ({ value: String(size), label: String(size) }))}
        onChange={(size) => editor && chain().setFontSize(`${size}pt`).run()}
        width={52}
      />
      <span className="field-actions">
        <button type="button" disabled={off} onClick={() => chain().insertContent("{page}").run()}>Page number</button>
        <button type="button" disabled={off} onClick={() => chain().insertContent("{total}").run()}>Page count</button>
      </span>
    </div>
  );
}
