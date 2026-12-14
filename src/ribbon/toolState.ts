import type { Editor } from "@tiptap/core";
import { useEditorState } from "@tiptap/react";
import type { ImageSide, ImageWrap } from "../editor/ImageBox";
import { changeScope } from "../editor/Review";
import { tableAbilities } from "../editor/tableCommands";
import { DEFAULT_FONT_SIZE } from "./options";

export type Align = "left" | "center" | "right" | "justify";
export const ALIGNS: Align[] = ["left", "center", "right", "justify"];

// Everything the ribbon and the properties panel show about the current selection.
function readState(editor: Editor) {
  const textStyle = editor.getAttributes("textStyle");
  const block = editor.isActive("heading") ? editor.getAttributes("heading") : editor.getAttributes("paragraph");
  const level = editor.getAttributes("heading").level as number | undefined;
  const image = editor.isActive("image") ? editor.getAttributes("image") : null;
  // Names of the nodes around the cursor, outermost first.
  const { $from } = editor.state.selection;
  const path: string[] = [];
  for (let depth = 1; depth <= $from.depth; depth++) path.push($from.node(depth).type.name);
  if (image) path.push("image");

  return {
    canUndo: editor.can().undo(),
    canRedo: editor.can().redo(),
    emptySelection: editor.state.selection.empty,
    path: path.join(" "),
    textStyle: editor.isActive("codeBlock")
      ? "codeBlock"
      : editor.isActive("heading") && level && level <= 4
        ? `h${level}`
        : editor.isActive("blockquote")
          ? "blockquote"
          : "paragraph",
    fontFamily: ((textStyle.fontFamily as string | undefined) ?? "").split(",")[0]!.replace(/["']/g, "").trim(),
    fontSize: parseFloat(textStyle.fontSize ?? "") || DEFAULT_FONT_SIZE,
    color: (textStyle.color as string | undefined) ?? "",
    bold: editor.isActive("bold"),
    italic: editor.isActive("italic"),
    underline: editor.isActive("underline"),
    strike: editor.isActive("strike"),
    code: editor.isActive("code"),
    highlight: !!textStyle.backgroundColor,
    superscript: editor.isActive("superscript"),
    subscript: editor.isActive("subscript"),
    link: editor.isActive("link") ? ((editor.getAttributes("link").href as string) ?? "") : null,
    inTable: editor.isActive("table"),
    tableBorderless: !!editor.getAttributes("table").borderless,
    // What the table tools can do at the cursor, null outside a table.
    table: tableAbilities(editor.state),
    canMerge: editor.can().mergeCells(),
    canSplit: editor.can().splitCell(),
    imageWrap: (image?.wrap ?? "inline") as ImageWrap,
    imageSide: (image?.side ?? "left") as ImageSide,
    imageWidth: image ? Number(image.width) || 0 : null,
    imageHeight: image ? Number(image.height) || 0 : null,
    bulletList: editor.isActive("bulletList"),
    orderedList: editor.isActive("orderedList"),
    // In a list the item moves a level, elsewhere the paragraph moves a tab width.
    canIndent: editor.isActive("listItem") ? editor.can().sinkListItem("listItem") : !editor.isActive("codeBlock"),
    canOutdent: editor.isActive("listItem") ? editor.can().liftListItem("listItem") : !!block.indentLeft,
    changesSelected: changeScope(editor.state).selected,
    hasChanges: ["insertion", "deletion"].some((mark) => editor.state.doc.rangeHasMark(0, editor.state.doc.content.size, editor.schema.marks[mark]!)),
    listType: (editor.getAttributes("orderedList").type as string | null | undefined) ?? null,
    lineHeight: (block.lineHeight as string | null | undefined) ?? null,
    align: ((block.textAlign as string | null | undefined) ?? "left") as Align,
  };
}

export type ToolState = ReturnType<typeof readState>;

export const useToolState = (editor: Editor) =>
  useEditorState({
    editor,
    selector: ({ editor }) => readState(editor),
    equalityFn: (a, b) => JSON.stringify(a) === JSON.stringify(b),
  });

// The actions several places share (ribbon, properties panel).
export function setTextStyle(editor: Editor, value: string) {
  const chain = editor.chain().focus().clearNodes();
  if (value === "paragraph") chain.setParagraph().run();
  else if (value === "blockquote") chain.setBlockquote().run();
  else if (value === "codeBlock") chain.setCodeBlock().run();
  else chain.setHeading({ level: Number(value[1]) as 1 | 2 | 3 | 4 }).run();
}

export const indent = (editor: Editor, steps: 1 | -1) => {
  const chain = editor.chain().focus();
  if (!editor.isActive("listItem")) return chain.indentBlocks(steps).run();
  return steps > 0 ? chain.sinkListItem("listItem").run() : chain.liftListItem("listItem").run();
};

// Left is the default: store nothing for it.
export const setAlign = (editor: Editor, align: Align) =>
  align === "left" ? editor.chain().focus().unsetTextAlign().run() : editor.chain().focus().setTextAlign(align).run();
