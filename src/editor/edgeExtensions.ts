import { type JSONContent, Node } from "@tiptap/core";
import { TextStyleKit } from "@tiptap/extension-text-style";
import StarterKit from "@tiptap/starter-kit";

// The small editors for the header and footer slots (sidebar, Document tab).
// One line of text with bold, italic, underline, strike, color, font and size.
const OneLine = Node.create({ name: "doc", topNode: true, content: "paragraph" });

export const EDGE_EXTENSIONS = [
  OneLine,
  StarterKit.configure({
    document: false,
    blockquote: false,
    bulletList: false,
    code: false,
    codeBlock: false,
    dropcursor: false,
    gapcursor: false,
    hardBreak: false,
    heading: false,
    horizontalRule: false,
    link: false,
    listItem: false,
    listKeymap: false,
    orderedList: false,
    trailingNode: false,
  }),
  TextStyleKit.configure({ lineHeight: false }),
];

export const slotDocument = (content: JSONContent[]): JSONContent => ({
  type: "doc",
  content: [{ type: "paragraph", ...(content.length ? { content } : {}) }],
});

// The slot content as it is stored: unset attributes and empty style marks left out,
// so it compares equal to what a saved file gives back.
export function slotContent(document: JSONContent): JSONContent[] {
  return (document.content?.[0]?.content ?? []).map((node) => {
    const marks = (node.marks ?? [])
      .map((mark) => {
        const attrs = Object.fromEntries(Object.entries(mark.attrs ?? {}).filter(([, value]) => value != null));
        return Object.keys(attrs).length ? { type: mark.type, attrs } : { type: mark.type };
      })
      .filter((mark) => mark.type !== "textStyle" || mark.attrs);
    return { type: "text", text: node.text ?? "", ...(marks.length ? { marks } : {}) };
  });
}
