import type { Editor, JSONContent } from "@tiptap/core";

// The other "Save as" formats: Markdown, a standalone web page, plain text.
// (PDF goes through the browser's print dialog, see printDocument.ts.)

export const toText = (editor: Editor) => editor.getText({ blockSeparator: "\n\n" });

export function toHtmlPage(editor: Editor, title: string) {
  const escaped = title.replace(/&/g, "&amp;").replace(/</g, "&lt;");
  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escaped}</title>
<style>
  body { max-width: 720px; margin: 40px auto; padding: 0 20px; font: 12pt/1.5 Calibri, Carlito, Arial, sans-serif; color: #222; }
  img { max-width: 100%; height: auto; }
  table { border-collapse: collapse; width: 100%; }
  td, th { border: 1px solid #ccc; padding: 4px 8px; vertical-align: top; text-align: left; }
  th { background: #f1f3f5; }
  blockquote { margin-left: 0; padding-left: 16px; border-left: 3px solid #222; }
  pre { padding: 12px; background: #f1f3f5; overflow: auto; }
  sup[data-note]::after { content: "*"; }
</style>
</head>
<body>
${editor.getHTML().replace(/ data-word-object="[^"]*"/g, "") /* the files of kept Word objects are of no use on a web page */}
</body>
</html>
`;
}

// ---------------------------------------------------------------- Markdown

// What Markdown has no word for is left out: colors, fonts, sizes, alignment, page breaks.
// Underline and raised/lowered text use the HTML tags Markdown allows.
export function toMarkdown(content: JSONContent) {
  const notes: string[] = [];
  const body = blocks(content.content ?? [], notes);
  return `${[body, notes.join("\n")].filter(Boolean).join("\n\n")}\n`;
}

const escape = (text: string) => text.replace(/([\\`*_[\]])/g, "\\$1");

function inline(nodes: JSONContent[] | undefined, notes: string[]): string {
  return (nodes ?? [])
    .map((node) => {
      if (node.type === "hardBreak") return "  \n";
      if (node.type === "image") return `![${node.attrs?.alt ?? ""}](${node.attrs?.src})`;
      if (node.type === "note") {
        const label = `${node.attrs?.kind === "endnote" ? "e" : ""}${notes.length + 1}`;
        notes.push(`[^${label}]: ${String(node.attrs?.text ?? "").replace(/\n/g, " ")}`);
        return `[^${label}]`;
      }
      const marks = new Map((node.marks ?? []).map((mark) => [mark.type, mark.attrs]));
      if (marks.has("deletion")) return ""; // removed text that is only still shown for review
      let text = node.text ?? "";
      if (marks.has("code")) return `\`${text}\``;
      text = escape(text);
      // Markers must touch the text, so spaces at the ends stay outside them.
      const wrap = (open: string, close = open) => {
        text = text.replace(/^(\s*)(.*?)(\s*)$/s, (_, before, inner, after) => (inner ? `${before}${open}${inner}${close}${after}` : before + after));
      };
      if (marks.has("bold")) wrap("**");
      if (marks.has("italic")) wrap("*");
      if (marks.has("strike")) wrap("~~");
      if (marks.has("underline")) wrap("<u>", "</u>");
      if (marks.has("superscript")) wrap("<sup>", "</sup>");
      if (marks.has("subscript")) wrap("<sub>", "</sub>");
      if (marks.has("link")) wrap("[", `](${marks.get("link")?.href})`);
      return text;
    })
    .join("");
}

const indent = (text: string, prefix: string) => text.split("\n").map((line) => (line ? prefix + line : line)).join("\n");

function blocks(nodes: JSONContent[], notes: string[]): string {
  return nodes
    .map((node) => block(node, notes))
    .filter((text) => text) // nothing for empty lines, page breaks and unknown nodes
    .join("\n\n");
}

function block(node: JSONContent, notes: string[]): string | null {
  switch (node.type) {
    case "paragraph":
      return inline(node.content, notes);
    case "heading":
      return `${"#".repeat(node.attrs?.level ?? 1)} ${inline(node.content, notes)}`;
    case "blockquote":
      return indent(blocks(node.content ?? [], notes), "> ").replace(/^$/gm, ">");
    case "codeBlock":
      return `\`\`\`${node.attrs?.language ?? ""}\n${(node.content ?? []).map((child) => child.text ?? "").join("")}\n\`\`\``;
    case "horizontalRule":
      return "---";
    case "bulletList":
    case "orderedList":
      return (node.content ?? [])
        .map((item, index) => {
          const marker = node.type === "orderedList" ? `${(node.attrs?.start ?? 1) + index}. ` : "- ";
          const text = blocks(item.content ?? [], notes).replace(/\n\n(?=\s*(- |\d+\. ))/g, "\n");
          return marker + indent(text, " ".repeat(marker.length)).trimStart();
        })
        .join("\n");
    case "table": {
      const rows = (node.content ?? []).flatMap((child) => (child.type === "tableRowGroup" ? (child.content ?? []) : [child]));
      const cells = (row: JSONContent) =>
        (row.content ?? []).map((cell) => (cell.content ?? []).map((child) => block(child, notes) ?? "").join("<br>").replace(/\n/g, "<br>").replace(/\|/g, "\\|"));
      const lines = rows.map((row) => `| ${cells(row).join(" | ")} |`);
      const width = rows[0]?.content?.length ?? 1;
      // A Markdown table needs a header line, the first row is taken for it.
      return [lines[0], `|${" --- |".repeat(width)}`, ...lines.slice(1)].join("\n");
    }
    default:
      return null; // page breaks and anything unknown
  }
}
