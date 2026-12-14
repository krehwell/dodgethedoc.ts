// Saving a document and opening it again must give the same document back.
// Run with: bun test
import { expect, test } from "bun:test";
import type { JSONContent } from "@tiptap/core";
import { DOMParser as LinkedomParser } from "linkedom";
import type { PageSetup } from "../editor/pageSetup";
import { exportDocx } from "./exportDocx";
import { importDocx } from "./importDocx";

// importDocx reads XML with the browser's DOMParser.
globalThis.DOMParser = LinkedomParser as unknown as typeof DOMParser;

const text = (value: string, ...marks: NonNullable<JSONContent["marks"]>): JSONContent =>
  marks.length ? { type: "text", text: value, marks } : { type: "text", text: value };
const paragraph = (attrs: object, ...content: JSONContent[]): JSONContent => ({ type: "paragraph", attrs, content });
const item = (...content: JSONContent[]): JSONContent => ({ type: "listItem", content });
const cell = (type: string, value: string, attrs = {}): JSONContent => ({
  type,
  attrs: { colspan: 1, rowspan: 1, ...attrs },
  content: [paragraph({}, text(value))],
});

const COMMENT = { type: "comment", attrs: { id: "0", author: "Ana", date: "2026-01-02T03:04:05.000Z", text: "Check this\nplease" } };
const SECOND_COMMENT = { type: "comment", attrs: { id: "1", author: "Ben", date: "2026-02-02T03:04:05.000Z", text: "Agreed" } };

const DOCUMENT: JSONContent = {
  type: "doc",
  content: [
    { type: "heading", attrs: { level: 1, textAlign: "center" }, content: [text("Title")] },
    { type: "heading", attrs: { level: 2, number: "1.2" }, content: [text("Numbered")] },
    paragraph({ tabs: [{ pos: 96, align: "left" }, { pos: 300, align: "center", leader: "hyphen" }, { pos: 600, align: "right", leader: "dot" }] }, text("1.1\tOverview\t7")),
    paragraph(
      { textAlign: "justify", lineHeight: "1.83" },
      text("plain "),
      text("bold", { type: "bold" }),
      text("italic", { type: "italic" }),
      text("under", { type: "underline" }),
      text("strike", { type: "strike" }),
      text("code", { type: "code" }),
      text("sup", { type: "superscript" }),
      text("sub", { type: "subscript" }),
      text("link", { type: "link", attrs: { href: "https://example.com" } }),
      text("jump", { type: "link", attrs: { href: "#the_place" } }),
      text("far", { type: "link", attrs: { href: "other.docx#part" } }),
      text("here", { type: "bookmark", attrs: { name: "the_place" } }, { type: "italic" }),
      text("styled", { type: "textStyle", attrs: { color: "#b91c1c", fontSize: "18pt", fontFamily: "Georgia", backgroundColor: "#bbf7d0" } }),
      { type: "note", attrs: { kind: "footnote", text: "A footnote" } },
      { type: "note", attrs: { kind: "endnote", text: "An endnote" } },
      { type: "hardBreak" },
      text("after\tthe tab"),
    ),
    // An empty line made for small text, and a line of small text.
    { type: "paragraph", attrs: { markSize: 9, markFont: "Georgia" } },
    paragraph({ markSize: 9, textAlign: "center" }, text("small", { type: "textStyle", attrs: { fontSize: "9pt" } })),
    paragraph(
      { indentLeft: 48, indentRight: 24, indentFirst: -24, spaceBefore: 12, spaceAfter: 0, shade: "#fef08a", lineHeight: "14pt", borders: { bottom: { width: 0.5, color: "#000000", style: "solid", space: 1 }, left: { width: 1.5, color: "#1d4ed8", style: "double", space: 4 } } },
      text("SMALL", { type: "textStyle", attrs: { caps: "small" } }),
      text("added", { type: "insertion", attrs: { author: "Ana", date: "2026-01-02T03:04:05Z" } }),
      text("removed", { type: "deletion", attrs: { author: "Ben", date: "2026-01-03T03:04:05Z" } }, { type: "bold" }),
      text("noted ", COMMENT),
      text("twice", COMMENT, SECOND_COMMENT, { type: "italic" }),
      { type: "math", attrs: { omml: "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>" } },
    ),
    // The second comment ends in the next paragraph.
    paragraph({ indentFirst: 32 }, text("still noted", SECOND_COMMENT), text(" and plain")),
    { type: "blockquote", content: [paragraph({}, text("quoted")), paragraph({}, text("twice"))] },
    { type: "codeBlock", content: [text("const a = 1;\nconst b = 2;")] },
    { type: "horizontalRule" },
    {
      type: "orderedList",
      attrs: {},
      content: [
        item(paragraph({}, text("one")), { type: "orderedList", attrs: { type: "I" }, content: [item(paragraph({}, text("nested"))) ] }),
        item(paragraph({}, text("two"))),
      ],
    },
    { type: "orderedList", attrs: { type: "a", start: 4 }, content: [item(paragraph({}, text("fourth")))] },
    { type: "bulletList", content: [item(paragraph({}, text("bullet")), { type: "bulletList", content: [item(paragraph({}, text("sub")))] })] },
    { type: "pageBreak" },
    {
      type: "table",
      attrs: { columnSize: "20,50,30" },
      content: [
        { type: "tableRow", content: [cell("tableHeader", "A"), cell("tableHeader", "B"), cell("tableHeader", "C")] },
        { type: "tableRow", content: [cell("tableCell", "wide", { colspan: 2 }), cell("tableCell", "tall", { rowspan: 2 })] },
        { type: "tableRow", content: [cell("tableCell", "x", { background: "#fef08a" }), cell("tableCell", "y")] },
      ],
    },
    {
      type: "table",
      attrs: { columnSize: "", borderless: true },
      content: [{ type: "tableRow", content: [cell("tableCell", "no"), cell("tableCell", "lines")] }],
    },
    // Black lines like Word's, a cell with its text in the middle and one without a line at the bottom.
    {
      type: "table",
      attrs: { columnSize: "", lineColor: "#000000", width: 60, align: "center" },
      content: [{ type: "tableRow", content: [cell("tableCell", "middle", { valign: "middle" }), cell("tableCell", "open", { noLines: "b" })] }],
    },
    { type: "textBox", attrs: { width: 200, fill: "#fef08a", border: null }, content: [paragraph({}, text("in a box", { type: "bold" })), paragraph({}, text("second line"))] },
    { type: "textBox", attrs: { width: 320, fill: null, border: "#1d4ed8" }, content: [paragraph({ textAlign: "center" }, text("framed"))] },
    paragraph({}, text("the end")),
  ],
};

const PAGE_SETUP: PageSetup = {
  size: "Letter",
  landscape: true,
  marginTop: 96,
  marginBottom: 72,
  marginLeft: 120,
  marginRight: 96,
  header: {
    left: [{ type: "text", text: "Report", marks: [{ type: "bold" }, { type: "textStyle", attrs: { color: "#1d4ed8", fontSize: "14pt" } }] }],
    center: [],
    right: [{ type: "text", text: "Draft" }],
  },
  footer: {
    left: [{ type: "text", text: "Confidential" }],
    center: [{ type: "text", text: "{page} of {total}" }],
    right: [{ type: "text", text: "plain " }, { type: "text", text: "italic", marks: [{ type: "italic" }] }],
  },
};

test("a saved document opens as the same document", async () => {
  const blob = await exportDocx(DOCUMENT, PAGE_SETUP);
  const opened = await importDocx(await blob.arrayBuffer());
  expect(opened.pageSetup).toEqual(PAGE_SETUP);
  expect(opened.content).toEqual(DOCUMENT);
});
