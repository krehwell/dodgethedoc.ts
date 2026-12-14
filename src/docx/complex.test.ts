// Checks what is read from a complex Word file (complexWordFile.ts), and that saving keeps
// what cannot be edited.
// Run with: bun test
import { expect, test } from "bun:test";
import type { JSONContent } from "@tiptap/core";
import JSZip from "jszip";
import { DOMParser as LinkedomParser } from "linkedom";
import { DEFAULT_PAGE_SETUP } from "../editor/pageSetup";
import { CHART_XML, SHEET, wordFile } from "./complexWordFile";
import { chartSvg } from "./drawings";
import { exportDocx } from "./exportDocx";
import { importDocx } from "./importDocx";
import { ommlToMathML } from "./omml";
import { parseXml } from "./xml";

globalThis.DOMParser = LinkedomParser as unknown as typeof DOMParser;

const fontOf = (node: JSONContent) => node.marks?.find((mark) => mark.type === "textStyle")?.attrs;
const find = (node: JSONContent, type: string): JSONContent[] => [...(node.type === type ? [node] : []), ...(node.content ?? []).flatMap((item) => find(item, type))];

test("a complex Word file is read with its styles, changes, comments, equation and chart", async () => {
  const { content, report } = await importDocx(await wordFile());
  const [heading, body, firstList, , secondList] = content.content!;

  // Font, size and color come from the heading style and the theme, spacing from the styles.
  expect(heading!.attrs).toEqual({ level: 1, spaceBefore: 12, spaceAfter: 0, lineHeight: "1.32", markSize: 16, markFont: "Cambria" });
  expect(fontOf(heading!.content![0]!)).toEqual({ color: "#2f5496", fontSize: "16pt", fontFamily: "Cambria" });
  expect(body!.attrs).toEqual({ spaceAfter: 10, lineHeight: "1.32", markSize: 11, markFont: "Georgia" });

  const plain = { type: "textStyle", attrs: { fontSize: "11pt", fontFamily: "Georgia" } };
  const comment = { type: "comment", attrs: { id: "5", author: "Ana", date: "2026-01-02T03:04:05.000Z", text: "Is this right?" } };
  expect(body!.content).toEqual([
    { type: "text", text: "kept ", marks: [plain] },
    { type: "text", text: "added", marks: [{ type: "insertion", attrs: { author: "Ana", date: "2026-01-02T03:04:05Z" } }, plain] },
    { type: "text", text: "removed", marks: [{ type: "deletion", attrs: { author: "Ben", date: "2026-01-03T03:04:05Z" } }, plain] },
    { type: "text", text: "noted", marks: [comment, plain] },
    // The hidden "secret" is not read.
    { type: "text", text: "shout", marks: [{ type: "textStyle", attrs: { ...plain.attrs, caps: "all" } }] },
    { type: "text", text: "α", marks: [plain] },
  ]);

  // The list starts at 3 and goes on at 4 after the paragraph in between.
  expect(firstList!.attrs).toEqual({ start: 3 });
  expect(secondList!.attrs).toEqual({ start: 4 });

  expect(ommlToMathML(find(content, "math")[0]!.attrs!.omml)).toContain("<mfrac><mrow><mi>a</mi><mo>+</mo><mn>1</mn></mrow><mrow><mi>b</mi></mrow></mfrac>");
  expect(find(content, "horizontalRule")).toHaveLength(1);

  const chart = find(content, "wordObject")[0]!.attrs!;
  expect(chart).toMatchObject({ kind: "chart", width: 400, height: 240, relations: [{ id: "k0", target: "charts/chart1.xml", external: false }] });
  expect(chart.parts.map((part: { path: string }) => part.path).sort()).toEqual(["word/charts/_rels/chart1.xml.rels", "word/charts/chart1.xml", "word/embeddings/sheet1.xlsx"]);
  expect(chart.preview).toStartWith("<svg");
  expect(chart.preview).toContain(">Sales<");

  // A table that draws no lines and is as wide as its two columns (8000 of 9026 twips), and a text box read once (Word stores a second copy of it).
  expect(find(content, "table")[0]!.attrs).toEqual({ columnSize: "", borderless: true, width: 89 });
  const boxes = find(content, "textBox");
  expect(boxes).toHaveLength(1);
  expect(boxes[0]!.attrs).toEqual({ width: 200, fill: "#ddebf7", border: null });
  expect(find(boxes[0]!, "text").map((node) => node.text)).toEqual(["Side note"]);

  // Links written as fields are links, and the bookmark on an empty spot holds on to the next text.
  const links = find(content, "paragraph").find((node) => node.content?.[0]?.text === "Go to ")!;
  const marks = (index: number) => links.content![index]!.marks!.filter((mark) => mark.type !== "textStyle");
  expect(links.content!.map((node) => node.text)).toEqual(["Go to ", "the site", " or ", "back here"]);
  expect(marks(0)).toEqual([{ type: "bookmark", attrs: { name: "start" } }]);
  expect(marks(1)).toEqual([{ type: "link", attrs: { href: "https://example.com/a b" } }]);
  expect(marks(3)).toEqual([{ type: "link", attrs: { href: "#start" } }]);

  // A picture out of the line: tight wrap, and on the right because that is where it was dragged to.
  expect(find(content, "image")[0]!.attrs).toMatchObject({ width: 100, height: 100, wrap: "tight", side: "right" });

  expect(Object.fromEntries(report.map((item) => [item.label, item.count]))).toEqual({
    "Tracked changes": 2,
    Comments: 1,
    Equations: 1,
    Charts: 1,
    "Tables without lines, shown with faint guide lines": 1,
    "Text boxes, placed in the line of the text": 1,
    "Text in columns, shown as one column": 1,
  });
});

test("saving keeps the equation and the chart with its files, and reading it again changes nothing", async () => {
  const first = await importDocx(await wordFile());
  // Pictures are left out: writing one needs the browser to read its size (checked in the browser).
  const withoutImages = (node: JSONContent): JSONContent => ({ ...node, ...(node.content ? { content: node.content.filter((item) => item.type !== "image").map(withoutImages) } : {}) });
  first.content = withoutImages(first.content);
  const saved = await exportDocx(first.content, DEFAULT_PAGE_SETUP);
  const zip = await JSZip.loadAsync(await saved.arrayBuffer());

  expect(await zip.file("word/charts/chart1.xml")!.async("text")).toBe(CHART_XML);
  expect(await zip.file("word/embeddings/sheet1.xlsx")!.async("text")).toBe(SHEET);
  expect(await zip.file("[Content_Types].xml")!.async("text")).toContain('PartName="/word/charts/chart1.xml"');
  expect(await zip.file("word/_rels/document.xml.rels")!.async("text")).toContain('Id="rIdKept0xk0"');
  const documentXml = await zip.file("word/document.xml")!.async("text");
  expect(documentXml).toContain('r:id="rIdKept0xk0"');
  expect(documentXml).toContain("<m:oMathPara>");
  expect(documentXml).toContain("<w:ins ");
  expect(documentXml).toContain("<w:delText");

  const second = await importDocx(await saved.arrayBuffer());
  const third = await importDocx(await (await exportDocx(second.content, DEFAULT_PAGE_SETUP)).arrayBuffer());
  expect(third.content).toEqual(second.content);
  // Apart from how the XML of the kept pieces is spelled, the first reading is already the same.
  const loose = (node: JSONContent): JSONContent => JSON.parse(JSON.stringify(node, (key, value) => (key === "xml" || key === "omml" ? "" : value)));
  expect(loose(second.content)).toEqual(loose(first.content));
});

test("charts are drawn from the numbers in the file", () => {
  const svg = chartSvg(parseXml(CHART_XML).documentElement, 400, 240)!;
  expect(svg.match(/<rect [^>]*fill='#4472C4'/g)).toHaveLength(3); // two bars and the legend key
  expect(svg).toContain(">North<");
  expect(svg).toContain(">2026<");
  expect(chartSvg(parseXml("<c:chartSpace><c:chart><c:plotArea><c:surfaceChart/></c:plotArea></c:chart></c:chartSpace>").documentElement, 400, 240)).toBeUndefined();
});
