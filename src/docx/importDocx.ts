import type { JSONContent } from "@tiptap/core";
import JSZip from "jszip";
import { DEFAULT_PAGE_SETUP, type Edge, type PageSetup, pageSizeOf } from "../editor/pageSetup";
import type { KeptPart, KeptRelation, WordObjectKind } from "../editor/WordObject";
import { chartSvg, shapeSvg } from "./drawings";
import { BASE_LINE, HEADER_FILL, HEADING_LOOK, TABLE_LINE, STYLE_CODE, STYLE_HEADING_NUMBER, STYLE_INLINE_CODE, STYLE_QUOTE, STYLE_RULE } from "./exportDocx";
import { BORDER_SIDES, type ParagraphBorder, type ParagraphBorders } from "../editor/ParagraphFormat";
import type { TabStop } from "../editor/TabStops";
import { DEFAULT_FONT, EMU_PER_PX, TWIPS_PER_PX, WORD_SINGLE_LINE, halfPointsToCss, twipsToPx, wordLineToCss } from "./units";
import { TEXT_BOX_BORDER, TEXT_BOX_WIDTH } from "../editor/TextBox";
import { ancestor, attr, child, children, descendants, hasAncestor, outerXml, parseXml, tag, toggle, val } from "./xml";

// What was found in the file that is worth telling the reader about.
// "edit": can be changed here. "kept": shown, and saved back untouched. "changed": the editor
// shows it in a simpler way than Word does.
export interface ReportItem {
  label: string;
  count: number;
  state: "edit" | "kept" | "changed";
}

export interface ImportedDocument {
  content: JSONContent;
  pageSetup: PageSetup;
  report: ReportItem[];
}

type Mark = NonNullable<JSONContent["marks"]>[number];

interface ParagraphStyle {
  heading?: number;
  kind?: "quote" | "code" | "rule";
  list?: { numId: string; level: number };
  // The <w:pPr> and <w:rPr> of the style and of every style it is based on, base style first.
  paragraph: Element[];
  run: Element[];
}
const NO_STYLE: ParagraphStyle = { paragraph: [], run: [] };

interface Relation {
  type: string;
  target: string;
  external: boolean;
}

interface Package {
  zip: JSZip;
  relationships: Map<string, string>;
  relations: Map<string, Relation>;
  // Path of a part -> its content type.
  contentType: (path: string) => string;
  images: Map<string, string>;
  paragraphStyles: Map<string, ParagraphStyle>;
  runStyles: Map<string, Element[]>;
  // Table style -> its <w:tblPr> and those of the styles it is based on, and the style of a
  // table that names none.
  tableStyles: Map<string, Element[]>;
  defaultTableStyle: string;
  // Table style -> what it gives the text in its cells, and its looks for special places.
  tableLooks: Map<string, TableLook>;
  // What the table style gives the cell being read (nothing outside of tables).
  cell: { paragraph: Element[]; run: Element[] };
  // The style of a paragraph that names none, and the document-wide defaults (0 or 1 element).
  defaultStyle: string;
  defaults: { paragraph: Element[]; run: Element[] };
  // Fonts the theme stands for ("majorHAnsi" and friends).
  theme: { major?: string; minor?: string };
  // numId -> level -> <ol type> of that level, or null for a bullet
  listTypes: Map<string, Map<number, string | null>>;
  // numId -> level -> the number the level starts at
  listStarts: Map<string, Map<number, number>>;
  // numId -> level -> how the level writes its number: the pattern ("%1.%2") and the number format.
  listLabels: Map<string, Map<number, { text: string; format: string }>>;
  // numId -> the last number given out at each level of numbered headings.
  headingCounters: Map<string, number[]>;
  // "numId:level" -> the last number given out, so a list that goes on after other text continues.
  listCounters: Map<string, number>;
  footnotes: Map<string, string>;
  endnotes: Map<string, string>;
  comments: Map<string, { author: string; date: string; text: string }>;
  // Comments whose range is open at the text being read. Ranges cross paragraphs.
  openComments: Set<string>;
  // Bookmarks open at the text being read, by id. One that closes before any text was read
  // waits in `pendingBookmarks` for the next text, so a bookmark on an empty spot is kept.
  openBookmarks: Map<string, { name: string; used: boolean }>;
  pendingBookmarks: string[];
  // The text column of the page (px): its width and how far it is from the page's left edge.
  column: { left: number; width: number };
  // The paragraph being read: what its style gives every run in it.
  paragraph: { run: Element[]; heading?: number };
  // Kept objects, filled in with their files after the text is read (reading a file waits).
  objects: { node: JSONContent; element: Element }[];
  report: Map<string, ReportItem>;
  // How many tables deep the reader is. Past MAX_TABLE_DEPTH a table is read as plain blocks.
  tableDepth: number;
}

const MAX_TABLE_DEPTH = 6;
// Twips. A grid column thinner than this is not one a reader of the page can see.
const SLIVER = 30;

interface TableLook {
  // The <w:pPr> and <w:rPr> of the style and of the styles it is based on, base style first.
  paragraph: Element[];
  run: Element[];
  // "firstRow", "band1Horz"... -> the <w:tblStylePr> elements for that place, base style first.
  places: Map<string, Element[]>;
}

// A block plus what the list and quote grouping needs to know about it.
interface Parsed {
  node: JSONContent;
  // `type` is the <ol type> ("1", "a", "i", ...), null for a bullet list.
  list?: { level: number; type: string | null; numId: string };
  kind?: "quote" | "code";
}

const HIGHLIGHTS: Record<string, string> = {
  yellow: "#ffff00", green: "#00ff00", cyan: "#00ffff", magenta: "#ff00ff", blue: "#0000ff",
  red: "#ff0000", darkBlue: "#000080", darkCyan: "#008080", darkGreen: "#008000",
  darkMagenta: "#800080", darkRed: "#800000", darkYellow: "#808000", darkGray: "#808080",
  lightGray: "#c0c0c0", black: "#000000",
};
const ALIGNMENTS: Record<string, string> = { center: "center", right: "right", end: "right", both: "justify", distribute: "justify" };
const IMAGE_MIME: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml" };

export async function importDocx(data: ArrayBuffer): Promise<ImportedDocument> {
  // Password-protected .docx files and old .doc files are OLE containers, not zips.
  const head = new Uint8Array(data.slice(0, 4));
  if (head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0) {
    throw new Error("This file is password-protected or an old .doc file. Save it as an unprotected .docx in Word first.");
  }
  const zip = await JSZip.loadAsync(data).catch(() => {
    throw new Error("This file is damaged or is not a .docx file.");
  });
  const documentXml = await zip.file("word/document.xml")?.async("text");
  if (!documentXml) throw new Error("This file is not a Word document (word/document.xml is missing).");

  const relations = await readRelations(zip, "word/_rels/document.xml.rels");
  const relationships = new Map([...relations].map(([id, relation]) => [id, relation.target]));
  const comments = new Map<string, { author: string; date: string; text: string }>();
  const commentsXml = await zip.file("word/comments.xml")?.async("text");
  for (const comment of commentsXml ? descendants(parseXml(commentsXml), "comment") : []) {
    comments.set(attr(comment, "id") ?? "", { author: attr(comment, "author") ?? "", date: attr(comment, "date") ?? "", text: noteText(comment) });
  }
  const body = child(parseXml(documentXml).documentElement, "body");
  if (!body) throw new Error("This Word document has no body.");
  const page = descendants(body, "sectPr").at(-1);
  const twips = (element: string, name: string) => twipsToPx(Number(attr(child(page, element), name)) || 0);

  const pkg: Package = {
    zip,
    column: { left: twips("pgMar", "left"), width: twips("pgSz", "w") - twips("pgMar", "left") - twips("pgMar", "right") },
    relationships,
    relations,
    contentType: await readContentTypes(zip),
    images: await readImages(zip, relationships),
    ...(await readStyles(zip)),
    theme: await readTheme(zip),
    ...(await readNumbering(zip)),
    listCounters: new Map(),
    headingCounters: new Map(),
    footnotes: await readNotes(zip, "word/footnotes.xml", "footnote"),
    endnotes: await readNotes(zip, "word/endnotes.xml", "endnote"),
    comments,
    openComments: new Set(),
    openBookmarks: new Map(),
    pendingBookmarks: [],
    paragraph: { run: [] },
    cell: { paragraph: [], run: [] },
    objects: [],
    report: new Map(),
    tableDepth: 0,
  };

  const content = group(blockElements(body).flatMap((element) => parseBlock(element, pkg)), pkg);
  await Promise.all(pkg.objects.map((object) => fillObject(object.node, object.element, pkg)));
  const pageSetup = await readPageSetup(body, pkg);
  return {
    content: { type: "doc", content: content.length ? content : [{ type: "paragraph" }] },
    pageSetup,
    report: [...pkg.report.values()],
  };
}

function found(pkg: Package, state: ReportItem["state"], label: string) {
  const item = pkg.report.get(label) ?? { label, count: 0, state };
  item.count++;
  pkg.report.set(label, item);
}

// ---------------------------------------------------------------- blocks

// Body-level elements, with content controls (<w:sdt>) unwrapped.
function blockElements(parent: Element): Element[] {
  return children(parent).flatMap((element) => {
    if (tag(element) === "sdt") {
      const content = child(element, "sdtContent");
      return content ? blockElements(content) : [];
    }
    return tag(element) === "p" || tag(element) === "tbl" ? [element] : [];
  });
}

function parseBlock(element: Element, pkg: Package): Parsed[] {
  if (tag(element) !== "tbl") return parseParagraph(element, pkg);
  if (pkg.tableDepth >= MAX_TABLE_DEPTH) {
    // Tables nested this deep only happen in broken or generated files: keep the text.
    return descendants(element, "p").flatMap((paragraph) => parseParagraph(paragraph, pkg));
  }
  pkg.tableDepth++;
  try {
    const table = parseTable(element, pkg);
    return table ? [{ node: table }] : [];
  } finally {
    pkg.tableDepth--;
  }
}

function parseParagraph(element: Element, pkg: Package): Parsed[] {
  const properties = child(element, "pPr");
  const style = pkg.paragraphStyles.get(val(child(properties, "pStyle")) ?? pkg.defaultStyle) ?? NO_STYLE;

  // Direct numbering wins over numbering that comes from the style. numId 0 means "no list".
  const numbering = child(properties, "numPr");
  const numId = numbering ? val(child(numbering, "numId")) : style.list?.numId;
  const level = Number(numbering ? (val(child(numbering, "ilvl")) ?? 0) : (style.list?.level ?? 0));
  const list =
    numId && numId !== "0" && !style.heading
      ? { level, type: pkg.listTypes.get(numId)?.get(level) ?? null, numId }
      : undefined;

  // Quote, code and rule are the editor's own blocks: their look is not read from the style.
  const styled = style.kind ? [] : [...pkg.defaults.paragraph, ...pkg.cell.paragraph, ...style.paragraph];
  const attrs = paragraphFormat([...styled, ...(properties ? [properties] : [])], style.heading, !!list);
  if (style.kind && !child(properties, "spacing")) {
    delete attrs.lineHeight;
    delete attrs.spaceBefore;
    delete attrs.spaceAfter;
  }
  pkg.paragraph = { run: style.kind ? [] : [...pkg.defaults.run, ...pkg.cell.run, ...style.run], heading: style.heading };
  if (style.heading) {
    // A number this editor wrote as text, or one Word counts.
    const written = children(element, "r").find((run) => val(child(child(run, "rPr"), "rStyle")) === STYLE_HEADING_NUMBER);
    const number = written ? (written.textContent ?? "").trim() : numId && numId !== "0" ? headingNumber(numId, level, pkg) : "";
    if (number) attrs.number = number;
  }

  const result: Parsed[] = [];
  if (toggle(properties, "pageBreakBefore")) result.push({ node: { type: "pageBreak" } });

  // A page break in the middle of a paragraph splits it in two.
  const segments: JSONContent[][] = [[]];
  for (const inline of parseInlines(element, pkg, [])) {
    if (inline.type === "pageBreak") segments.push([]);
    else segments.at(-1)!.push(inline);
  }

  // Text boxes and shapes: their text follows the paragraph they are anchored in.
  // "Fallback" holds a second copy of the same box for old Word versions.
  const boxes = descendants(element, "txbxContent").filter(
    (box) => !hasAncestor(box, "Fallback") && !hasAncestorBetween(box, element, "txbxContent"),
  );

  segments.forEach((content, index) => {
    if (index > 0) result.push({ node: { type: "pageBreak" } });
    const onlyBreak = segments.length > 1 && content.length === 0;
    if (onlyBreak) return;
    // A paragraph that only anchors a text box would be an empty line above the box text.
    if (boxes.length && content.length === 0 && segments.length === 1) return;
    // An empty paragraph with a line under or over it is how Word draws a divider.
    const border = child(properties, "pBdr");
    const ruled = !!border && !list && (!!child(border, "bottom") || !!child(border, "top"));
    if ((style.kind === "rule" || ruled) && content.length === 0) {
      result.push({ node: { type: "horizontalRule" } });
    } else if (style.kind === "code") {
      const text = content.map((node) => node.text ?? (node.type === "hardBreak" ? "\n" : "")).join("");
      result.push({ node: { type: "codeBlock", content: text ? [{ type: "text", text }] : [] }, kind: "code" });
    } else {
      const markSize = lineSize(content, properties, pkg);
      const node: JSONContent = style.heading
        ? { type: "heading", attrs: { ...attrs, ...markSize, level: style.heading } }
        : { type: "paragraph", attrs: { ...attrs, ...markSize } };
      if (content.length) node.content = content;
      result.push({ node, list, kind: style.kind === "quote" ? "quote" : undefined });
    }
  });
  for (const box of boxes) {
    found(pkg, "changed", "Text boxes, placed in the line of the text");
    const inside = group(blockElements(box).flatMap((block) => parseBlock(block, pkg)), pkg);
    result.push({ node: { type: "textBox", attrs: textBoxLook(box), content: inside.length ? inside : [{ type: "paragraph" }] } });
  }
  return result;
}

const ROMAN: [number, string][] = [[1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"], [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]];

// A count in one of Word's number formats.
function formatNumber(value: number, format: string): string {
  const letters = () => String.fromCharCode(65 + ((value - 1) % 26)).repeat(Math.ceil(value / 26));
  const roman = () => ROMAN.reduce((text, [amount, sign]) => { while (value >= amount) { text += sign; value -= amount; } return text; }, "");
  switch (format) {
    case "upperLetter": return letters();
    case "lowerLetter": return letters().toLowerCase();
    case "upperRoman": return roman();
    case "lowerRoman": return roman().toLowerCase();
    case "decimalZero": return String(value).padStart(2, "0");
    case "none": case "bullet": return "";
    default: return String(value);
  }
}

// Counts a numbered heading and gives the number Word shows in front of it ("CHAPTER 2", "2.1").
function headingNumber(numId: string, level: number, pkg: Package): string {
  const labels = pkg.listLabels.get(numId);
  const starts = pkg.listStarts.get(numId);
  const counters = pkg.headingCounters.get(numId) ?? [];
  pkg.headingCounters.set(numId, counters);
  counters[level] = (counters[level] ?? (starts?.get(level) ?? 1) - 1) + 1;
  counters.length = level + 1; // the levels below start again
  const label = labels?.get(level);
  if (!label) return "";
  // A level above that was never counted shows its first number.
  return label.text.replace(/%(\d)/g, (_, digit) => {
    const at = Number(digit) - 1;
    return formatNumber(counters[at] ?? starts?.get(at) ?? 1, labels!.get(at)?.format ?? "decimal");
  }).trim();
}

// The text size the lines of a paragraph are made for: its smallest text (bigger text makes
// its own line taller), or the size of the paragraph mark when there is no text.
// The font is that of the first text: bullets, numbers and heading numbers are written in it.
function lineSize(content: JSONContent[], properties: Element | undefined, pkg: Package): { markSize?: number; markFont?: string } {
  const { heading } = pkg.paragraph;
  const base = (heading ? HEADING_LOOK[heading - 1]!.size : 24) / 2;
  const styleOf = (marks: Mark[] | undefined) => marks?.find((mark) => mark.type === "textStyle")?.attrs ?? {};
  const texts = content.filter((node) => node.type === "text");
  const mark = child(properties, "rPr");
  const empty = readRun([...pkg.paragraph.run, ...(mark ? [mark] : [])], pkg, false).style;
  const size = texts.length ? Math.min(...texts.map((node) => parseFloat(styleOf(node.marks).fontSize ?? "") || base)) : parseFloat(empty.fontSize ?? "") || base;
  const font: string | undefined = texts.length ? styleOf(texts[0]!.marks).fontFamily : empty.fontFamily;
  const plain = !font || [DEFAULT_FONT.toLowerCase(), "carlito"].includes(font.toLowerCase());
  // Text without a size takes the size of its paragraph on screen: when that is no longer the
  // usual size, the text that had it says so itself.
  if (size !== base) {
    for (const node of texts) {
      if (styleOf(node.marks).fontSize) continue;
      const others = (node.marks ?? []).filter((item) => item.type !== "textStyle");
      node.marks = [...others, { type: "textStyle", attrs: { ...styleOf(node.marks), fontSize: `${base}pt` } }];
    }
  }
  return { ...(size === base ? {} : { markSize: size }), ...(plain ? {} : { markFont: font }) };
}

const hexColor = (color: string | undefined) => (color && /^#?[0-9a-f]{6}$/i.test(color) ? `#${color.replace("#", "").toLowerCase()}` : undefined);
// A length from a VML style ("width:120pt;height:60pt") in px, 0 when it is not there in points.
const vmlLength = (shape: Element | undefined, name: string) =>
  Math.round(parseFloat((attr(shape, "style") ?? "").match(new RegExp(`(?:^|;)\\s*${name}:\\s*([\\d.]+)pt`))?.[1] ?? "") / 0.75) || 0;

// Width, fill and line color of a text box, from the drawing (<wps:wsp>) or the older VML
// shape it sits in. Without a color of its own a text box has Word's black line and no fill.
function textBoxLook(box: Element): Record<string, unknown> {
  const drawing = ancestor(box, "wsp");
  if (drawing) {
    const properties = child(drawing, "spPr");
    const line = child(properties, "ln");
    const color = (holder: Element | undefined) => hexColor(val(holder && descendants(holder, "srgbClr")[0]));
    const frame = ancestor(drawing, "inline") ?? ancestor(drawing, "anchor");
    return {
      width: Math.round(Number(attr(child(frame, "extent"), "cx")) / EMU_PER_PX) || TEXT_BOX_WIDTH,
      fill: color(child(properties, "solidFill")) ?? null,
      border: child(line, "noFill") ? null : (color(line) ?? TEXT_BOX_BORDER),
    };
  }
  const shape = ancestor(box, "shape") ?? ancestor(box, "rect") ?? ancestor(box, "roundrect");
  return {
    width: vmlLength(shape, "width") || TEXT_BOX_WIDTH,
    fill: attr(shape, "filled") === "f" ? null : (hexColor(attr(shape, "fillcolor")) ?? null),
    border: attr(shape, "stroked") === "f" ? null : (hexColor(attr(shape, "strokecolor")) ?? TEXT_BOX_BORDER),
  };
}

// The value from the most specific source that has one. Sources go from the document
// defaults, over the styles, to the element's own settings.
function resolve<T>(sources: Element[], read: (properties: Element) => T | undefined): T | undefined {
  for (let index = sources.length - 1; index >= 0; index--) {
    const value = read(sources[index]!);
    if (value !== undefined) return value;
  }
  return undefined;
}

// Alignment, spacing, indents and shading of a paragraph. What equals the editor's own look
// is left out, so a plain document stays plain.
function paragraphFormat(sources: Element[], heading: number | undefined, inList: boolean): Record<string, unknown> {
  const attrs: Record<string, unknown> = {};
  const align = ALIGNMENTS[resolve(sources, (item) => val(child(item, "jc"))) ?? ""];
  if (align) attrs.textAlign = align;

  // What a file does not say is Word's own default: single lines, no space before or after.
  const spacing = (name: string) => resolve(sources, (item) => attr(child(item, "spacing"), name));
  const rule = spacing("lineRule") ?? "auto";
  const line = Number(spacing("line")) || WORD_SINGLE_LINE;
  if (rule === "exact") attrs.lineHeight = `${line / 20}pt`;
  // "At least" grows with the text: single lines are the closest the editor has.
  else if ((rule === "auto" ? line : WORD_SINGLE_LINE) !== BASE_LINE) attrs.lineHeight = wordLineToCss(rule === "auto" ? line : WORD_SINGLE_LINE);

  const look = heading ? HEADING_LOOK[heading - 1]! : { before: 0, after: 8 };
  const before = Number(spacing("before") ?? 0) / 20;
  const after = Number(spacing("after") ?? 0) / 20;
  if (before !== look.before) attrs.spaceBefore = before;
  if (after !== look.after) attrs.spaceAfter = after;

  // The indent of a list item belongs to its list level.
  if (!inList) {
    const indent = (...names: string[]) => twipsToPx(Number(resolve(sources, (item) => names.map((name) => attr(child(item, "ind"), name)).find((value) => value !== undefined)))) || 0;
    const left = indent("left", "start");
    const right = indent("right", "end");
    const first = indent("firstLine") || -indent("hanging");
    if (left) attrs.indentLeft = left;
    if (right) attrs.indentRight = right;
    if (first) attrs.indentFirst = first;
  }

  const fill = resolve(sources, (item) => attr(child(item, "shd"), "fill"));
  if (fill && fill !== "auto") attrs.shade = `#${fill.toLowerCase()}`;

  const borders: ParagraphBorders = {};
  for (const side of BORDER_SIDES) {
    const border = resolve(sources, (item) => child(child(item, "pBdr"), side));
    const style = val(border) ?? "none";
    if (!border || style === "none" || style === "nil") continue;
    borders[side] = {
      // Word counts border widths in eighths of a point.
      width: (Number(attr(border, "sz")) || 4) / 8,
      color: hexColor(attr(border, "color")) ?? "#000000",
      style: BORDER_STYLES[style] ?? "solid",
      space: Number(attr(border, "space")) || 0,
    };
  }
  if (Object.keys(borders).length) attrs.borders = borders;

  // Each source adds stops to those before it, or clears one of them.
  const stops = new Map<number, TabStop>();
  for (const tab of sources.flatMap((item) => { const tabs = child(item, "tabs"); return tabs ? children(tabs, "tab") : []; })) {
    const pos = twipsToPx(Number(attr(tab, "pos")));
    const kind = val(tab) ?? "left";
    if (kind === "clear") stops.delete(pos);
    else if (kind !== "bar") {
      const leader = TAB_LEADERS[attr(tab, "leader") ?? ""];
      stops.set(pos, { pos, align: kind === "center" ? "center" : ["right", "end", "decimal"].includes(kind) ? "right" : "left", ...(leader ? { leader } : {}) });
    }
  }
  if (stops.size) attrs.tabs = [...stops.values()].sort((a, b) => a.pos - b.pos);
  return attrs;
}

// True when `name` sits between `element` and `stop` (a text box inside another text box).
function hasAncestorBetween(element: Element, stop: Element, name: string): boolean {
  for (let parent = element.parentElement; parent && parent !== stop; parent = parent.parentElement) {
    if (tag(parent) === name) return true;
  }
  return false;
}

function parseTable(element: Element, pkg: Package): JSONContent | undefined {
  // Column widths as percentages of the table, the way the editor's table stores them.
  const fileGrid = children(child(element, "tblGrid") ?? element, "gridCol").map((column) => Number(attr(column, "w")) || 0);
  // Where a cell of some row starts or ends, in columns of the file's grid.
  const edges = new Set([0, fileGrid.length]);
  // Word lays a table out by the widths its cells ask for. The grid is often left over from
  // an earlier shape of the table, so a cell that fills one column says how wide that column is.
  for (const row of tableRows(element)) {
    const rowProperties = child(row, "trPr");
    let column = Number(val(child(rowProperties, "gridBefore"))) || 0;
    const cells = children(row, "tc");
    cells.forEach((cell, index) => {
      const properties = child(cell, "tcPr");
      const span = Number(val(child(properties, "gridSpan"))) || 1;
      const width = child(properties, "tcW");
      if (span === 1 && attr(width, "type") === "dxa" && Number(attr(width, "w")) > 0 && column < fileGrid.length) fileGrid[column] = Number(attr(width, "w"));
      edges.add(column);
      column += span;
      // The last cell of a row reaches the end of the table unless the row says it ends early.
      if (index < cells.length - 1 || val(child(rowProperties, "gridAfter"))) edges.add(Math.min(column, fileGrid.length));
    });
  }
  // The editor's table needs a column for every cell of its widest row, so grid columns that
  // no cell ever stands in alone (Word leaves slivers behind) are joined with their neighbor.
  // The same goes for a column too thin to see (under 2 px).
  const offset = (fileColumn: number) => fileGrid.slice(0, fileColumn).reduce((sum, width) => sum + width, 0);
  const bounds = [...edges]
    .sort((a, b) => a - b)
    .filter((edge, index, all) => index === 0 || (offset(edge) - offset(all[index - 1]!) >= SLIVER && offset(fileGrid.length) - offset(edge) >= SLIVER) || edge === fileGrid.length);
  const at = (fileColumn: number) => bounds.findLastIndex((edge) => edge <= fileColumn);
  const grid = bounds.slice(1).map((end, index) => fileGrid.slice(bounds[index], end).reduce((sum, width) => sum + width, 0));
  const gridTotal = grid.reduce((sum, width) => sum + width, 0);
  // Equal columns are the editor's default and need no sizes.
  const uneven = grid.every(Boolean) && Math.max(...grid) - Math.min(...grid) > gridTotal * 0.005;
  const columnSize = uneven ? grid.map((width) => +((width / gridTotal) * 100).toFixed(2)).join(",") : "";
  // Cells that continue a vertical merge are dropped and counted into the cell that started it.
  const open: (JSONContent | undefined)[] = [];

  // A table has lines when its own settings or its style draw some, or when a cell does.
  const drawn = (borders: Element | undefined) => !!borders && children(borders).some((side) => !["none", "nil"].includes(val(side) ?? "none"));
  const tableProperties = child(element, "tblPr");
  const styleId = val(child(tableProperties, "tblStyle")) ?? pkg.defaultTableStyle;
  const styled = pkg.tableStyles.get(styleId) ?? [];
  const look = pkg.tableLooks.get(styleId);
  const places = tablePlaces(child(tableProperties, "tblLook"), tableRows(element).length, grid.length);
  const tableBorders = resolve([...styled, ...(tableProperties ? [tableProperties] : [])], (item) => child(item, "tblBorders"));
  let borderless = !drawn(tableBorders);
  const isLine = (border: Element | undefined) => !!border && !["none", "nil"].includes(val(border) ?? "none");
  // The color of the first line found. Word's "auto" is black.
  let lineColor: string | undefined;
  const seen = (border: Element | undefined) => {
    if (isLine(border)) lineColor ??= hexColor(attr(border, "color")) ?? "#000000";
    return isLine(border);
  };
  const rowCount = tableRows(element).length;
  // The sides a cell has no line on: its own setting, else what the table says for that place.
  // shortcut: a cell that says "no line" loses to a neighbor whose line comes from the table.
  const missingLines = (own: Element | undefined, row: number, column: number, span: number) => {
    const inherited = { t: row === 0 ? "top" : "insideH", b: row === rowCount - 1 ? "bottom" : "insideH", l: column === 0 ? "left" : "insideV", r: column + span >= grid.length ? "right" : "insideV" };
    const names = { t: ["top"], b: ["bottom"], l: ["left", "start"], r: ["right", "end"] };
    return (["t", "r", "b", "l"] as const).filter((side) => !seen(names[side].map((name) => child(own, name)).find(present) ?? child(tableBorders, inherited[side]) ?? (inherited[side] === "left" ? child(tableBorders, "start") : inherited[side] === "right" ? child(tableBorders, "end") : undefined))).join("");
  };

  const emptyCell = (colspan: number): JSONContent => ({
    type: "tableCell",
    attrs: { colspan, rowspan: 1 },
    content: [{ type: "paragraph" }],
  });

  const rows = tableRows(element).map((row, rowIndex) => {
    const rowProperties = child(row, "trPr");
    const isHeader = toggle(rowProperties, "tblHeader") === true;
    const cells: JSONContent[] = [];
    // Word lets a row start late or end early (gridBefore / gridAfter). The editor's table
    // needs every row to fill the grid, so those gaps become empty cells.
    const fileBefore = Number(val(child(rowProperties, "gridBefore"))) || 0;
    const skipBefore = at(fileBefore);
    const skipAfter = grid.length - at(fileGrid.length - (Number(val(child(rowProperties, "gridAfter"))) || 0));
    if (skipBefore) cells.push(emptyCell(skipBefore));
    let column = skipBefore;
    let fileColumn = fileBefore;
    const rowCells = children(row, "tc");
    for (const cell of rowCells) {
      const properties = child(cell, "tcPr");
      fileColumn += Number(val(child(properties, "gridSpan"))) || 1;
      // The last cell takes what is left of a row that ends early without saying so.
      const end = cell === rowCells.at(-1) && !skipAfter ? grid.length : at(Math.min(fileColumn, fileGrid.length));
      const colspan = Math.max(1, end - column);
      const merge = child(properties, "vMerge");
      if (drawn(child(properties, "tcBorders"))) borderless = false;
      const continues = merge && (val(merge) ?? "continue") === "continue";
      const origin = open[column];
      if (continues && origin) {
        origin.attrs!.rowspan += 1;
      } else {
        // What the table style says for this place: the header row, a banded row, the first column...
        const placed = look ? places(rowIndex, column, colspan).flatMap((place) => look.places.get(place) ?? []) : [];
        const outer = pkg.cell;
        pkg.cell = {
          paragraph: [...(look?.paragraph ?? []), ...placed.map((place) => child(place, "pPr")).filter(present)],
          run: [...(look?.run ?? []), ...placed.map((place) => child(place, "rPr")).filter(present)],
        };
        const content = group(blockElements(cell).flatMap((block) => parseBlock(block, pkg)), pkg);
        pkg.cell = outer;
        const shade = (cellProperties: Element | undefined) => {
          const value = attr(child(cellProperties, "shd"), "fill")?.toLowerCase();
          return value && value !== "auto" ? value : undefined;
        };
        // White is the paper: not a color worth keeping.
        const styleFill = resolve(placed.map((place) => child(place, "tcPr")).filter(present), shade);
        const fill = shade(properties) ?? (styleFill === "ffffff" ? undefined : styleFill);
        // The grey of a header cell is the editor's own look, not a chosen color.
        const hasColor = fill && !(isHeader && fill === HEADER_FILL.toLowerCase());
        const noLines = missingLines(child(properties, "tcBorders"), rowIndex, column, colspan);
        const valign = { center: "middle", bottom: "bottom" }[val(child(properties, "vAlign")) ?? ""];
        const node: JSONContent = {
          type: isHeader ? "tableHeader" : "tableCell",
          attrs: { colspan, rowspan: 1, ...(hasColor ? { background: `#${fill}` } : {}), ...(valign ? { valign } : {}), ...(noLines ? { noLines } : {}) },
          content: content.length ? content : [{ type: "paragraph" }],
        };
        cells.push(node);
        for (let offset = 0; offset < colspan; offset++) open[column + offset] = merge ? node : undefined;
      }
      column += colspan;
    }
    if (skipAfter) cells.push(emptyCell(skipAfter));
    return { type: "tableRow", content: cells };
  });
  const filled = rows.filter((row) => row.content.length > 0);
  if (borderless) found(pkg, "edit", "Tables without lines, shown with faint guide lines");
  // A table without any line needs no word about each cell.
  if (borderless) for (const row of filled) for (const cell of row.content) delete cell.attrs!.noLines;
  const ownLook = !lineColor || lineColor === `#${TABLE_LINE.toLowerCase()}`;
  const attrs = { columnSize, ...(borderless ? { borderless } : ownLook ? {} : { lineColor }), ...tableWidth(tableProperties, gridTotal, pkg) };
  return filled.length ? { type: "table", attrs, content: filled } : undefined;
}

// A table narrower than the text column, and the side it stands on.
function tableWidth(properties: Element | undefined, gridTotal: number, pkg: Package): { width?: number; align?: string } {
  // shortcut: a table inside a cell fills the cell (its width is not known here).
  if (pkg.tableDepth > 1) return {};
  const preferred = child(properties, "tblW");
  const amount = parseFloat(attr(preferred, "w") ?? "") || 0;
  const column = pkg.column.width * TWIPS_PER_PX;
  const type = attr(preferred, "type");
  // Percent comes as "70%" or in fiftieths of a percent, a length in twips. "auto": as wide as its columns.
  const percent = type === "pct" ? (attr(preferred, "w")?.endsWith("%") ? amount : amount / 50) : column ? ((type === "dxa" && amount ? amount : gridTotal) / column) * 100 : 0;
  const width = percent > 5 && percent < 97 ? Math.round(percent) : undefined;
  const align = { center: "center", right: "right", end: "right" }[val(child(properties, "jc")) ?? ""];
  return { ...(width ? { width } : {}), ...(width && align ? { align } : {}) };
}

// Which looks of a table style apply to a cell, the weakest first: bands, then first and last
// column, then first and last row. <w:tblLook> switches them on, as attributes or as bits.
function tablePlaces(tableLook: Element | undefined, rowCount: number, columnCount: number) {
  const bits = parseInt(val(tableLook) ?? "", 16) || 0;
  const on = (name: string, bit: number) => (attr(tableLook, name) !== undefined ? ["1", "true"].includes(attr(tableLook, name)!) : (bits & bit) !== 0);
  const firstRow = on("firstRow", 0x20);
  const lastRow = on("lastRow", 0x40);
  const firstColumn = on("firstColumn", 0x80);
  const lastColumn = on("lastColumn", 0x100);
  const rowBands = !on("noHBand", 0x200);
  const columnBands = !on("noVBand", 0x400);
  return (row: number, column: number, span: number): string[] => {
    const result: string[] = [];
    // Bands are counted from the first row and column that is not a header.
    if (columnBands) result.push((column - (firstColumn ? 1 : 0)) % 2 === 0 ? "band1Vert" : "band2Vert");
    if (rowBands) result.push((row - (firstRow ? 1 : 0)) % 2 === 0 ? "band1Horz" : "band2Horz");
    if (firstColumn && column === 0) result.push("firstCol");
    if (lastColumn && column + span >= columnCount) result.push("lastCol");
    if (firstRow && row === 0) result.push("firstRow");
    if (lastRow && row === rowCount - 1) result.push("lastRow");
    return result;
  };
}

// Rows of a table, also when Word wrapped them in a content control or custom XML.
function tableRows(table: Element): Element[] {
  return children(table).flatMap((element) => {
    if (tag(element) === "tr") return [element];
    if (tag(element) === "sdt") return tableRows(child(element, "sdtContent") ?? element);
    return tag(element) === "customXml" ? tableRows(element) : [];
  });
}

// Turns the flat paragraph stream into nested lists, blockquotes and code blocks.
function group(parsed: Parsed[], pkg: Package): JSONContent[] {
  const output: JSONContent[] = [];
  // Open lists, outermost first.
  let lists: { node: JSONContent; level: number; type: string | null }[] = [];

  for (const item of parsed) {
    if (!item.list) lists = [];
    const previous = output.at(-1);

    if (item.list) {
      const level = Math.min(item.list.level, lists.length);
      lists = lists.filter((open) => open.level <= level);
      let current = lists.at(-1);
      if (current && current.level === level && current.type !== item.list.type) {
        lists.pop();
        current = undefined;
      }
      if (!current || current.level < level) {
        const { type } = item.list;
        // The editor already numbers 1. a. i. by depth: only keep a format that differs from that.
        const automatic = ["1", "a", "i"][level % 3];
        // A list that comes back after other text goes on counting, like in Word.
        const start = (pkg.listCounters.get(counter(item.list)) ?? (pkg.listStarts.get(item.list.numId)?.get(item.list.level) ?? 1) - 1) + 1;
        const node: JSONContent = !type
          ? { type: "bulletList", content: [] }
          : { type: "orderedList", attrs: { ...(type === automatic ? {} : { type }), ...(start === 1 ? {} : { start }) }, content: [] };
        const parentItem = lists.at(-1)?.node.content?.at(-1);
        if (parentItem) parentItem.content!.push(node);
        else output.push(node);
        current = { node, level, type };
        lists.push(current);
      }
      // List items hold plain paragraphs: a heading inside a list keeps its text only.
      const paragraph = { ...item.node, type: "paragraph", attrs: { ...item.node.attrs, level: undefined } };
      const { markSize, markFont } = (item.node.attrs ?? {}) as { markSize?: number; markFont?: string };
      current.node.content!.push({ type: "listItem", ...(markSize || markFont ? { attrs: { markSize, markFont } } : {}), content: [paragraph] });
      const first = pkg.listStarts.get(item.list.numId)?.get(item.list.level) ?? 1;
      pkg.listCounters.set(counter(item.list), (pkg.listCounters.get(counter(item.list)) ?? first - 1) + 1);
      // A new item starts the numbering of the levels below it again.
      for (let deeper = item.list.level + 1; deeper < 9; deeper++) pkg.listCounters.delete(`${item.list.numId}:${deeper}`);
    } else if (item.kind === "quote") {
      if (previous?.type === "blockquote") previous.content!.push(item.node);
      else output.push({ type: "blockquote", content: [item.node] });
    } else if (item.kind === "code" && previous?.type === "codeBlock") {
      const before = previous.content?.[0]?.text ?? "";
      const text = `${before}\n${item.node.content?.[0]?.text ?? ""}`;
      previous.content = [{ type: "text", text }];
    } else {
      output.push(item.node);
    }
  }
  return output;
}

const counter = (list: { numId: string; level: number }) => `${list.numId}:${list.level}`;

// ---------------------------------------------------------------- inline content

// Returns text, hardBreak and image nodes. A { type: "pageBreak" } marker may appear
// in between, the caller splits the paragraph there.
function parseInlines(parent: Element, pkg: Package, marks: Mark[]): JSONContent[] {
  const output: JSONContent[] = [];
  // Complex fields (page numbers, TOC entries, links) keep a cached result between "separate"
  // and "end". The instruction in front of it must not show up as text: it is collected here,
  // and when it is a HYPERLINK the result becomes a link.
  let instruction: string | null = null;
  let fieldLink: Mark | undefined;
  const linked = (link: Mark | undefined) => (link && !marks.some((mark) => mark.type === "link") ? [...marks, link] : marks);

  for (const element of children(parent)) {
    switch (tag(element)) {
      case "r": {
        const fieldChar = attr(child(element, "fldChar"), "fldCharType");
        if (fieldChar === "begin") instruction = "";
        else if (fieldChar === "separate") {
          fieldLink = hyperlinkField(instruction ?? "");
          instruction = null;
        } else if (fieldChar === "end") {
          fieldLink = undefined;
          instruction = null;
        }
        if (instruction === null) output.push(...parseRun(element, pkg, linked(fieldLink)));
        else instruction += children(element, "instrText").map((item) => item.textContent ?? "").join("");
        break;
      }
      case "hyperlink": {
        // To another file or site, to a bookmark in this document, or to a place in another file.
        const target = pkg.relationships.get(attr(element, "id") ?? "");
        const anchor = attr(element, "anchor");
        const href = target || anchor ? `${target ?? ""}${anchor ? `#${anchor}` : ""}` : undefined;
        output.push(...parseInlines(element, pkg, linked(href ? { type: "link", attrs: { href } } : undefined)));
        break;
      }
      case "fldSimple":
        output.push(...parseInlines(element, pkg, linked(hyperlinkField(attr(element, "instr") ?? ""))));
        break;
      case "bookmarkStart": {
        const name = attr(element, "name") ?? "";
        // "_GoBack" is where the cursor last was, Word's own note to itself.
        if (name && name !== "_GoBack") pkg.openBookmarks.set(attr(element, "id") ?? "", { name, used: false });
        break;
      }
      case "bookmarkEnd": {
        const bookmark = pkg.openBookmarks.get(attr(element, "id") ?? "");
        if (bookmark && !bookmark.used) pkg.pendingBookmarks.push(bookmark.name);
        pkg.openBookmarks.delete(attr(element, "id") ?? "");
        break;
      }
      // Tracked changes. Moved text is a deletion where it was and an insertion where it went.
      case "ins":
      case "moveTo":
      case "del":
      case "moveFrom": {
        const type = tag(element) === "ins" || tag(element) === "moveTo" ? "insertion" : "deletion";
        found(pkg, "edit", "Tracked changes");
        output.push(...parseInlines(element, pkg, [...marks, { type, attrs: { author: attr(element, "author") ?? "", date: attr(element, "date") ?? "" } }]));
        break;
      }
      case "commentRangeStart":
        if (pkg.comments.has(attr(element, "id") ?? "")) found(pkg, "edit", "Comments");
        pkg.openComments.add(attr(element, "id") ?? "");
        break;
      case "commentRangeEnd":
        pkg.openComments.delete(attr(element, "id") ?? "");
        break;
      case "oMath":
      case "oMathPara":
        found(pkg, "kept", "Equations");
        output.push({ type: "math", attrs: { omml: outerXml(element) } });
        break;
      // Wrappers whose content is ordinary runs.
      case "smartTag":
      case "sdtContent":
      case "sdt":
        output.push(...parseInlines(element, pkg, marks));
        break;
    }
  }
  return output;
}

function parseRun(run: Element, pkg: Package, inherited: Mark[]): JSONContent[] {
  const isLink = inherited.some((mark) => mark.type === "link");
  const own = runMarks(run, pkg, isLink);
  if (!own) return []; // hidden text
  const comments = [...pkg.openComments].flatMap((id) => {
    const comment = pkg.comments.get(id);
    return comment ? [{ type: "comment", attrs: { id, ...comment } }] : [];
  });
  // Only text can carry a bookmark: a run without any leaves it waiting.
  const hasText = children(run).some((element) => ["t", "delText", "tab", "sym"].includes(tag(element)));
  const bookmarks = hasText ? [...[...pkg.openBookmarks.values()].map((bookmark) => ((bookmark.used = true), bookmark.name)), ...pkg.pendingBookmarks.splice(0)] : [];
  const marks = [...inherited, ...comments, ...bookmarks.map((name) => ({ type: "bookmark", attrs: { name } })), ...own];
  const output: JSONContent[] = [];
  const text = (value: string) => {
    if (!value) return;
    const last = output.at(-1);
    if (last?.type === "text") last.text += value;
    else output.push({ type: "text", text: value, ...(marks.length ? { marks } : {}) });
  };

  for (const element of children(run)) {
    switch (tag(element)) {
      case "t":
      case "delText":
        text(element.textContent ?? "");
        break;
      case "tab":
      case "ptab":
        text("\t");
        break;
      case "softHyphen":
        text("\u00ad");
        break;
      case "sym":
        // A character picked from a symbol font, the run names the font.
        text(String.fromCodePoint(parseInt(attr(element, "char") ?? "", 16) || 0x25a1));
        break;
      case "noBreakHyphen":
        text("‑");
        break;
      case "br":
      case "cr":
        if (attr(element, "type") === "page") output.push({ type: "pageBreak" });
        else output.push({ type: "hardBreak" });
        break;
      case "footnoteReference":
      case "endnoteReference": {
        const kind = tag(element) === "footnoteReference" ? "footnote" : "endnote";
        const text = (kind === "footnote" ? pkg.footnotes : pkg.endnotes).get(attr(element, "id") ?? "") ?? "";
        output.push({ type: "note", attrs: { kind, text } });
        break;
      }
      case "drawing":
      case "pict":
      case "object":
      case "AlternateContent": {
        const node = (tag(element) === "AlternateContent" ? undefined : parseImage(element, pkg)) ?? parseObject(element, pkg);
        if (node) output.push(node);
        break;
      }
    }
  }
  return output;
}

// The link of a field instruction like: HYPERLINK "https://example.com" \l "part" \o "tip".
// \l names a bookmark, alone for a place in this document.
function hyperlinkField(instruction: string): Mark | undefined {
  const rest = instruction.match(/^\s*HYPERLINK\b(.*)$/is)?.[1];
  if (rest === undefined) return undefined;
  const anchor = rest.match(/\\l\s+"([^"]*)"/)?.[1];
  const address = rest.replace(/\\[a-z]\s+"[^"]*"/gi, "").match(/"([^"]*)"/)?.[1] ?? "";
  const href = `${address}${anchor ? `#${anchor}` : ""}`;
  return href ? { type: "link", attrs: { href } } : undefined;
}

const TAB_LEADERS: Record<string, TabStop["leader"]> = { dot: "dot", middleDot: "dot", hyphen: "hyphen", underscore: "underscore", heavy: "underscore" };

// Word's line kinds as the ones CSS can draw.
const BORDER_STYLES: Record<string, ParagraphBorder["style"]> = {
  double: "double", dotted: "dotted", dashed: "dashed", dashSmallGap: "dashed", dotDash: "dashed", dotDotDash: "dashed",
};

const TOGGLES = ["bold", "italic", "underline", "strike", "superscript", "subscript"];

// The formatting a list of <w:rPr> gives, later ones on top of earlier ones.
function readRun(sources: Element[], pkg: Package, isLink: boolean) {
  const style: Record<string, string> = {};
  const flags: Record<string, boolean> = {};
  for (const properties of sources) {
    const set = (mark: string, value: boolean | undefined) => {
      if (value !== undefined) flags[mark] = value;
    };
    set("bold", toggle(properties, "b"));
    set("italic", toggle(properties, "i"));
    set("strike", toggle(properties, "strike") ?? toggle(properties, "dstrike"));
    set("hidden", toggle(properties, "vanish"));
    // Links are already underlined and colored by the editor.
    if (!isLink) set("underline", toggle(properties, "u"));

    const position = val(child(properties, "vertAlign"));
    if (position) {
      flags.superscript = position === "superscript";
      flags.subscript = position === "subscript";
    }
    const color = val(child(properties, "color"));
    // "auto" takes back the color a style gave: kept as a word until all sources are merged.
    if (color && !isLink) style.color = color === "auto" ? "auto" : `#${color.toLowerCase()}`;
    const size = Number(val(child(properties, "sz")));
    if (size) style.fontSize = halfPointsToCss(size);
    const fonts = child(properties, "rFonts");
    const themed = attr(fonts, "asciiTheme");
    const font = attr(fonts, "ascii") ?? (themed ? pkg.theme[themed.startsWith("major") ? "major" : "minor"] : undefined);
    if (font) style.fontFamily = font;
    const fill = attr(child(properties, "shd"), "fill");
    if (fill && fill !== "auto") style.backgroundColor = `#${fill.toLowerCase()}`;
    const highlight = HIGHLIGHTS[val(child(properties, "highlight")) ?? ""];
    if (highlight) style.backgroundColor = highlight;
    const caps = toggle(properties, "caps") ? "all" : toggle(properties, "smallCaps") ? "small" : undefined;
    if (caps) style.caps = caps;
    else if (child(properties, "caps") || child(properties, "smallCaps")) delete style.caps;
  }
  return { style, flags };
}

// The marks of a run, or undefined for hidden text.
function runMarks(run: Element, pkg: Package, isLink: boolean): Mark[] | undefined {
  const direct = child(run, "rPr");
  const styleId = val(child(direct, "rStyle")) ?? "";
  // Inline code allows no other formatting next to it.
  if (styleId === STYLE_INLINE_CODE) return [{ type: "code" }];
  if (styleId === STYLE_HEADING_NUMBER) return undefined; // read with its heading

  // What the styles give (document defaults, paragraph style, character style), then the
  // run's own formatting on top.
  const styled = readRun([...pkg.paragraph.run, ...(pkg.runStyles.get(styleId) ?? [])], pkg, isLink);
  const own = readRun(direct ? [direct] : [], pkg, isLink);
  // A style that asks for what the editor shows anyway is not formatting worth keeping.
  const { heading } = pkg.paragraph;
  const look: Record<string, string[]> = {
    fontFamily: [DEFAULT_FONT.toLowerCase(), "carlito"],
    fontSize: [halfPointsToCss(heading ? HEADING_LOOK[heading - 1]!.size : 24)],
    color: ["#222325", "#000000", "auto"],
  };
  for (const [key, plain] of Object.entries(look)) if (plain.includes(styled.style[key]?.toLowerCase() ?? "")) delete styled.style[key];
  if (heading) delete styled.flags.bold;

  const flags = { ...styled.flags, ...own.flags };
  const style = { ...styled.style, ...own.style };
  if (style.color === "auto") delete style.color;
  if (flags.hidden) return undefined;
  const marks: Mark[] = TOGGLES.filter((type) => flags[type]).map((type) => ({ type }));
  if (Object.keys(style).length) marks.push({ type: "textStyle", attrs: style });
  return marks;
}

function parseImage(drawing: Element, pkg: Package): JSONContent | undefined {
  // A picture inside a text box belongs to the box, which is read on its own.
  if (descendants(drawing, "txbxContent").length) return undefined;
  const blip = descendants(drawing, "blip")[0] ?? descendants(drawing, "imagedata")[0];
  const target = pkg.relationships.get(attr(blip, "embed") ?? attr(blip, "id") ?? "");
  const src = target && pkg.images.get(target);
  if (!src) return undefined;
  const extent = descendants(drawing, "extent")[0];
  const width = Math.round(Number(attr(extent, "cx")) / EMU_PER_PX) || null;
  const height = Math.round(Number(attr(extent, "cy")) / EMU_PER_PX) || null;
  return { type: "image", attrs: { src, width, height, ...imageWrap(drawing, width ?? 0, pkg) } };
}

// How the text goes around a floating image (<wp:anchor>), and the side it is on.
// Nothing for an image in the line.
function imageWrap(drawing: Element, width: number, pkg: Package): { wrap?: string; side?: string } {
  const anchor = descendants(drawing, "anchor")[0];
  if (!anchor) return {};
  const wrap = child(anchor, "wrapSquare")
    ? "square"
    : child(anchor, "wrapTight") || child(anchor, "wrapThrough")
      ? "tight"
      : child(anchor, "wrapTopAndBottom")
        ? "topBottom"
        : toggle(anchor, "behindDoc") || ["1", "true"].includes(attr(anchor, "behindDoc") ?? "")
          ? "behind"
          : "front";

  const position = child(anchor, "positionH");
  const named = child(position, "align")?.textContent ?? "";
  if (["left", "center", "right"].includes(named)) return { wrap, side: named };
  // Placed by a distance: the third of the text column its middle falls in.
  const fromPage = ["page", "leftMargin"].includes(attr(position, "relativeFrom") ?? "");
  const left = Number(child(position, "posOffset")?.textContent) / EMU_PER_PX - (fromPage ? pkg.column.left : 0);
  const middle = (left + width / 2) / (pkg.column.width || 1);
  return { wrap, side: middle > 2 / 3 ? "right" : middle > 1 / 3 && wrap !== "square" && wrap !== "tight" ? "center" : "left" };
}

// ---------------------------------------------------------------- kept objects

const OBJECT_LABELS: Record<WordObjectKind, string> = {
  chart: "Charts",
  diagram: "SmartArt",
  shape: "Shapes",
  object: "Embedded objects",
  picture: "Pictures in a format browsers cannot show",
};

// A chart, SmartArt, shape or embedded object: kept as the XML it is. Its files are added
// by fillObject once the text is read.
function parseObject(element: Element, pkg: Package): JSONContent | undefined {
  // The text of a text box is read by parseParagraph. Keeping the box too would show it twice.
  if (descendants(element, "txbxContent").length) return undefined;
  const uri = attr(descendants(element, "graphicData")[0], "uri") ?? "";
  const kind: WordObjectKind = uri.endsWith("/chart")
    ? "chart"
    : uri.endsWith("/diagram")
      ? "diagram"
      : tag(element) === "object"
        ? "object"
        : descendants(element, "blip").length || descendants(element, "imagedata").length
          ? "picture"
          : "shape";
  found(pkg, "kept", OBJECT_LABELS[kind]);

  const extent = descendants(element, "extent")[0];
  const shape = descendants(element, "shape")[0];
  const width = Math.round(Number(attr(extent, "cx")) / EMU_PER_PX) || vmlLength(shape, "width") || 240;
  const height = Math.round(Number(attr(extent, "cy")) / EMU_PER_PX) || vmlLength(shape, "height") || 120;

  const node: JSONContent = { type: "wordObject", attrs: { kind, xml: "", relations: [], parts: [], preview: "", width, height } };
  pkg.objects.push({ node, element });
  return node;
}

// "word/charts/" + "../embeddings/a.xlsx" -> "word/embeddings/a.xlsx"
function resolvePath(folder: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const path: string[] = [];
  for (const piece of `${folder}${target}`.split("/")) {
    if (piece === "..") path.pop();
    else if (piece && piece !== ".") path.push(piece);
  }
  return path.join("/");
}

const relsPath = (path: string) => path.replace(/([^/]+)$/, "_rels/$1.rels");

// Adds what the object needs to be written back: its XML with the relationship ids renamed
// to k0, k1... (ids are only unique inside one file), those relationships, and every file
// they lead to. Also draws the picture shown in the editor.
async function fillObject(node: JSONContent, element: Element, pkg: Package) {
  const attrs = node.attrs!;
  const relations: KeptRelation[] = [];
  const parts = new Map<string, KeptPart>();

  const addPart = async (path: string): Promise<void> => {
    const file = pkg.zip.file(path);
    if (!file || parts.has(path)) return;
    parts.set(path, { path, type: pkg.contentType(path), data: await file.async("base64") });
    const rels = pkg.zip.file(relsPath(path));
    if (!rels) return;
    parts.set(rels.name, { path: rels.name, type: "", data: await rels.async("base64") });
    const folder = path.slice(0, path.lastIndexOf("/") + 1);
    for (const relation of (await readRelations(pkg.zip, rels.name)).values()) {
      if (!relation.external) await addPart(resolvePath(folder, relation.target));
    }
  };

  const renamed = new Map<string, string>();
  // Relationship attributes: r:id, r:embed, r:link, r:pict, and r:dm, r:lo, r:qs, r:cs of SmartArt.
  attrs.xml = outerXml(element).replace(/(\sr:\w+=")([^"]*)"/g, (whole, name: string, id: string) => {
    const relation = pkg.relations.get(id);
    if (!relation) return whole;
    if (!renamed.has(id)) {
      renamed.set(id, `k${renamed.size}`);
      relations.push({ id: renamed.get(id)!, ...relation });
    }
    return `${name}${renamed.get(id)}"`;
  });
  await Promise.all(relations.filter((relation) => !relation.external).map((relation) => addPart(resolvePath("word/", relation.target))));
  attrs.relations = relations;
  attrs.parts = [...parts.values()];

  const chart = relations.find((relation) => relation.type.endsWith("/chart"));
  const chartXml = chart && (await pkg.zip.file(resolvePath("word/", chart.target))?.async("text"));
  const picture = relations.map((relation) => pkg.images.get(relation.target)).find(Boolean);
  attrs.preview = (chartXml && chartSvg(parseXml(chartXml).documentElement, attrs.width, attrs.height)) || picture || shapeSvg(element, attrs.width, attrs.height) || "";
}

// ---------------------------------------------------------------- package parts

async function readRelations(zip: JSZip, path: string): Promise<Map<string, Relation>> {
  const relations = new Map<string, Relation>();
  const xml = await zip.file(path)?.async("text");
  if (!xml) return relations;
  for (const relationship of descendants(parseXml(xml), "Relationship")) {
    const id = attr(relationship, "Id");
    const target = attr(relationship, "Target");
    if (id && target) relations.set(id, { type: attr(relationship, "Type") ?? "", target, external: attr(relationship, "TargetMode") === "External" });
  }
  return relations;
}

// Content type of a part: its own entry in [Content_Types].xml, else the one of its extension.
async function readContentTypes(zip: JSZip): Promise<(path: string) => string> {
  const xml = await zip.file("[Content_Types].xml")?.async("text");
  const types = new Map<string, string>();
  for (const entry of xml ? children(parseXml(xml).documentElement) : []) {
    const key = attr(entry, "PartName") ?? `.${attr(entry, "Extension")?.toLowerCase()}`;
    types.set(key, attr(entry, "ContentType") ?? "");
  }
  return (path) => types.get(`/${path}`) ?? types.get(`.${path.split(".").pop()?.toLowerCase()}`) ?? "";
}

async function readTheme(zip: JSZip): Promise<Package["theme"]> {
  const path = Object.keys(zip.files).find((name) => /^word\/theme\/[^/]+\.xml$/.test(name));
  const xml = path && (await zip.file(path)?.async("text"));
  if (!xml) return {};
  const root = parseXml(xml);
  const face = (name: string) => attr(child(descendants(root, name)[0], "latin"), "typeface") || undefined;
  return { major: face("majorFont"), minor: face("minorFont") };
}

// Relationship target -> data URL, for every image the browser can show.
async function readImages(zip: JSZip, relationships: Map<string, string>): Promise<Map<string, string>> {
  const images = new Map<string, string>();
  await Promise.all(
    [...new Set(relationships.values())].map(async (target) => {
      const mime = IMAGE_MIME[target.split(".").pop()?.toLowerCase() ?? ""];
      const file = zip.file(target.startsWith("/") ? target.slice(1) : `word/${target}`);
      if (mime && file) images.set(target, `data:${mime};base64,${await file.async("base64")}`);
    }),
  );
  return images;
}

const present = <T>(item: T | undefined): item is T => item !== undefined;

type Styles = Pick<Package, "paragraphStyles" | "runStyles" | "tableStyles" | "tableLooks" | "defaultStyle" | "defaultTableStyle" | "defaults">;

async function readStyles(zip: JSZip): Promise<Styles> {
  const paragraphStyles = new Map<string, ParagraphStyle>();
  const runStyles = new Map<string, Element[]>();
  const tableStyles = new Map<string, Element[]>();
  const tableLooks = new Map<string, TableLook>();
  const xml = await zip.file("word/styles.xml")?.async("text");
  if (!xml) return { paragraphStyles, runStyles, tableStyles, tableLooks, defaultStyle: "", defaultTableStyle: "", defaults: { paragraph: [], run: [] } };
  const root = parseXml(xml);
  const documentDefaults = descendants(root, "docDefaults")[0];
  const defaults = {
    paragraph: [child(child(documentDefaults, "pPrDefault"), "pPr")].filter(present),
    run: [child(child(documentDefaults, "rPrDefault"), "rPr")].filter(present),
  };
  let defaultStyle = "";
  let defaultTableStyle = "";

  const byId = new Map<string, Element>();
  for (const style of descendants(root, "style")) {
    const id = attr(style, "styleId");
    if (!id) continue;
    byId.set(id, style);
    if (!["1", "true"].includes(attr(style, "default") ?? "")) continue;
    if (attr(style, "type") === "paragraph") defaultStyle = id;
    if (attr(style, "type") === "table") defaultTableStyle = id;
  }
  // A style and everything it is based on, base style first.
  const chain = (id: string): Element[] => {
    const result: Element[] = [];
    let style = byId.get(id);
    while (style && !result.includes(style)) {
      result.unshift(style);
      style = byId.get(val(child(style, "basedOn")) ?? "");
    }
    return result;
  };

  for (const [id, style] of byId) {
    const styles = chain(id);
    if (attr(style, "type") === "character") {
      runStyles.set(id, styles.map((item) => child(item, "rPr")).filter(present));
      continue;
    }
    if (attr(style, "type") === "table") {
      tableStyles.set(id, styles.map((item) => child(item, "tblPr")).filter(present));
      const places = new Map<string, Element[]>();
      for (const place of styles.flatMap((item) => children(item, "tblStylePr"))) {
        const type = attr(place, "type") ?? "";
        places.set(type, [...(places.get(type) ?? []), place]);
      }
      tableLooks.set(id, { paragraph: styles.map((item) => child(item, "pPr")).filter(present), run: styles.map((item) => child(item, "rPr")).filter(present), places });
    }
    if (attr(style, "type") !== "paragraph") continue;

    const resolved: ParagraphStyle = {
      paragraph: styles.map((item) => child(item, "pPr")).filter(present),
      run: styles.map((item) => child(item, "rPr")).filter(present),
    };
    for (const item of styles) {
      const name = (val(child(item, "name")) ?? "").toLowerCase();
      const itemId = attr(item, "styleId");
      const properties = child(item, "pPr");
      const heading = name.match(/^heading (\d)$/);
      const outline = val(child(properties, "outlineLvl"));
      if (heading) resolved.heading = Math.min(Number(heading[1]), 6);
      else if (name === "title") resolved.heading = 1;
      else if (outline !== undefined && Number(outline) < 6) resolved.heading = Number(outline) + 1;

      if (itemId === STYLE_CODE) resolved.kind = "code";
      else if (itemId === STYLE_RULE) resolved.kind = "rule";
      else if (itemId === STYLE_QUOTE || name === "quote" || name === "intense quote") resolved.kind = "quote";

      const numbering = child(properties, "numPr");
      const numId = val(child(numbering, "numId"));
      if (numId) resolved.list = { numId, level: Number(val(child(numbering, "ilvl")) ?? 0) };
    }
    paragraphStyles.set(id, resolved);
  }
  return { paragraphStyles, runStyles, tableStyles, tableLooks, defaultStyle, defaultTableStyle, defaults };
}

const LIST_TYPES: Record<string, string | null> = {
  bullet: null, none: null, lowerLetter: "a", upperLetter: "A", lowerRoman: "i", upperRoman: "I",
};

// Text of each footnote or endnote by id, one line per paragraph.
async function readNotes(zip: JSZip, path: string, tag: string): Promise<Map<string, string>> {
  const notes = new Map<string, string>();
  const xml = await zip.file(path)?.async("text");
  if (!xml) return notes;
  for (const note of descendants(parseXml(xml), tag)) {
    // Word stores the separator lines between text and notes as notes too.
    if (attr(note, "type")?.toLowerCase().includes("separator")) continue;
    notes.set(attr(note, "id") ?? "", noteText(note));
  }
  return notes;
}

// The plain text of a note or comment, one line per paragraph.
const noteText = (note: Element) =>
  descendants(note, "p")
    .map((paragraph) => descendants(paragraph, "t").map((text) => text.textContent ?? "").join(""))
    .join("\n")
    .trim();

async function readNumbering(zip: JSZip): Promise<Pick<Package, "listTypes" | "listStarts" | "listLabels">> {
  const listTypes: Package["listTypes"] = new Map();
  const listStarts: Package["listStarts"] = new Map();
  const listLabels: Package["listLabels"] = new Map();
  const xml = await zip.file("word/numbering.xml")?.async("text");
  if (!xml) return { listTypes, listStarts, listLabels };
  const root = parseXml(xml);

  const abstracts = new Map<string, { types: Map<number, string | null>; starts: Map<number, number>; labels: Map<number, { text: string; format: string }> }>();
  for (const abstract of descendants(root, "abstractNum")) {
    const types = new Map<number, string | null>();
    const starts = new Map<number, number>();
    const labels = new Map<number, { text: string; format: string }>();
    for (const level of children(abstract, "lvl")) {
      const format = val(child(level, "numFmt")) ?? "decimal";
      types.set(Number(attr(level, "ilvl")), format in LIST_TYPES ? LIST_TYPES[format]! : "1");
      starts.set(Number(attr(level, "ilvl")), Number(val(child(level, "start")) ?? 1));
      labels.set(Number(attr(level, "ilvl")), { text: val(child(level, "lvlText")) ?? "", format });
    }
    abstracts.set(attr(abstract, "abstractNumId") ?? "", { types, starts, labels });
  }
  for (const num of descendants(root, "num")) {
    const abstract = abstracts.get(val(child(num, "abstractNumId")) ?? "");
    if (!abstract) continue;
    const id = attr(num, "numId") ?? "";
    // A list may start its levels at another number than its definition says.
    const starts = new Map(abstract.starts);
    for (const override of children(num, "lvlOverride")) {
      const start = val(child(override, "startOverride"));
      if (start !== undefined) starts.set(Number(attr(override, "ilvl")), Number(start));
    }
    listTypes.set(id, abstract.types);
    listStarts.set(id, starts);
    listLabels.set(id, abstract.labels);
  }
  return { listTypes, listStarts, listLabels };
}

// ---------------------------------------------------------------- page setup

async function readPageSetup(body: Element, pkg: Package): Promise<PageSetup> {
  // The last section describes the document as a whole.
  const sections = descendants(body, "sectPr");
  const section = sections.at(-1);
  if (!section) return DEFAULT_PAGE_SETUP;
  if (sections.length > 1) found(pkg, "changed", "Sections, the page setup of the last one is used for every page");
  if (sections.some((item) => Number(attr(child(item, "cols"), "num")) > 1)) found(pkg, "changed", "Text in columns, shown as one column");
  if (sections.some((item) => child(item, "titlePg"))) found(pkg, "changed", "A different first page header, one header is used for every page");
  const setup: PageSetup = { ...DEFAULT_PAGE_SETUP };

  const size = child(section, "pgSz");
  const width = twipsToPx(Number(attr(size, "w")));
  const height = twipsToPx(Number(attr(size, "h")));
  if (width && height) {
    setup.landscape = width > height;
    Object.assign(setup, pageSizeOf(Math.min(width, height), Math.max(width, height)));
  }

  const margin = child(section, "pgMar");
  for (const side of ["Top", "Bottom", "Left", "Right"] as const) {
    const twips = Number(attr(margin, side.toLowerCase()));
    if (Number.isFinite(twips) && attr(margin, side.toLowerCase()) !== undefined) {
      setup[`margin${side}`] = Math.max(0, twipsToPx(twips));
    }
  }

  const edge = async (kind: "header" | "footer") => {
    const references = children(section, `${kind}Reference`);
    const reference = references.find((item) => attr(item, "type") === "default") ?? references[0];
    const target = pkg.relationships.get(attr(reference, "id") ?? "");
    const xml = target && (await pkg.zip.file(`word/${target}`)?.async("text"));
    return xml ? readEdge(parseXml(xml), pkg) : { left: [], center: [], right: [] };
  };
  const [header, footer] = await Promise.all([edge("header"), edge("footer")]);
  return { ...setup, header, footer };
}

// The formatting a header or footer slot can hold.
const EDGE_MARKS = ["bold", "italic", "underline", "strike", "textStyle"];

// A header or footer as three slots. Tabs split a line into left, center and right; a line
// without tabs goes to the slot of its alignment. PAGE and NUMPAGES fields become "{page}"
// and "{total}".
function readEdge(root: Document, pkg: Package): Edge {
  const edge: Edge = { left: [], center: [], right: [] };
  // A slot only takes the formatting written on the text itself.
  pkg.paragraph = { run: [] };
  // Text with the same formatting as the piece before it joins that piece.
  const add = (list: JSONContent[], text: string, marks: Mark[]) => {
    if (!text) return;
    const last = list.at(-1);
    if (last && JSON.stringify(last.marks ?? []) === JSON.stringify(marks)) last.text += text;
    else list.push({ type: "text", text, ...(marks.length ? { marks } : {}) });
  };
  const placeholder = (code: string) => (/NUMPAGES/i.test(code) ? "{total}" : /PAGE/i.test(code) ? "{page}" : "");

  for (const paragraph of descendants(root, "p")) {
    if (hasAncestor(paragraph, "p")) continue; // text box content, read with its outer paragraph
    const segments: JSONContent[][] = [[]];
    let instruction: string | null = null; // field code being read
    let skipResult = false; // cached field result, replaced by the placeholder

    for (const element of descendants(paragraph)) {
      const run = tag(element) === "fldSimple" ? child(element, "r") : element.parentElement;
      const marks = run && tag(run) === "r" ? (runMarks(run, pkg, false) ?? []).filter((mark) => EDGE_MARKS.includes(mark.type)) : [];
      const text = (value: string) => add(segments.at(-1)!, value, marks);
      switch (tag(element)) {
        case "fldSimple":
          text(placeholder(attr(element, "instr") ?? ""));
          break;
        case "fldChar": {
          const type = attr(element, "fldCharType");
          if (type === "begin") instruction = "";
          else if (type === "separate" || type === "end") {
            if (instruction !== null) text(placeholder(instruction));
            instruction = null;
            skipResult = type === "separate";
          }
          break;
        }
        case "instrText":
          if (instruction !== null) instruction += element.textContent ?? "";
          break;
        case "t":
          if (!skipResult && !hasAncestor(element, "fldSimple")) text(element.textContent ?? "");
          break;
        case "tab":
        case "ptab":
          if (element.parentElement && tag(element.parentElement) === "r") segments.push([]);
          break;
      }
    }

    const align = ALIGNMENTS[val(child(child(paragraph, "pPr"), "jc")) ?? ""];
    segments.forEach((segment, index) => {
      const first = segment[0];
      const last = segment.at(-1);
      if (first) first.text = first.text!.trimStart();
      if (last) last.text = last.text!.trimEnd();
      const slot =
        segments.length === 1
          ? align === "center" || align === "right" ? align : "left"
          : index === 0 ? "left" : index === segments.length - 1 ? "right" : "center";
      for (const node of segment.filter((node) => node.text)) {
        // A second line or a second middle part is joined on with a space.
        if (node === segment.find((item) => item.text) && edge[slot].length > 0) add(edge[slot], " ", []);
        add(edge[slot], node.text!, node.marks ?? []);
      }
    });
  }
  return edge;
}
