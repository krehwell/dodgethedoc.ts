import type { JSONContent } from "@tiptap/core";
import JSZip from "jszip";
import { DEFAULT_PAGE_SETUP, type Edge, type PageSetup, closestPageSize } from "../editor/pageSetup";
import { HEADER_FILL, STYLE_CODE, STYLE_INLINE_CODE, STYLE_QUOTE, STYLE_RULE } from "./exportDocx";
import { EMU_PER_PX, halfPointsToCss, twipsToPx, wordLineToCss } from "./units";
import { attr, child, children, descendants, hasAncestor, parseXml, tag, toggle, val } from "./xml";

export interface ImportedDocument {
  content: JSONContent;
  pageSetup: PageSetup;
}

type Mark = NonNullable<JSONContent["marks"]>[number];

interface ParagraphStyle {
  heading?: number;
  kind?: "quote" | "code" | "rule";
  align?: string;
  list?: { numId: string; level: number };
}

interface Package {
  zip: JSZip;
  relationships: Map<string, string>;
  images: Map<string, string>;
  paragraphStyles: Map<string, ParagraphStyle>;
  runStyles: Map<string, Element[]>;
  // numId -> level -> <ol type> of that level, or null for a bullet
  listTypes: Map<string, Map<number, string | null>>;
  footnotes: Map<string, string>;
  endnotes: Map<string, string>;
  // How many tables deep the reader is. Past MAX_TABLE_DEPTH a table is read as plain blocks.
  tableDepth: number;
}

const MAX_TABLE_DEPTH = 6;

// A block plus what the list and quote grouping needs to know about it.
interface Parsed {
  node: JSONContent;
  // `type` is the <ol type> ("1", "a", "i", ...), null for a bullet list.
  list?: { level: number; type: string | null };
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

  const relationships = await readRelationships(zip, "word/_rels/document.xml.rels");
  const pkg: Package = {
    zip,
    relationships,
    images: await readImages(zip, relationships),
    ...(await readStyles(zip)),
    listTypes: await readNumbering(zip),
    footnotes: await readNotes(zip, "word/footnotes.xml", "footnote"),
    endnotes: await readNotes(zip, "word/endnotes.xml", "endnote"),
    tableDepth: 0,
  };

  const body = child(parseXml(documentXml).documentElement, "body");
  if (!body) throw new Error("This Word document has no body.");

  const content = group(blockElements(body).flatMap((element) => parseBlock(element, pkg)));
  return {
    content: { type: "doc", content: content.length ? content : [{ type: "paragraph" }] },
    pageSetup: await readPageSetup(body, pkg),
  };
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
  const style = pkg.paragraphStyles.get(val(child(properties, "pStyle")) ?? "") ?? {};

  const attrs: Record<string, unknown> = {};
  const align = ALIGNMENTS[val(child(properties, "jc")) ?? ""] ?? style.align;
  if (align) attrs.textAlign = align;
  const spacing = child(properties, "spacing");
  const line = Number(attr(spacing, "line"));
  if (line && (attr(spacing, "lineRule") ?? "auto") === "auto") attrs.lineHeight = wordLineToCss(line);

  // Direct numbering wins over numbering that comes from the style. numId 0 means "no list".
  const numbering = child(properties, "numPr");
  const numId = numbering ? val(child(numbering, "numId")) : style.list?.numId;
  const level = Number(numbering ? (val(child(numbering, "ilvl")) ?? 0) : (style.list?.level ?? 0));
  const list =
    numId && numId !== "0" && !style.heading
      ? { level, type: pkg.listTypes.get(numId)?.get(level) ?? null }
      : undefined;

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
    if (style.kind === "rule" && content.length === 0) {
      result.push({ node: { type: "horizontalRule" } });
    } else if (style.kind === "code") {
      const text = content.map((node) => node.text ?? (node.type === "hardBreak" ? "\n" : "")).join("");
      result.push({ node: { type: "codeBlock", content: text ? [{ type: "text", text }] : [] }, kind: "code" });
    } else {
      const node: JSONContent = style.heading
        ? { type: "heading", attrs: { ...attrs, level: style.heading } }
        : { type: "paragraph", attrs };
      if (content.length) node.content = content;
      result.push({ node, list, kind: style.kind === "quote" ? "quote" : undefined });
    }
  });
  for (const box of boxes) result.push(...blockElements(box).flatMap((block) => parseBlock(block, pkg)));
  return result;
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
  const grid = children(child(element, "tblGrid") ?? element, "gridCol").map((column) => Number(attr(column, "w")) || 0);
  const gridTotal = grid.reduce((sum, width) => sum + width, 0);
  // Equal columns are the editor's default and need no sizes.
  const uneven = grid.every(Boolean) && Math.max(...grid) - Math.min(...grid) > gridTotal * 0.005;
  const columnSize = uneven ? grid.map((width) => +((width / gridTotal) * 100).toFixed(2)).join(",") : "";
  // Cells that continue a vertical merge are dropped and counted into the cell that started it.
  const open: (JSONContent | undefined)[] = [];

  const emptyCell = (colspan: number): JSONContent => ({
    type: "tableCell",
    attrs: { colspan, rowspan: 1 },
    content: [{ type: "paragraph" }],
  });

  const rows = tableRows(element).map((row) => {
    const rowProperties = child(row, "trPr");
    const isHeader = toggle(rowProperties, "tblHeader") === true;
    const cells: JSONContent[] = [];
    // Word lets a row start late or end early (gridBefore / gridAfter). The editor's table
    // needs every row to fill the grid, so those gaps become empty cells.
    const skipBefore = Number(val(child(rowProperties, "gridBefore"))) || 0;
    const skipAfter = Number(val(child(rowProperties, "gridAfter"))) || 0;
    if (skipBefore) cells.push(emptyCell(skipBefore));
    let column = skipBefore;
    for (const cell of children(row, "tc")) {
      const properties = child(cell, "tcPr");
      const colspan = Number(val(child(properties, "gridSpan"))) || 1;
      const merge = child(properties, "vMerge");
      const continues = merge && (val(merge) ?? "continue") === "continue";
      const origin = open[column];
      if (continues && origin) {
        origin.attrs!.rowspan += 1;
      } else {
        const content = group(blockElements(cell).flatMap((block) => parseBlock(block, pkg)));
        const fill = attr(child(properties, "shd"), "fill")?.toLowerCase();
        // The grey of a header cell is the editor's own look, not a chosen color.
        const hasColor = fill && fill !== "auto" && !(isHeader && fill === HEADER_FILL.toLowerCase());
        const node: JSONContent = {
          type: isHeader ? "tableHeader" : "tableCell",
          attrs: { colspan, rowspan: 1, ...(hasColor ? { background: `#${fill}` } : {}) },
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
  return filled.length ? { type: "table", attrs: { columnSize }, content: filled } : undefined;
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
function group(parsed: Parsed[]): JSONContent[] {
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
        const node: JSONContent = !type
          ? { type: "bulletList", content: [] }
          : { type: "orderedList", attrs: type === automatic ? {} : { type }, content: [] };
        const parentItem = lists.at(-1)?.node.content?.at(-1);
        if (parentItem) parentItem.content!.push(node);
        else output.push(node);
        current = { node, level, type };
        lists.push(current);
      }
      // List items hold plain paragraphs: a heading inside a list keeps its text only.
      const paragraph = { ...item.node, type: "paragraph", attrs: { ...item.node.attrs, level: undefined } };
      current.node.content!.push({ type: "listItem", content: [paragraph] });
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

// ---------------------------------------------------------------- inline content

// Returns text, hardBreak and image nodes. A { type: "pageBreak" } marker may appear
// in between, the caller splits the paragraph there.
function parseInlines(parent: Element, pkg: Package, marks: Mark[]): JSONContent[] {
  const output: JSONContent[] = [];
  // Complex fields (page numbers, TOC entries) keep a cached result between "separate" and "end".
  // The instruction part in front of it must not show up as text.
  let inInstruction = false;

  for (const element of children(parent)) {
    switch (tag(element)) {
      case "r": {
        const fieldChar = attr(child(element, "fldChar"), "fldCharType");
        if (fieldChar === "begin") inInstruction = true;
        else if (fieldChar === "separate" || fieldChar === "end") inInstruction = false;
        if (!inInstruction) output.push(...parseRun(element, pkg, marks));
        break;
      }
      case "hyperlink": {
        const target = pkg.relationships.get(attr(element, "id") ?? "");
        const anchor = attr(element, "anchor");
        const href = target ?? (anchor ? `#${anchor}` : undefined);
        output.push(...parseInlines(element, pkg, href ? [...marks, { type: "link", attrs: { href } }] : marks));
        break;
      }
      // Wrappers whose content is ordinary runs. <w:del> (tracked deletion) is skipped on purpose.
      case "ins":
      case "smartTag":
      case "fldSimple":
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
  const marks = [...inherited, ...runMarks(run, pkg, isLink)];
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
        text(element.textContent ?? "");
        break;
      case "tab":
        text("\t");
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
      case "pict": {
        const image = parseImage(element, pkg);
        if (image) output.push(image);
        break;
      }
    }
  }
  return output;
}

function runMarks(run: Element, pkg: Package, isLink: boolean): Mark[] {
  const direct = child(run, "rPr");
  const styleId = val(child(direct, "rStyle")) ?? "";
  // Inline code allows no other formatting next to it.
  if (styleId === STYLE_INLINE_CODE) return [{ type: "code" }];
  // Character style first, then the run's own formatting on top.
  const sources = [...(pkg.runStyles.get(styleId) ?? []), ...(direct ? [direct] : [])];
  const marks: Mark[] = [];
  const style: Record<string, string> = {};
  const flags: Record<string, boolean> = {};

  for (const properties of sources) {
    const set = (mark: string, value: boolean | undefined) => {
      if (value !== undefined) flags[mark] = value;
    };
    set("bold", toggle(properties, "b"));
    set("italic", toggle(properties, "i"));
    set("strike", toggle(properties, "strike"));
    // Links are already underlined and colored by the editor.
    if (!isLink) set("underline", toggle(properties, "u"));

    const position = val(child(properties, "vertAlign"));
    if (position) {
      flags.superscript = position === "superscript";
      flags.subscript = position === "subscript";
    }
    const color = val(child(properties, "color"));
    if (color && color !== "auto" && !isLink) style.color = `#${color.toLowerCase()}`;
    const size = Number(val(child(properties, "sz")));
    if (size) style.fontSize = halfPointsToCss(size);
    const font = attr(child(properties, "rFonts"), "ascii");
    if (font) style.fontFamily = font;
    const fill = attr(child(properties, "shd"), "fill");
    if (fill && fill !== "auto") style.backgroundColor = `#${fill.toLowerCase()}`;
    const highlight = HIGHLIGHTS[val(child(properties, "highlight")) ?? ""];
    if (highlight) style.backgroundColor = highlight;
  }

  for (const [type, on] of Object.entries(flags)) if (on) marks.push({ type });
  if (Object.keys(style).length) marks.push({ type: "textStyle", attrs: style });
  return marks;
}

function parseImage(drawing: Element, pkg: Package): JSONContent | undefined {
  const blip = descendants(drawing, "blip")[0] ?? descendants(drawing, "imagedata")[0];
  const target = pkg.relationships.get(attr(blip, "embed") ?? attr(blip, "id") ?? "");
  const src = target && pkg.images.get(target);
  if (!src) return undefined;
  const extent = descendants(drawing, "extent")[0];
  const width = Math.round(Number(attr(extent, "cx")) / EMU_PER_PX) || null;
  const height = Math.round(Number(attr(extent, "cy")) / EMU_PER_PX) || null;
  return { type: "image", attrs: { src, width, height } };
}

// ---------------------------------------------------------------- package parts

async function readRelationships(zip: JSZip, path: string): Promise<Map<string, string>> {
  const relationships = new Map<string, string>();
  const xml = await zip.file(path)?.async("text");
  if (!xml) return relationships;
  for (const relationship of descendants(parseXml(xml), "Relationship")) {
    const id = attr(relationship, "Id");
    const target = attr(relationship, "Target");
    if (id && target) relationships.set(id, target);
  }
  return relationships;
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

async function readStyles(zip: JSZip): Promise<Pick<Package, "paragraphStyles" | "runStyles">> {
  const paragraphStyles = new Map<string, ParagraphStyle>();
  const runStyles = new Map<string, Element[]>();
  const xml = await zip.file("word/styles.xml")?.async("text");
  if (!xml) return { paragraphStyles, runStyles };

  const byId = new Map<string, Element>();
  for (const style of descendants(parseXml(xml), "style")) {
    const id = attr(style, "styleId");
    if (id) byId.set(id, style);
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
      runStyles.set(id, styles.map((item) => child(item, "rPr")).filter((item) => !!item));
      continue;
    }
    if (attr(style, "type") !== "paragraph") continue;

    const resolved: ParagraphStyle = {};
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

      const align = ALIGNMENTS[val(child(properties, "jc")) ?? ""];
      if (align) resolved.align = align;
      const numbering = child(properties, "numPr");
      const numId = val(child(numbering, "numId"));
      if (numId) resolved.list = { numId, level: Number(val(child(numbering, "ilvl")) ?? 0) };
    }
    paragraphStyles.set(id, resolved);
  }
  return { paragraphStyles, runStyles };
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
    const lines = descendants(note, "p").map((paragraph) =>
      descendants(paragraph, "t").map((text) => text.textContent ?? "").join(""),
    );
    notes.set(attr(note, "id") ?? "", lines.join("\n").trim());
  }
  return notes;
}

async function readNumbering(zip: JSZip): Promise<Package["listTypes"]> {
  const ordered: Package["listTypes"] = new Map();
  const xml = await zip.file("word/numbering.xml")?.async("text");
  if (!xml) return ordered;
  const root = parseXml(xml);

  const abstracts = new Map<string, Map<number, string | null>>();
  for (const abstract of descendants(root, "abstractNum")) {
    const levels = new Map<number, string | null>();
    for (const level of children(abstract, "lvl")) {
      const format = val(child(level, "numFmt")) ?? "decimal";
      levels.set(Number(attr(level, "ilvl")), format in LIST_TYPES ? LIST_TYPES[format]! : "1");
    }
    abstracts.set(attr(abstract, "abstractNumId") ?? "", levels);
  }
  for (const num of descendants(root, "num")) {
    const levels = abstracts.get(val(child(num, "abstractNumId")) ?? "");
    if (levels) ordered.set(attr(num, "numId") ?? "", levels);
  }
  return ordered;
}

// ---------------------------------------------------------------- page setup

async function readPageSetup(body: Element, pkg: Package): Promise<PageSetup> {
  // The last section describes the document as a whole.
  const section = descendants(body, "sectPr").at(-1);
  if (!section) return DEFAULT_PAGE_SETUP;
  const setup = { ...DEFAULT_PAGE_SETUP };

  const size = child(section, "pgSz");
  const width = twipsToPx(Number(attr(size, "w")));
  const height = twipsToPx(Number(attr(size, "h")));
  if (width && height) {
    setup.landscape = width > height;
    setup.size = closestPageSize(Math.min(width, height), Math.max(width, height));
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
      const marks = run && tag(run) === "r" ? runMarks(run, pkg, false).filter((mark) => EDGE_MARKS.includes(mark.type)) : [];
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
