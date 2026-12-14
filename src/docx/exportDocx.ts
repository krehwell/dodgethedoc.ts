import type { JSONContent } from "@tiptap/core";
import JSZip from "jszip";
import {
  AlignmentType,
  BorderStyle,
  LeaderType,
  CommentRangeEnd,
  CommentRangeStart,
  CommentReference,
  DeletedTextRun,
  EndnoteReferenceRun,
  FootnoteReferenceRun,
  Document,
  ExternalHyperlink,
  Footer,
  Header,
  HeadingLevel,
  HorizontalPositionAlign,
  HorizontalPositionRelativeFrom,
  type ICommentOptions,
  ImageRun,
  InternalHyperlink,
  ImportedXmlComponent,
  InsertedTextRun,
  LevelFormat,
  LineRuleType,
  PageBreak,
  PageNumber,
  PageOrientation,
  Packer,
  Paragraph,
  type IParagraphOptions,
  type IRunOptions,
  type ParagraphChild,
  ShadingType,
  Tab,
  TabStopType,
  Table,
  TableBorders,
  VerticalAlignTable,
  TableCell,
  TableRow,
  TextRun,
  TextWrappingSide,
  TextWrappingType,
  VerticalPositionRelativeFrom,
  WidthType,
  createVmlShape,
} from "docx";
import { type Edge, type PageSetup, pageDimensions } from "../editor/pageSetup";
import { CELL_SIDES } from "../editor/CellColor";
import { BORDER_SIDES, type ParagraphBorders } from "../editor/ParagraphFormat";
import type { TabStop } from "../editor/TabStops";
import { TEXT_BOX_WIDTH } from "../editor/TextBox";
import type { KeptPart, KeptRelation } from "../editor/WordObject";
import {
  DEFAULT_FONT,
  cssColorToHex,
  cssFontSizeToHalfPoints,
  cssLineHeightToWordLine,
  firstFontFamily,
  pxToTwips,
} from "./units";

// Style ids shared with importDocx.ts, so a file we wrote reads back the same.
export const STYLE_QUOTE = "Quote";
export const STYLE_CODE = "Code";
export const STYLE_RULE = "HorizontalRule";
export const STYLE_INLINE_CODE = "InlineCode";
// The number in front of a numbered heading, written as text.
export const STYLE_HEADING_NUMBER = "HeadingNumber";

// The look the editor gives a paragraph that sets nothing, as the file stores it. The reader
// leaves out what equals it. Line spacing is in 240ths of a line, sizes in half-points,
// the space before and after in points. Must match document.css.
export const BASE_LINE = 276;
export const HEADING_LOOK = [
  { size: 36, before: 18, after: 6 },
  { size: 30, before: 16, after: 6 },
  { size: 26, before: 14, after: 6 },
  { size: 24, before: 12, after: 6 },
  { size: 22, before: 12, after: 6 },
  { size: 20, before: 12, after: 6 },
];

// The grey of a header cell that has no color of its own.
export const HEADER_FILL = "F1F3F5";
// The line color of the editor's own tables (--table-border in app.css).
export const TABLE_LINE = "D5D8DC";
const BULLETS = "bullets";
const NUMBERS = "numbers";
// The <ol type> values the editor uses, and their DOCX number formats.
const ORDERED_FORMATS = {
  "1": LevelFormat.DECIMAL,
  a: LevelFormat.LOWER_LETTER,
  A: LevelFormat.UPPER_LETTER,
  i: LevelFormat.LOWER_ROMAN,
  I: LevelFormat.UPPER_ROMAN,
} as const;
type OrderedType = keyof typeof ORDERED_FORMATS;
const LIST_INDENT = 720;
const MONO_FONT = "Courier New";
const HEADINGS = [
  HeadingLevel.HEADING_1,
  HeadingLevel.HEADING_2,
  HeadingLevel.HEADING_3,
  HeadingLevel.HEADING_4,
  HeadingLevel.HEADING_5,
  HeadingLevel.HEADING_6,
];
const ALIGNMENTS = {
  left: AlignmentType.LEFT,
  center: AlignmentType.CENTER,
  right: AlignmentType.RIGHT,
  justify: AlignmentType.JUSTIFIED,
} as const;

interface ImageData {
  data: Uint8Array;
  type: "png" | "jpg" | "gif" | "bmp";
  width: number;
  height: number;
}

interface Context {
  images: Map<string, ImageData>;
  contentWidth: number;
  // Every list numbers on its own, which needs its own numbering instance.
  nextListInstance: number;
  // The numbered list definitions in use, by reference (format and first number).
  listConfigs: Map<string, ReturnType<typeof listLevels>>;
  footnotes: Record<number, { children: Paragraph[] }>;
  endnotes: Record<number, { children: Paragraph[] }>;
  comments: CommentRanges;
  bookmarks: Ranges;
  // Tracked changes need an id that is unique in the file, text boxes too.
  nextChange: number;
  nextTextBox: number;
  // Relationships and files of the kept Word objects, added to the package at the end.
  kept: { objects: number; relations: KeptRelation[]; parts: Map<string, KeptPart> };
}

interface ListPosition {
  reference: string;
  level: number;
  instance: number;
}

export async function exportDocx(content: JSONContent, setup: PageSetup): Promise<Blob> {
  const page = pageDimensions(setup);
  const contentWidth = page.width - setup.marginLeft - setup.marginRight;
  const context: Context = {
    images: await loadImages(content),
    contentWidth,
    nextListInstance: 1,
    listConfigs: new Map(),
    footnotes: {},
    endnotes: {},
    comments: commentRanges(content),
    bookmarks: markRanges(content, "bookmark", "name"),
    nextChange: 1,
    nextTextBox: 1,
    kept: { objects: 0, relations: [], parts: new Map() },
  };
  // Built first: walking the body fills in the notes used below.
  const body = blocks(content.content ?? [], context);

  const document = new Document({
    creator: "dodgethedoc",
    styles: documentStyles(),
    numbering: {
      config: [listLevels(BULLETS), ...context.listConfigs.values()],
    },
    footnotes: context.footnotes,
    endnotes: context.endnotes,
    comments: { children: context.comments.list },
    sections: [
      {
        properties: {
          page: {
            // The library takes the portrait size and turns it for landscape.
            size: {
              width: pxToTwips(Math.min(page.width, page.height)),
              height: pxToTwips(Math.max(page.width, page.height)),
              orientation: setup.landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: {
              top: pxToTwips(setup.marginTop),
              bottom: pxToTwips(setup.marginBottom),
              left: pxToTwips(setup.marginLeft),
              right: pxToTwips(setup.marginRight),
              header: pxToTwips(setup.marginTop / 2),
              footer: pxToTwips(setup.marginBottom / 2),
            },
          },
        },
        headers: { default: new Header({ children: [edgeParagraph(setup.header, contentWidth)] }) },
        footers: { default: new Footer({ children: [edgeParagraph(setup.footer, contentWidth)] }) },
        children: body,
      },
    ],
  });
  const blob = await Packer.toBlob(document);
  return context.kept.relations.length ? addKeptParts(blob, context.kept) : blob;
}

const escapeXml = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

// The docx library only writes what it built itself. The files of kept objects (chart data,
// embedded sheets...) go into the finished package by hand: the files, the document's
// relationships to them, and their content types.
async function addKeptParts(blob: Blob, kept: Context["kept"]): Promise<Blob> {
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  const append = async (path: string, closing: string, entries: string[]) => {
    const text = await zip.file(path)!.async("text");
    zip.file(path, text.replace(closing, entries.join("") + closing));
  };
  for (const part of kept.parts.values()) zip.file(part.path, part.data, { base64: true });
  await append(
    "word/_rels/document.xml.rels",
    "</Relationships>",
    kept.relations.map(
      (relation) =>
        `<Relationship Id="${relation.id}" Type="${escapeXml(relation.type)}" Target="${escapeXml(relation.target)}"${relation.external ? ' TargetMode="External"' : ""}/>`,
    ),
  );
  await append(
    "[Content_Types].xml",
    "</Types>",
    [...kept.parts.values()].filter((part) => part.type).map((part) => `<Override PartName="/${escapeXml(part.path)}" ContentType="${escapeXml(part.type)}"/>`),
  );
  return zip.generateAsync({ type: "blob", mimeType: blob.type });
}

// ---------------------------------------------------------------- blocks

type Block = Paragraph | Table;

function blocks(nodes: JSONContent[], context: Context, extra: IParagraphOptions = {}): Block[] {
  return nodes.flatMap((node) => block(node, context, extra));
}

function block(node: JSONContent, context: Context, extra: IParagraphOptions): Block[] {
  switch (node.type) {
    case "paragraph":
      return [new Paragraph({ ...paragraphProps(node), ...extra, children: inlines(sized(node), context) })];
    case "heading":
      return [
        new Paragraph({
          ...paragraphProps(node),
          ...extra,
          heading: HEADINGS[(node.attrs?.level ?? 1) - 1],
          children: [...(node.attrs?.number ? [new TextRun({ text: `${node.attrs.number} `, style: STYLE_HEADING_NUMBER })] : []), ...inlines(sized(node), context)],
        }),
      ];
    case "bulletList":
    case "orderedList":
      return list(node, context, 0);
    case "blockquote":
      return blocks(node.content ?? [], context, { ...extra, style: STYLE_QUOTE });
    case "codeBlock": {
      const lines = (node.content?.[0]?.text ?? "").split("\n");
      return lines.map((line) => new Paragraph({ ...extra, style: STYLE_CODE, children: [new TextRun(line)] }));
    }
    case "horizontalRule":
      return [new Paragraph({ ...extra, style: STYLE_RULE })];
    case "pageBreak":
      return [new Paragraph({ children: [new PageBreak()] })];
    case "table":
      return [table(node, context)];
    case "textBox":
      return [textBox(node, context)];
    default:
      // Unknown block: keep its text rather than drop it.
      return node.content ? blocks(node.content, context, extra) : [];
  }
}

// The text of a paragraph, each piece with a size: text without one has the size of the paragraph.
function sized(node: JSONContent): JSONContent[] | undefined {
  const size = node.attrs?.markSize;
  if (!size) return node.content;
  return node.content?.map((item) => {
    if (item.type !== "text") return item;
    const marks = item.marks ?? [];
    const style = marks.find((mark) => mark.type === "textStyle");
    if (style?.attrs?.fontSize) return item;
    return { ...item, marks: [...marks.filter((mark) => mark !== style), { type: "textStyle", attrs: { ...style?.attrs, fontSize: `${size}pt` } }] };
  });
}

const TAB_ALIGNS = { left: TabStopType.LEFT, center: TabStopType.CENTER, right: TabStopType.RIGHT } as const;
const TAB_LEADERS = { dot: LeaderType.DOT, hyphen: LeaderType.HYPHEN, underscore: LeaderType.UNDERSCORE } as const;
const BORDER_STYLES = { solid: BorderStyle.SINGLE, double: BorderStyle.DOUBLE, dotted: BorderStyle.DOTTED, dashed: BorderStyle.DASHED } as const;

function paragraphProps(node: JSONContent): IParagraphOptions {
  const attrs = node.attrs ?? {};
  const align = attrs.textAlign as keyof typeof ALIGNMENTS | undefined;
  const lineHeight = attrs.lineHeight as string | undefined;
  const shade = attrs.shade && cssColorToHex(attrs.shade);
  // A line height in points is Word's "exactly", a plain number is a multiple of the line.
  const line = !lineHeight
    ? {}
    : lineHeight.endsWith("pt")
      ? { line: Math.round(parseFloat(lineHeight) * 20), lineRule: LineRuleType.EXACT }
      : { line: cssLineHeightToWordLine(lineHeight) };
  const spacing = {
    ...line,
    ...(typeof attrs.spaceBefore === "number" ? { before: Math.round(attrs.spaceBefore * 20) } : {}),
    ...(typeof attrs.spaceAfter === "number" ? { after: Math.round(attrs.spaceAfter * 20) } : {}),
  };
  const first = Number(attrs.indentFirst) || 0;
  const indent = {
    ...(attrs.indentLeft ? { left: pxToTwips(attrs.indentLeft) } : {}),
    ...(attrs.indentRight ? { right: pxToTwips(attrs.indentRight) } : {}),
    ...(first > 0 ? { firstLine: pxToTwips(first) } : first < 0 ? { hanging: pxToTwips(-first) } : {}),
  };
  const borders = attrs.borders as ParagraphBorders | undefined;
  const border = Object.fromEntries(
    BORDER_SIDES.flatMap((side) => {
      const line = borders?.[side];
      return line ? [[side, { style: BORDER_STYLES[line.style], size: Math.round(line.width * 8), color: cssColorToHex(line.color) ?? "000000", space: line.space }]] : [];
    }),
  );
  const tabStops = ((attrs.tabs as TabStop[] | undefined) ?? []).map((stop) => ({
    type: TAB_ALIGNS[stop.align],
    position: pxToTwips(stop.pos),
    ...(stop.leader ? { leader: TAB_LEADERS[stop.leader] } : {}),
  }));
  return {
    ...(tabStops.length ? { tabStops } : {}),
    ...(attrs.markSize || attrs.markFont ? { run: { ...(attrs.markSize ? { size: Math.round(attrs.markSize * 2) } : {}), ...(attrs.markFont ? { font: attrs.markFont } : {}) } } : {}),
    ...(Object.keys(border).length ? { border } : {}),
    ...(align && ALIGNMENTS[align] ? { alignment: ALIGNMENTS[align] } : {}),
    ...(Object.keys(spacing).length ? { spacing } : {}),
    ...(Object.keys(indent).length ? { indent } : {}),
    ...(shade ? { shading: { type: ShadingType.CLEAR, fill: shade, color: "auto" } } : {}),
  };
}

function list(node: JSONContent, context: Context, level: number): Block[] {
  const position: ListPosition = {
    reference: node.type !== "orderedList" ? BULLETS : orderedReference(node, context),
    level: Math.min(level, 8),
    instance: context.nextListInstance++,
  };
  return (node.content ?? []).flatMap((item) => {
    let numbered = false;
    return (item.content ?? []).flatMap((child) => {
      if (child.type === "bulletList" || child.type === "orderedList") return list(child, context, level + 1);
      // Only the first paragraph of an item carries the bullet or number.
      if (!numbered && (child.type === "paragraph" || child.type === "heading")) {
        numbered = true;
        return block(child, context, { numbering: position });
      }
      return block(child, context, { indent: { left: LIST_INDENT * (position.level + 1) } });
    });
  });
}

// The numbering definition for this list's format and first number, made on first use.
function orderedReference(node: JSONContent, context: Context): string {
  const type = node.attrs?.type in ORDERED_FORMATS ? (node.attrs!.type as OrderedType) : undefined;
  const start = Math.max(1, Number(node.attrs?.start) || 1);
  const reference = [NUMBERS, type, start > 1 ? `from${start}` : undefined].filter(Boolean).join("-");
  if (!context.listConfigs.has(reference)) context.listConfigs.set(reference, listLevels(reference, type, start));
  return reference;
}

const NO_LINE = { style: BorderStyle.NONE, size: 0, color: "auto" };

function table(node: JSONContent, context: Context): Table {
  // The paginated table may wrap rows in row groups: the file only needs the rows.
  const tableRows = (node.content ?? []).flatMap((child) => (child.type === "tableRowGroup" ? (child.content ?? []) : [child]));
  // Column widths are kept on the table as percentages ("25,50,25").
  const columns = String(node.attrs?.columnSize ?? "")
    .split(",")
    .map((percent) => pxToTwips((Number(percent) / 100) * context.contentWidth * ((Number(node.attrs?.width) || 100) / 100)))
    .filter((width) => width > 0);
  const rows = tableRows.map((row) => {
    const cells = row.content ?? [];
    // shortcut: assumes no cell above spans into this row. Word still lays the table out
    // correctly then, only that row's column widths may be a little off.
    let column = 0;
    return new TableRow({
      tableHeader: cells.length > 0 && cells.every((cell) => cell.type === "tableHeader"),
      children: cells.map((cell) => {
        const span = cell.attrs?.colspan ?? 1;
        const width = columns.slice(column, column + span).reduce((sum, value) => sum + value, 0);
        column += span;
        const isHeader = cell.type === "tableHeader";
        return new TableCell({
          columnSpan: cell.attrs?.colspan ?? 1,
          rowSpan: cell.attrs?.rowspan ?? 1,
          ...(width ? { width: { size: pxToTwips(width), type: WidthType.DXA } } : {}),
          ...(cell.attrs?.background
            ? { shading: { type: ShadingType.CLEAR, fill: cssColorToHex(cell.attrs.background), color: "auto" } }
            : isHeader
              ? { shading: { type: ShadingType.CLEAR, fill: HEADER_FILL, color: "auto" } }
              : {}),
          ...(cell.attrs?.valign ? { verticalAlign: cell.attrs.valign === "middle" ? VerticalAlignTable.CENTER : VerticalAlignTable.BOTTOM } : {}),
          ...(cell.attrs?.noLines
            ? { borders: Object.fromEntries([...String(cell.attrs.noLines)].flatMap((side) => (side in CELL_SIDES ? [[CELL_SIDES[side as keyof typeof CELL_SIDES], NO_LINE]] : []))) }
            : {}),
          margins: { top: 60, bottom: 60, left: 108, right: 108 },
          children: blocks(cell.content ?? [{ type: "paragraph" }], context),
        });
      }),
    });
  });
  const line = { style: BorderStyle.SINGLE, size: 4, color: (node.attrs?.lineColor && cssColorToHex(node.attrs.lineColor)) || TABLE_LINE };
  return new Table({
    rows,
    borders: node.attrs?.borderless ? TableBorders.NONE : { top: line, bottom: line, left: line, right: line, insideHorizontal: line, insideVertical: line },
    width: { size: Number(node.attrs?.width) || 100, type: WidthType.PERCENTAGE },
    ...(node.attrs?.align === "center" ? { alignment: AlignmentType.CENTER } : node.attrs?.align === "right" ? { alignment: AlignmentType.RIGHT } : {}),
    ...(columns.length ? { columnWidths: columns } : {}),
  });
}

// A text box, the way Word itself still writes one for older versions: a VML shape that
// holds the paragraphs. It grows with its text.
function textBox(node: JSONContent, context: Context): Paragraph {
  const { width, fill, border } = (node.attrs ?? {}) as { width?: number; fill?: string | null; border?: string | null };
  const fillColor = fill ? cssColorToHex(fill) : undefined;
  const strokeColor = border ? cssColorToHex(border) : undefined;
  const wrap = (name: string, attributes: Record<string, string> | undefined, children: readonly object[]) => {
    const element = new ImportedXmlComponent(name, attributes);
    for (const item of children) element.push(item as ImportedXmlComponent);
    return element;
  };
  const shape = createVmlShape({
    id: `textbox${context.nextTextBox++}`,
    type: "#_x0000_t202",
    style: { width: `${(Number(width) || TEXT_BOX_WIDTH) * 0.75}pt` },
    filled: !!fillColor,
    ...(fillColor ? { fillColor: `#${fillColor}` } : {}),
    stroked: !!strokeColor,
    ...(strokeColor ? { strokeColor: `#${strokeColor}` } : {}),
    children: [wrap("v:textbox", { style: "mso-fit-shape-to-text:t" }, [wrap("w:txbxContent", undefined, blocks(node.content ?? [{ type: "paragraph" }], context))])],
  });
  return new Paragraph({ children: [wrap("w:r", undefined, [wrap("w:pict", undefined, [shape])]) as unknown as ParagraphChild] });
}

// ---------------------------------------------------------------- inline content

function inlines(nodes: JSONContent[] | undefined, context: Context): ParagraphChild[] {
  return (nodes ?? []).flatMap((node): ParagraphChild[] => {
    const marks = node.marks ?? [];
    const link = marks.find((mark) => mark.type === "link")?.attrs?.href as string | undefined;
    const children = inline(node, context);
    // "#name" points to a bookmark of this document. A place in another file ("a.docx#name") is an address.
    const hyperlink = !link || !children.length ? children : link.startsWith("#") ? [new InternalHyperlink({ anchor: decodeURIComponent(link.slice(1)), children })] : [new ExternalHyperlink({ link, children })];
    return [
      ...(context.bookmarks.starts.get(node) ?? []).flatMap((id) => rawXml(`<w:bookmarkStart w:id="${id}" w:name="${escapeXml(context.bookmarks.names[id]!)}"/>`)),
      ...(context.comments.starts.get(node) ?? []).map((id) => new CommentRangeStart(id)),
      ...hyperlink,
      ...(context.comments.ends.get(node) ?? []).flatMap((id) => [new CommentRangeEnd(id), new TextRun({ children: [new CommentReference(id)] })]),
      ...(context.bookmarks.ends.get(node) ?? []).flatMap((id) => rawXml(`<w:bookmarkEnd w:id="${id}"/>`)),
    ];
  });
}

// Comments and bookmarks are marks in the editor and ranges in the file: a start before the
// first text that carries the mark and an end after the last one, also across paragraphs.
// Found up front, because the end is not known while walking.
interface Ranges {
  // The key of each range (comment id, bookmark name) and its mark's attributes, by number in the file.
  names: string[];
  attrs: Record<string, string>[];
  starts: Map<JSONContent, number[]>;
  ends: Map<JSONContent, number[]>;
}

function markRanges(content: JSONContent, type: string, key: string): Ranges {
  const found = new Map<string, { first: JSONContent; last: JSONContent; attrs: Record<string, string> }>();
  const visit = (node: JSONContent) => {
    for (const mark of node.marks ?? []) {
      if (mark.type !== type) continue;
      const name = String(mark.attrs?.[key]);
      const known = found.get(name);
      if (known) known.last = node;
      else found.set(name, { first: node, last: node, attrs: mark.attrs ?? {} });
    }
    node.content?.forEach(visit);
  };
  visit(content);

  const ranges: Ranges = { names: [], attrs: [], starts: new Map(), ends: new Map() };
  const add = (map: Map<JSONContent, number[]>, node: JSONContent, id: number) => map.set(node, [...(map.get(node) ?? []), id]);
  // Numbers from the file are kept (comment ids). Should one not be a number, all are counted anew.
  const numbered = [...found.keys()].every((name) => /^\d+$/.test(name));
  [...found].forEach(([name, { first, last, attrs }], index) => {
    const id = numbered ? Number(name) : index;
    ranges.names[id] = name;
    ranges.attrs[id] = attrs;
    add(ranges.starts, first, id);
    add(ranges.ends, last, id);
  });
  return ranges;
}

interface CommentRanges extends Ranges {
  list: ICommentOptions[];
}

function commentRanges(content: JSONContent): CommentRanges {
  const ranges = markRanges(content, "comment", "id");
  const list = ranges.attrs.flatMap((attrs, id): ICommentOptions[] => {
    if (!attrs) return []; // a number no comment has
    const date = new Date(attrs.date ?? "");
    return [{ id, author: attrs.author, date: Number.isNaN(date.getTime()) ? new Date() : date, children: textParagraphs(attrs.text ?? "") }];
  });
  return { ...ranges, list };
}

const WRAP_TYPES = {
  square: TextWrappingType.SQUARE,
  tight: TextWrappingType.TIGHT,
  topBottom: TextWrappingType.TOP_AND_BOTTOM,
  behind: TextWrappingType.NONE,
  front: TextWrappingType.NONE,
} as const;
const SIDES = { left: HorizontalPositionAlign.LEFT, center: HorizontalPositionAlign.CENTER, right: HorizontalPositionAlign.RIGHT } as const;

// An image that is not in the line floats: at the top of its paragraph, on its side of the
// text column, with the text around it the way `wrap` says.
function imageFloating(node: JSONContent) {
  const wrap = node.attrs?.wrap as keyof typeof WRAP_TYPES | "inline" | undefined;
  if (!wrap || wrap === "inline" || !(wrap in WRAP_TYPES)) return {};
  return {
    floating: {
      horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN, align: SIDES[node.attrs?.side as keyof typeof SIDES] ?? SIDES.left },
      verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 0 },
      wrap: { type: WRAP_TYPES[wrap], side: TextWrappingSide.BOTH_SIDES },
      behindDocument: wrap === "behind",
    },
  };
}

const textParagraphs = (text: string) => text.split("\n").map((line) => new Paragraph({ children: [new TextRun(line)] }));

// A kept Word object goes back as the XML it was read as. Its relationship ids (k0, k1...)
// get a prefix that makes them unique in the file.
function keptObject(node: JSONContent, context: Context): ParagraphChild[] {
  const { xml = "", relations = [], parts = [] } = (node.attrs ?? {}) as { xml?: string; relations?: KeptRelation[]; parts?: KeptPart[] };
  const prefix = `rIdKept${context.kept.objects++}x`;
  const known = new Set(relations.map((relation) => relation.id));
  let complete = xml !== "";
  const renamed = xml.replace(/(\sr:\w+=")(k\d+)"/g, (_, name: string, id: string) => {
    complete &&= known.has(id);
    return `${name}${prefix}${id}"`;
  });
  // An object that lost a file it points to would make Word refuse the whole document.
  if (!complete) return [];
  context.kept.relations.push(...relations.map((relation) => ({ ...relation, id: prefix + relation.id })));
  for (const part of parts) context.kept.parts.set(part.path, part);
  return rawXml(`<w:r>${renamed}</w:r>`);
}

// XML that goes into the file as it is. Broken XML is left out: one bad equation must not
// stop the document from being saved.
function rawXml(xml: string): ParagraphChild[] {
  try {
    return [ImportedXmlComponent.fromXmlString(xml) as unknown as ParagraphChild];
  } catch {
    return [];
  }
}

function inline(node: JSONContent, context: Context): ParagraphChild[] {
  if (node.type === "hardBreak") return [new TextRun({ break: 1 })];
  if (node.type === "math") return node.attrs?.omml ? rawXml(node.attrs.omml) : [];
  if (node.type === "wordObject") return keptObject(node, context);
  if (node.type === "note") {
    const isEndnote = node.attrs?.kind === "endnote";
    const notes = isEndnote ? context.endnotes : context.footnotes;
    const number = Object.keys(notes).length + 1;
    notes[number] = { children: textParagraphs(node.attrs?.text ?? "") };
    return [isEndnote ? new EndnoteReferenceRun(number) : new FootnoteReferenceRun(number)];
  }
  if (node.type === "image") {
    const image = context.images.get(node.attrs?.src);
    if (!image) return [];
    let width = Number(node.attrs?.width) || image.width;
    let height = Number(node.attrs?.height) || Math.round((width / image.width) * image.height);
    if (width > context.contentWidth) {
      height = Math.round((context.contentWidth / width) * height);
      width = context.contentWidth;
    }
    return [new ImageRun({ type: image.type, data: image.data, transformation: { width, height }, ...imageFloating(node) })];
  }
  if (node.type !== "text" || !node.text) return [];
  // Tabs are their own element in DOCX, not a character.
  const parts = node.text.split("\t");
  const children = parts.flatMap((part, index) => [...(index > 0 ? [new Tab()] : []), ...(part ? [part] : [])]);
  const props = runProps(node.marks ?? []);

  const change = node.marks?.find((mark) => mark.type === "insertion" || mark.type === "deletion");
  if (!change) return [new TextRun({ ...props, children })];
  const who = { id: context.nextChange++, author: change.attrs?.author ?? "", date: change.attrs?.date || new Date().toISOString() };
  return [change.type === "insertion" ? new InsertedTextRun({ ...props, children, ...who }) : new DeletedTextRun({ ...props, text: node.text, ...who })];
}

function runProps(marks: NonNullable<JSONContent["marks"]>): IRunOptions {
  const props: Record<string, unknown> = {};
  for (const mark of marks) {
    const attrs = mark.attrs ?? {};
    switch (mark.type) {
      case "bold":
        props.bold = true;
        break;
      case "italic":
        props.italics = true;
        break;
      case "underline":
        props.underline = {};
        break;
      case "strike":
        props.strike = true;
        break;
      case "subscript":
        props.subScript = true;
        break;
      case "superscript":
        props.superScript = true;
        break;
      case "code":
        props.style = STYLE_INLINE_CODE;
        break;
      case "link":
        props.style = "Hyperlink";
        break;
      case "textStyle": {
        const color = attrs.color && cssColorToHex(attrs.color);
        const background = attrs.backgroundColor && cssColorToHex(attrs.backgroundColor);
        const size = attrs.fontSize && cssFontSizeToHalfPoints(attrs.fontSize);
        const font = attrs.fontFamily && firstFontFamily(attrs.fontFamily);
        if (color) props.color = color;
        if (background) props.shading = { type: ShadingType.CLEAR, fill: background, color: "auto" };
        if (size) props.size = size;
        if (font) props.font = font;
        if (attrs.caps === "all") props.allCaps = true;
        if (attrs.caps === "small") props.smallCaps = true;
        break;
      }
    }
  }
  return props as IRunOptions;
}

// ---------------------------------------------------------------- header and footer

// One line: left slot, tab to the middle, center slot, tab to the right margin, right slot.
function edgeParagraph(edge: Edge, contentWidth: number): Paragraph {
  const runs = (nodes: JSONContent[]) =>
    nodes.filter((node) => node.text).map((node) => new TextRun({ ...runProps(node.marks ?? []), children: fields(node.text!) }));
  const tab = () => new TextRun({ children: [new Tab()] });
  return new Paragraph({
    tabStops: [
      { type: TabStopType.CENTER, position: pxToTwips(contentWidth / 2) },
      { type: TabStopType.RIGHT, position: pxToTwips(contentWidth) },
    ],
    children: [...runs(edge.left), tab(), ...runs(edge.center), tab(), ...runs(edge.right)],
  });
}

function fields(text: string) {
  return text
    .split(/(\{page\}|\{total\})/)
    .filter(Boolean)
    .map((part) => (part === "{page}" ? PageNumber.CURRENT : part === "{total}" ? PageNumber.TOTAL_PAGES : part));
}

// ---------------------------------------------------------------- styles and numbering

function documentStyles() {
  const heading = (level: number) => {
    const { size, before, after } = HEADING_LOOK[level - 1]!;
    return { run: { size, bold: true, color: "222325", font: DEFAULT_FONT }, paragraph: { spacing: { before: before * 20, after: after * 20 } } };
  };
  return {
    default: {
      document: {
        run: { font: DEFAULT_FONT, size: 24, color: "222325" },
        paragraph: { spacing: { after: 160, line: BASE_LINE } },
      },
      heading1: heading(1),
      heading2: heading(2),
      heading3: heading(3),
      heading4: heading(4),
      heading5: heading(5),
      heading6: heading(6),
      hyperlink: { run: { color: "2563EB", underline: {} } },
    },
    characterStyles: [
      { id: STYLE_HEADING_NUMBER, name: "Heading Number" },
      {
        id: STYLE_INLINE_CODE,
        name: "Inline Code",
        run: { font: MONO_FONT, shading: { type: ShadingType.CLEAR, fill: "F1F3F5", color: "auto" } },
      },
    ],
    paragraphStyles: [
      {
        id: STYLE_QUOTE,
        name: "Quote",
        basedOn: "Normal",
        paragraph: {
          indent: { left: 240 },
          border: { left: { style: BorderStyle.SINGLE, size: 24, color: "222325", space: 12 } },
        },
      },
      {
        id: STYLE_CODE,
        name: "Code",
        basedOn: "Normal",
        run: { font: MONO_FONT, size: 20 },
        paragraph: { spacing: { after: 0, line: 240 }, shading: { type: ShadingType.CLEAR, fill: "F1F3F5", color: "auto" } },
      },
      {
        id: STYLE_RULE,
        name: "Horizontal Rule",
        basedOn: "Normal",
        paragraph: { border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "C8CACD", space: 1 } } },
      },
    ],
  };
}

// Without `type` the number format changes with depth (1. a. i.), like the editor's CSS.
function listLevels(reference: string, type?: OrderedType, start = 1) {
  const formats = type
    ? [ORDERED_FORMATS[type]]
    : [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN];
  const bullets = ["•", "◦", "▪"];
  return {
    reference,
    levels: Array.from({ length: 9 }, (_, level) => ({
      level,
      format: reference === BULLETS ? LevelFormat.BULLET : formats[level % formats.length]!,
      text: reference === BULLETS ? bullets[level % 3]! : `%${level + 1}.`,
      // A list is written at one level of its definition, so every level may carry the start.
      start,
      alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: LIST_INDENT * (level + 1), hanging: 360 } } },
    })),
  };
}

// ---------------------------------------------------------------- images

const IMAGE_TYPES: Record<string, ImageData["type"]> = {
  "image/png": "png",
  "image/jpeg": "jpg",
  "image/gif": "gif",
  "image/bmp": "bmp",
};

// The picture as something a canvas can draw. An SVG has to go through an <img>: the
// browser's own decoder for files (createImageBitmap) does not take it.
async function readPicture(src: string, blob: Blob): Promise<ImageBitmap | HTMLImageElement> {
  if (!blob.type.includes("svg")) return createImageBitmap(blob);
  const picture = new Image();
  picture.src = src;
  await picture.decode();
  // An SVG without a size of its own would be 0 x 0.
  picture.width ||= 300;
  picture.height ||= 150;
  return picture;
}

// Images are fetched up front because the document tree is built synchronously.
async function loadImages(content: JSONContent): Promise<Map<string, ImageData>> {
  const sources = new Set<string>();
  const visit = (node: JSONContent) => {
    if (node.type === "image" && node.attrs?.src) sources.add(node.attrs.src);
    node.content?.forEach(visit);
  };
  visit(content);

  const images = new Map<string, ImageData>();
  await Promise.all(
    [...sources].map(async (src) => {
      try {
        let blob = await (await fetch(src)).blob();
        const bitmap = await readPicture(src, blob);
        const { width, height } = bitmap;
        // DOCX has no place for webp, svg and the like: redraw those as png.
        if (!IMAGE_TYPES[blob.type]) {
          const canvas = new OffscreenCanvas(width, height);
          canvas.getContext("2d")!.drawImage(bitmap, 0, 0);
          blob = await canvas.convertToBlob({ type: "image/png" });
        }
        images.set(src, {
          data: new Uint8Array(await blob.arrayBuffer()),
          type: IMAGE_TYPES[blob.type] ?? "png",
          width,
          height,
        });
      } catch {
        // An image that cannot be loaded is left out of the file.
      }
    }),
  );
  return images;
}
