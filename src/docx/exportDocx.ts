import type { JSONContent } from "@tiptap/core";
import {
  AlignmentType,
  BorderStyle,
  EndnoteReferenceRun,
  FootnoteReferenceRun,
  Document,
  ExternalHyperlink,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  LevelFormat,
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
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import { type Edge, type PageSetup, pageDimensions } from "../editor/pageSetup";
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

// The grey of a header cell that has no color of its own.
export const HEADER_FILL = "F1F3F5";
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
  // Every ordered list restarts at 1, which needs its own numbering instance.
  nextListInstance: number;
  footnotes: Record<number, { children: Paragraph[] }>;
  endnotes: Record<number, { children: Paragraph[] }>;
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
    footnotes: {},
    endnotes: {},
  };
  // Built first: walking the body fills in the notes used below.
  const body = blocks(content.content ?? [], context);

  const document = new Document({
    creator: "dodgethedoc",
    styles: documentStyles(),
    numbering: {
      config: [
        listLevels(BULLETS),
        listLevels(NUMBERS),
        ...(Object.keys(ORDERED_FORMATS) as OrderedType[]).map((type) => listLevels(`${NUMBERS}-${type}`, type)),
      ],
    },
    footnotes: context.footnotes,
    endnotes: context.endnotes,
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
  return Packer.toBlob(document);
}

// ---------------------------------------------------------------- blocks

type Block = Paragraph | Table;

function blocks(nodes: JSONContent[], context: Context, extra: IParagraphOptions = {}): Block[] {
  return nodes.flatMap((node) => block(node, context, extra));
}

function block(node: JSONContent, context: Context, extra: IParagraphOptions): Block[] {
  switch (node.type) {
    case "paragraph":
      return [new Paragraph({ ...paragraphProps(node), ...extra, children: inlines(node.content, context) })];
    case "heading":
      return [
        new Paragraph({
          ...paragraphProps(node),
          ...extra,
          heading: HEADINGS[(node.attrs?.level ?? 1) - 1],
          children: inlines(node.content, context),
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
    default:
      // Unknown block: keep its text rather than drop it.
      return node.content ? blocks(node.content, context, extra) : [];
  }
}

function paragraphProps(node: JSONContent): IParagraphOptions {
  const align = node.attrs?.textAlign as keyof typeof ALIGNMENTS | undefined;
  const lineHeight = node.attrs?.lineHeight as string | undefined;
  return {
    ...(align && ALIGNMENTS[align] ? { alignment: ALIGNMENTS[align] } : {}),
    ...(lineHeight ? { spacing: { line: cssLineHeightToWordLine(lineHeight) } } : {}),
  };
}

function list(node: JSONContent, context: Context, level: number): Block[] {
  const position: ListPosition = {
    reference: node.type !== "orderedList" ? BULLETS : orderedReference(node.attrs?.type),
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

const orderedReference = (type: unknown) =>
  typeof type === "string" && type in ORDERED_FORMATS ? `${NUMBERS}-${type}` : NUMBERS;

function table(node: JSONContent, context: Context): Table {
  // The paginated table may wrap rows in row groups: the file only needs the rows.
  const tableRows = (node.content ?? []).flatMap((child) => (child.type === "tableRowGroup" ? (child.content ?? []) : [child]));
  // Column widths are kept on the table as percentages ("25,50,25").
  const columns = String(node.attrs?.columnSize ?? "")
    .split(",")
    .map((percent) => pxToTwips((Number(percent) / 100) * context.contentWidth))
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
          margins: { top: 60, bottom: 60, left: 108, right: 108 },
          children: blocks(cell.content ?? [{ type: "paragraph" }], context),
        });
      }),
    });
  });
  return new Table({
    rows,
    width: { size: 100, type: WidthType.PERCENTAGE },
    ...(columns.length ? { columnWidths: columns } : {}),
  });
}

// ---------------------------------------------------------------- inline content

function inlines(nodes: JSONContent[] | undefined, context: Context): ParagraphChild[] {
  return (nodes ?? []).flatMap((node): ParagraphChild[] => {
    const marks = node.marks ?? [];
    const link = marks.find((mark) => mark.type === "link")?.attrs?.href as string | undefined;
    const children = inline(node, context);
    return link && children.length > 0 ? [new ExternalHyperlink({ link, children })] : children;
  });
}

const textParagraphs = (text: string) => text.split("\n").map((line) => new Paragraph({ children: [new TextRun(line)] }));

function inline(node: JSONContent, context: Context): (TextRun | ImageRun)[] {
  if (node.type === "hardBreak") return [new TextRun({ break: 1 })];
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
    return [new ImageRun({ type: image.type, data: image.data, transformation: { width, height } })];
  }
  if (node.type !== "text" || !node.text) return [];
  // Tabs are their own element in DOCX, not a character.
  const parts = node.text.split("\t");
  const children = parts.flatMap((part, index) => [...(index > 0 ? [new Tab()] : []), ...(part ? [part] : [])]);
  return [new TextRun({ ...runProps(node.marks ?? []), children })];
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
  const heading = (size: number, before: number) => ({
    run: { size, bold: true, color: "222325", font: DEFAULT_FONT },
    paragraph: { spacing: { before, after: 120 } },
  });
  return {
    default: {
      document: {
        run: { font: DEFAULT_FONT, size: 24, color: "222325" },
        paragraph: { spacing: { after: 160, line: 276 } },
      },
      heading1: heading(36, 360),
      heading2: heading(30, 320),
      heading3: heading(26, 280),
      heading4: heading(24, 240),
      heading5: heading(22, 240),
      heading6: heading(20, 240),
      hyperlink: { run: { color: "2563EB", underline: {} } },
    },
    characterStyles: [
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
function listLevels(reference: string, type?: OrderedType) {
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
        const bitmap = await createImageBitmap(blob);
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
