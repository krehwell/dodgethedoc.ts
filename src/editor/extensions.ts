import Subscript from "@tiptap/extension-subscript";
import Superscript from "@tiptap/extension-superscript";
import TextAlign from "@tiptap/extension-text-align";
import { TextStyleKit } from "@tiptap/extension-text-style";
import Link from "@tiptap/extension-link";
import StarterKit from "@tiptap/starter-kit";
import { PaginationPlus } from "tiptap-pagination-plus";
import { TableKitPlus } from "tiptap-table-plus";
import type { TablePlusOptions } from "tiptap-table-plus/dist/pagination/types";
import { Caps } from "./Caps";
import { CellColor } from "./CellColor";
import { CellSelecting } from "./CellSelecting";
import { ImageBox } from "./ImageBox";
import { KeepStoredMarks } from "./KeepStoredMarks";
import { LineHeight } from "./LineHeight";
import { Note } from "./Note";
import { NotesList } from "./NotesList";
import { PageBreak } from "./PageBreak";
import { ParagraphFormat } from "./ParagraphFormat";
import { type PageSetup, paginationOptions } from "./pagination";
import { RestoreCaret } from "./RestoreCaret";
import { Review } from "./Review";
import { TableBorders } from "./TableBorders";
import { TableRowGroups } from "./TableRowGroups";
import { TextBox } from "./TextBox";
import { MathNode, WordObject } from "./WordObject";

// Every extension the editor uses, in one place. The DOCX import and export
// (src/docx) must understand each node and mark listed here.
export function createExtensions(pageSetup: PageSetup) {
  return [
    StarterKit.configure({ link: false }),
    // Text typed right after a link stays plain, like in Word (Tiptap's default extends the link).
    Link.extend({ inclusive: false }).configure({ openOnClick: false, autolink: true, defaultProtocol: "https" }),
    // Color, background color (the highlighter), font family, font size.
    // Line height is a block attribute here, see LineHeight.
    TextStyleKit.configure({ lineHeight: false }),
    Caps,
    LineHeight,
    ParagraphFormat,
    TextAlign.configure({ types: ["heading", "paragraph"] }),
    Subscript,
    Superscript,
    ImageBox.configure({ inline: true, allowBase64: true }),
    // The table that knows how to continue on the next page.
    TableKitPlus.configure({ table: { resizable: true, borderColor: "var(--table-border)" } as TablePlusOptions }),
    TableRowGroups,
    CellColor,
    TableBorders,
    TextBox,
    CellSelecting,
    KeepStoredMarks,
    RestoreCaret,
    PageBreak,
    Note,
    NotesList,
    // Tracked changes and comments, equations, and the Word objects kept as they are.
    Review,
    MathNode,
    WordObject,
    PaginationPlus.configure(paginationOptions(pageSetup)),
  ];
}
