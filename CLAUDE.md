# dodgethedoc.ts

A Word-like .docx editor that runs fully in the browser. No server: it opens .docx files
from disk, edits them on paged A4/Letter sheets, and saves .docx back to disk.
Built on the free Tiptap v3 editor. Look and toolbar follow Tiptap's "DOCX editor" demo
(https://template.tiptap.dev/docx).

## Run

```
bun install
bun run dev        # http://localhost:5199, hot reload
bun run build      # type check + one self-contained dist/index.html
bun test           # save -> reopen gives the same document
```

`dist/index.html` has scripts, styles and fonts inlined. Double click it (file://) and it
works, nothing to host. In Chrome/Edge "Save" writes back to the opened file; other
browsers download the file instead.

## Deploy

Any static host works. Netlify: `bunx netlify-cli deploy --prod` (settings in `netlify.toml`).

`samples/` has three documents made through the toolbar (lecture notes, essay, cheat sheet)
and `complex-word-file.docx`, built by `src/docx/complexWordFile.ts` (styles and a theme, tracked
changes, a comment, an equation, a chart). Open them after a change to the editor to see that
nothing moved.

## Layout

```
src/
  App.tsx              state: file name, page setup, zoom, theme, sidebar; file actions
  editor/
    extensions.ts      THE list of Tiptap extensions (start here)
    pageSetup.ts       page size, orientation, margins, header/footer (one object, used everywhere)
    edgeExtensions.ts  the small editors for the header/footer slots
    NotesList.tsx      footnotes and endnotes listed and edited at the end of the document
    pagination.ts      page setup -> tiptap-pagination-plus options
    PageBreak.ts       manual page break node
    LineHeight.ts      line spacing as a paragraph attribute
    ParagraphFormat.ts indents, space before/after, background, border lines, text size of a paragraph
    TabStops.ts        Word's tab stops (left, center, right, dot leaders); Caps.ts: all/small caps
    Review.ts          tracked changes (insertion, deletion) and comments as marks, accept/reject
    WordObject.ts      what the editor cannot edit: equations, charts, SmartArt, shapes (kept as XML)
    Note.ts            footnote / endnote inline node
    insertTable.ts     insert a table with the cursor in its first cell
    tableCommands.ts   move, duplicate, sort, clear, color, align a row or column
    CellSelecting.ts   select several cells by dragging
    CellColor.ts       look of a cell: background, text in the middle or at the bottom, sides without a line
    TableBorders.ts    look of a table: no lines (faint guide lines on screen), line color, width, side
    TextBox.ts         Word's text box: a frame with its own blocks in it
    ImageBox.ts        image with corner handles (outline while dragging, applied on release) and Word's text wrap
    Links.ts           links like Word: Ctrl+click follows, Ctrl+K edits, bookmarks to jump to
    TableRowGroups.ts  regroups rows of tables with merged cells (replaces a buggy library plugin)
    KeepStoredMarks.ts font picked on an empty line survives an alignment/spacing change
    RestoreCaret.ts    puts the caret back when the editor is focused without one, keeps it on a click in a page margin
  docx/
    exportDocx.ts      editor JSON -> .docx (docx library)
    importDocx.ts      .docx -> editor JSON (own reader on JSZip + DOMParser)
    xml.ts, units.ts   helpers for the two files above
    omml.ts            Word equation -> MathML, to show it
    drawings.ts        chart and shape -> SVG, to show them
    roundtrip.test.ts  the check: save -> reopen gives the same document
    complex.test.ts    the check for files Word made (complexWordFile.ts builds one)
  files/
    fileStore.ts       open/save on disk (File System Access API, with fallback)
    draft.ts           unsaved document kept in localStorage
    exportOther.ts     save a copy as Markdown, web page, plain text
    printDocument.ts   PDF / print: one window per sheet onto a copy of the pages
  table/TableHandles.tsx  grips above the column and left of the row, with their menus
  ribbon/              the top of the app, laid out like Tiptap's document editor
    Ribbon.tsx         undo/redo, tabs, and the tools of the chosen tab
    HomeTab, InsertTab, LayoutTab, ReviewTab, ViewTab, FileTab, TableTab (only while in a table)
    toolState.ts       what the ribbon and the panel know about the selection
    controls.tsx       button, menu, select, group; options.ts: the choices they offer
    forms.tsx          link form, image picker
  panel/               properties panel on the right
    Panel.tsx          tabs: Selection, Document, Review (+ Word preview from the View tab)
    ReviewPanel.tsx    tracked changes and the list of comments
    SelectionPanel.tsx sections follow the cursor: Image, Text, Table, word count
    DocumentPanel.tsx  page size, orientation, margins; EdgeEditor.tsx: header and footer
  LinkBubble.tsx       card under the link the cursor is in: follow, edit, remove
  StatusPill.tsx       "Page 1 of 5 · 792 words · 100%" and the zoom slider
  OpenReport.tsx       after opening a file: what is in it and what happens to each thing
  styles/              app.css (shell), document.css (inside the pages), fonts.css
```

## Rules for changes

- A new node or mark needs four things: the extension in `editor/extensions.ts`, a case in
  `exportDocx.ts`, a case in `importDocx.ts`, and a line in the `roundtrip.test.ts` document.
- What the editor cannot edit is not dropped: it becomes a `wordObject` (or `math`) node that holds
  the original XML and the files it points to, and `exportDocx.ts` writes both back untouched.
  New kinds of such content go through `parseObject` in `importDocx.ts`.
- Formatting that comes from a Word style is only kept when it differs from the editor's own look
  (`BASE_LINE`, `HEADING_LOOK` in `exportDocx.ts`, which must match `document.css`).
- What a reader of the file should know about goes into the report (`found(...)` in `importDocx.ts`).
- Lengths are CSS px at 96 dpi in the app, converted in `docx/units.ts`. Font sizes are pt.
- Tables must stay on `tiptap-table-plus` (TableKitPlus). The plain Tiptap table breaks the
  pagination (a long table makes dozens of empty pages).
- Do not add a floated or absolutely positioned `::before` to empty paragraphs (the usual
  Tiptap placeholder CSS). The pagination layer styles empty paragraphs as `display: table`.
- Keep the `extensions` array stable across React renders (see App.tsx).
- `window.dodgethedoc` (dev only) exposes `editor`, `importDocx`, `exportDocx` for checks.

## Known limits (`shortcut:` comments mark them in code)

- Footnotes/endnotes are listed at the end of the document, not at the bottom of their page.
  The .docx gets real Word footnotes/endnotes.
- Header/footer: one line with a left, center and right slot of formatted text, same on
  every page, edited in the panel (not on the page). No images.
- Not built yet from Tiptap's document editor, which is the UX reference
  (https://labs.tiptap.dev/document-editor): dragging a table grip to move a row or column, cell margins
  and row height; the Design tab; columns and section breaks; checklist;
  multiple-pages and pageless view.
- Font, size, color, spacing and indents from Word styles and the theme fonts are applied as
  direct formatting on the text. Theme colors without a written value, tints and a non-bold
  heading style are not.
- Paragraphs: "at least" line spacing is read as single. A right indent is not drawn on a
  paragraph with a right tab stop. A paragraph with a hanging indent or a floated image moves
  to the next page as a whole. Decimal and bar tab stops are read as left ones.
- Tracked changes are shown and can be accepted or rejected, but typing is not tracked. Changes
  to formatting, tables and paragraph marks are not read.
- Comments are plain text. Replies show as their own comments, "resolved" is not kept.
- Equations, charts, SmartArt, shapes without text and embedded objects are shown (charts: bar,
  line, area, pie, scatter drawn from the file's numbers; other kinds as a labelled box) and saved
  back as they were. They cannot be edited or made here.
- Text boxes are real boxes (width, fill, line color) but sit in the line of the text: floating
  position and text wrap are not kept. Width and colors have no controls yet, only "Insert".
- Lists: numbers continue and start where Word says. Custom number texts ("(a)", "Step 1") and
  custom bullets are not read. A numbered heading ("CHAPTER 1", "1.1") gets its number as fixed
  text: it does not count on when headings are added or moved here.
- One page setup for the whole document: with several sections the last one is used, columns are
  shown as one column, a different first page or odd/even header is not read.
- Tables: one line color and one line width per table, a cell can leave sides without a line.
  Of a Word table style the fills and text looks are read (header row, banded rows, first
  column), its border lines for single places are not. Cell margins, row heights, "no wrap"
  and a table that text flows around are not read. A table inside a cell fills the cell. The
  table library needs a column for every cell of the widest row, so grid columns under 2 px
  are joined with their neighbor.
- Images: Word's six wrap options with a side (left, center, right). No free dragging: a distance
  from Word becomes the nearest side. Tight looks like Square, Through is read as Tight. Text
  flows beside an image only in the image's own paragraph. Behind / in front start at the top
  of their paragraph.
- Links: web, mail, a bookmark of this document ("#name"), a place in another file ("a.docx#name").
  The screen tip and "open in new window" of a Word link are not kept. Of Word's fields only
  HYPERLINK is read as what it is, other fields keep their last shown text.
- Draft autosave uses localStorage (about 5 MB), so image-heavy drafts are not kept.

## Tiptap Pro packages

`tarballs/` holds the 27 `@tiptap-pro/*` / `@tiptap-cloud/*` packages the registry token
could reach (list in `packages.txt`, token in `.npmrc`). The app does not use them: the
ones that matter for DOCX (pages, import-docx, export-docx) need a paid plan and Tiptap
Cloud. `.npmrc` and `tarballs/` are git-ignored: licensed code and a secret, never push them.
