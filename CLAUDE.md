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

`samples/` has three documents made through the toolbar (lecture notes, essay, cheat sheet).
Open them after a change to the editor to see that nothing moved.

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
    Note.ts            footnote / endnote inline node
    insertTable.ts     insert a table with the cursor in its first cell
    tableCommands.ts   move, duplicate, sort, clear, color, align a row or column
    CellSelecting.ts   select several cells by dragging; CellColor.ts: cell background
    ImageBox.ts        image with corner handles (outline while dragging, applied on release)
    TableRowGroups.ts  regroups rows of tables with merged cells (replaces a buggy library plugin)
    KeepStoredMarks.ts font picked on an empty line survives an alignment/spacing change
    RestoreCaret.ts    puts the caret back when the editor is focused without one
  docx/
    exportDocx.ts      editor JSON -> .docx (docx library)
    importDocx.ts      .docx -> editor JSON (own reader on JSZip + DOMParser)
    xml.ts, units.ts   helpers for the two files above
    roundtrip.test.ts  the check
  files/
    fileStore.ts       open/save on disk (File System Access API, with fallback)
    draft.ts           unsaved document kept in localStorage
    exportOther.ts     save a copy as Markdown, web page, plain text
    printDocument.ts   PDF / print: one window per sheet onto a copy of the pages
  table/TableHandles.tsx  grips above the column and left of the row, with their menus
  ribbon/              the top of the app, laid out like Tiptap's document editor
    Ribbon.tsx         undo/redo, tabs, and the tools of the chosen tab
    HomeTab, InsertTab, LayoutTab, ViewTab, FileTab, TableTab (only while in a table)
    toolState.ts       what the ribbon and the panel know about the selection
    controls.tsx       button, menu, select, group; options.ts: the choices they offer
    forms.tsx          link form, image picker
  panel/               properties panel on the right
    Panel.tsx          tabs: Selection, Document (+ Word preview from the View tab)
    SelectionPanel.tsx sections follow the cursor: Image, Text, Table, word count
    DocumentPanel.tsx  page size, orientation, margins; EdgeEditor.tsx: header and footer
  StatusPill.tsx       "Page 1 of 5 · 792 words · 100%" and the zoom slider
  styles/              app.css (shell), document.css (inside the pages), fonts.css
```

## Rules for changes

- A new node or mark needs four things: the extension in `editor/extensions.ts`, a case in
  `exportDocx.ts`, a case in `importDocx.ts`, and a line in the `roundtrip.test.ts` document.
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
  and row height; text wrap around images; the Design tab; columns and section breaks; checklist; paragraph
  indent outside lists; multiple-pages and pageless view.
- Import keeps direct formatting and character styles. Font/size/color that come only from
  a paragraph style or the document theme are not applied (headings use the editor's look).
- Tables with vertically merged cells use equal column widths.
- Not read from Word files: comments, tracked changes (deletions are dropped, insertions kept as
  text), text boxes, shapes, charts, equations, multi-column sections, list restart numbers.
- Draft autosave uses localStorage (about 5 MB), so image-heavy drafts are not kept.

## Tiptap Pro packages

`tarballs/` holds the 27 `@tiptap-pro/*` / `@tiptap-cloud/*` packages the registry token
could reach (list in `packages.txt`, token in `.npmrc`). The app does not use them: the
ones that matter for DOCX (pages, import-docx, export-docx) need a paid plan and Tiptap
Cloud. `.npmrc` and `tarballs/` are git-ignored: licensed code and a secret, never push them.
