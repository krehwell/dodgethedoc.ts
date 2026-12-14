<div align="center">
<img width="96" height="96" src="./public/favicon.svg" alt="dodgethedoc.ts logo">

# dodgethedoc.ts

**Free, open source .docx editor that runs in your browser.**
Open a Word document, edit it on real pages, save it back. No Microsoft Word, no Google Docs, no account, no upload. 📄✨

[krehwell](https://krehwell.com) 👾 · [**Try it live**](https://dodgethedoc.netlify.app) 🚀 · [**Star it**](https://github.com/krehwell/dodgethedoc.ts) ⭐

</div>

<p align="center">
  <a href="https://dodgethedoc.netlify.app"><img src="./docs/banner.png" width="820" alt="dodgethedoc editing lecture notes with a table"></a>
</p>

> If dodgethedoc.ts saved you from opening Word, a ⭐ helps other people find it.

## 🤔 Why

You got a `.docx` and you do not have Microsoft Word. Google Docs wants a login and an upload. LibreOffice is a 300 MB install.
dodgethedoc is a Word alternative that is one web page: open it, pick your file, edit, save.

## ✨ Features

- 📂 Real .docx in, real .docx out: opens Word files from your disk and saves back to the same file (Chrome and Edge).
- 📄 Real pages: A4, Letter and more, portrait or landscape, margins, header, footer and page numbers.
- 🎀 A ribbon you already know: Home, Insert, Layout, View, plus a Table tab that shows up when you are in a table.
- 🧰 A side panel that follows you: click text, an image or a table and it shows what you can do with it.
- 🧾 Opens the hard files too: tracked changes you can accept or reject, comments, equations, charts, text boxes. What it cannot edit it shows and saves back untouched, and it tells you so when the file opens.
- 🎓 Your thesis looks like your thesis: the table of contents lines up with its page numbers, "CHAPTER 1" and "1.1" keep their numbers, tables keep their Word style, line color, column widths and merged headers.
- 📊 Tables that do the work: a grip for the exact row and column you point at, also under merged cells, to insert, move, duplicate, sort, color and delete. Drag over cells to merge them.
- 🖼️ Images like in Word: resize from the corners, then pick how text goes around them: in line, square, tight, top and bottom, behind or in front of the text.
- 🔗 Links like in Word: Ctrl+K to add one, Ctrl+click to follow it, a small card to edit or remove it. Bookmarks let a link jump to a place in the same document.
- 🔖 Footnotes and endnotes, saved as real Word notes.
- 💾 Save a copy as PDF, Markdown, web page or plain text.
- 🔒 Fully local and private: your document never leaves your device.
- 🪶 One file: the whole app builds to a single `index.html` you can double click.
- 🌙 Dark mode, zoom, fit to width, Word preview.

## 📦 Run it

```
bun install
bun run dev        # http://localhost:5199
bun run build      # one self-contained dist/index.html
bun test           # save -> reopen gives the same document
```

Try it with the documents in `samples/`.

## 🚢 Deploy

Any static host works. Netlify: `bunx netlify-cli deploy --prod`.

## 🧱 Built with

[Tiptap](https://tiptap.dev) (free editor), [tiptap-pagination-plus](https://github.com/RomikMakavana/tiptap-pagination-plus), [docx](https://docx.js.org), React, Vite, Bun.

---

<sub>Keywords: docx editor, online Word editor, open source Microsoft Word alternative, Google Docs alternative, edit docx in browser, docx viewer, docx to PDF, docx to Markdown, Tiptap docx, WYSIWYG document editor, React, TypeScript.</sub>
