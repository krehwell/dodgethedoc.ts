<div align="center">
<img width="96" height="96" src="./public/favicon.svg" alt="dodgethedoc.ts logo">

# dodgethedoc.ts

Word in a browser tab. Open a .docx, edit it on real pages, save it back. No server, no account. 📄✨

[krehwell](https://krehwell.com) 👾 · [**Try it live**](https://dodgethedoc.netlify.app) 🚀 · [**Star it**](https://github.com/krehwell/dodgethedoc.ts) ⭐

</div>

<p align="center">
  <a href="https://dodgethedoc.netlify.app"><img src="./docs/banner.png" width="820" alt="dodgethedoc editing lecture notes with a table"></a>
</p>

> If dodgethedoc.ts saved you from opening Word, a ⭐ helps other people find it.

## ✨ Features

- 📂 Real .docx in, real .docx out: opens Word files from your disk and saves back to the same file (Chrome and Edge).
- 📄 Real pages: A4, Letter and more, portrait or landscape, margins, header, footer and page numbers.
- 🎀 A ribbon you already know: Home, Insert, Layout, View, plus a Table tab that shows up when you are in a table.
- 🧰 A side panel that follows you: click text, an image or a table and it shows what you can do with it.
- 📊 Tables that do the work: grips on every row and column to insert, move, duplicate, sort, color and delete. Drag over cells to merge them.
- 🖼️ Images that behave: resize from the corners with a size preview, align left, center or right.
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

[Tiptap](https://tiptap.dev) (free editor), [tiptap-pagination-plus](https://github.com/RomikMakavana/tiptap-pagination-plus), [docx](https://docx.js.org), React, Vite, Bun. The code map and known limits are in [CLAUDE.md](./CLAUDE.md).
