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
dodgethedoc.ts is a Word alternative that is one web page: open it, pick your file, edit, save.

| | dodgethedoc.ts | Microsoft Word | Google Docs |
|---|---|---|---|
| Price | Free, open source | Paid subscription | Free with a Google account |
| Install or sign in | None | Install + Microsoft account | Google account |
| Where your file goes | Stays on your device | Your device or OneDrive | Uploaded to Google Drive |
| Works offline | Yes, even as one local `index.html` | Yes | Only after setup |
| Opens and saves `.docx` | Yes | Yes | Converts on import and export |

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

## ❓ FAQ

**How do I open a .docx file without Microsoft Word?**
Go to [dodgethedoc.netlify.app](https://dodgethedoc.netlify.app), click File, Open, and pick the file. It opens in the browser and nothing is uploaded.

**Can I edit a Word document online for free, without signing up?**
Yes. There is no account and no server. In Chrome and Edge, Save writes back to the same file; other browsers download the edited `.docx`.

**Is it a Google Docs alternative that keeps my files private?**
Yes. The document is read and written by your browser only.

**Can I convert .docx to PDF or Markdown?**
Yes: File, then PDF / Print, Markdown, Web page or Plain text.

**Can I use it as a docx editor in my own React app?**
The code is yours to take: a Tiptap v3 editor with pages, tables and a `.docx` reader and writer in plain TypeScript. Start at `src/editor/extensions.ts` and `src/docx/`.

**What does not work yet?**
Comments, tracked changes, text boxes, equations and multi-column pages are not read from Word files. The full list is in [CLAUDE.md](./CLAUDE.md).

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

---

<sub>Keywords: docx editor, online Word editor, open source Microsoft Word alternative, Google Docs alternative, edit docx in browser, docx viewer, docx to PDF, docx to Markdown, Tiptap docx, WYSIWYG document editor, React, TypeScript.</sub>
