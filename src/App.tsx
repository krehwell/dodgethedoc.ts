import { EditorContent, useEditor } from "@tiptap/react";
import { useCallback, useEffect, useRef, useState } from "react";
import { exportDocx } from "./docx/exportDocx";
import { type ReportItem, importDocx } from "./docx/importDocx";
import { createExtensions } from "./editor/extensions";
import { DEFAULT_PAGE_SETUP, type PageSetup, pageDimensions } from "./editor/pageSetup";
import { PAGE_GAP, applyPageSetup, syncPageTotal } from "./editor/pagination";
import { EMPTY_DOCUMENT } from "./editor/welcome";
import { loadDraft, saveDraft } from "./files/draft";
import { openDocx, saveFile } from "./files/fileStore";
import { toHtmlPage, toMarkdown, toText } from "./files/exportOther";
import { printDocument } from "./files/printDocument";
import { LinkBubble } from "./LinkBubble";
import { OpenReport } from "./OpenReport";
import { Panel, type PanelTab } from "./panel/Panel";
import { Ribbon } from "./ribbon/Ribbon";
import { StatusPill } from "./StatusPill";
import { TableHandles } from "./table/TableHandles";

const UNTITLED = "Untitled.docx";
const initialDraft = loadDraft();

export function App() {
  const [pageSetup, setPageSetup] = useState<PageSetup>(initialDraft?.pageSetup ?? DEFAULT_PAGE_SETUP);
  const [fileName, setFileName] = useState(initialDraft?.name ?? UNTITLED);
  const [dirty, setDirty] = useState(false);
  const [zoom, setZoom] = useState(1);
  const [dark, setDark] = useState(() => localStorage.getItem("dodgethedoc.theme") === "dark");
  const [panelOpen, setPanelOpen] = useState(true);
  const [panelTab, setPanelTab] = useState<PanelTab>("selection");
  const [page, setPage] = useState(1);
  const [counts, setCounts] = useState({ words: 0, characters: 0 });
  const canvas = useRef<HTMLElement>(null);
  const [message, setMessage] = useState("");
  // What the app is doing when it takes a while ("Opening report.docx…").
  const [busy, setBusy] = useState("");
  const [pages, setPages] = useState(1);
  // What the file opened last holds beyond plain text. Shown until dismissed.
  const [report, setReport] = useState<{ name: string; items: ReportItem[] } | null>(null);
  // Where "Save" writes to. Only set when the browser gave us a writable file.
  const fileHandle = useRef<FileSystemFileHandle | undefined>(undefined);

  // Built once. A new extensions array on a re-render makes Tiptap rebuild the editor state,
  // and keys typed at that moment are lost.
  const [extensions] = useState(() => createExtensions(pageSetup));
  const editor = useEditor({ extensions, content: initialDraft?.content ?? EMPTY_DOCUMENT });

  useEffect(() => {
    if (!editor) return;
    const onUpdate = () => setDirty(true);
    const onTransaction = () =>
      requestAnimationFrame(() => editor.isInitialized && !editor.isDestroyed && setPages(syncPageTotal(editor)));
    editor.on("update", onUpdate);
    editor.on("transaction", onTransaction);
    return () => {
      editor.off("update", onUpdate);
      editor.off("transaction", onTransaction);
    };
  }, [editor]);

  // Words and characters, counted a moment after the last change (reading the whole text
  // on every key press is slow in a long document).
  useEffect(() => {
    if (!editor) return;
    let timer: ReturnType<typeof setTimeout>;
    const count = () => {
      const text = editor.getText();
      setCounts({ words: text.split(/\s+/).filter(Boolean).length, characters: text.length });
    };
    const later = () => {
      clearTimeout(timer);
      timer = setTimeout(count, 300);
    };
    later();
    editor.on("update", later);
    return () => {
      clearTimeout(timer);
      editor.off("update", later);
    };
  }, [editor]);

  // Dev only: lets the browser console and the checks in scripts/ reach the editor.
  useEffect(() => {
    if (import.meta.env.DEV) Object.assign(window, { dodgethedoc: { editor, importDocx, exportDocx } });
  }, [editor]);

  // Page setup -> the pagination layer.
  // The pagination layer reads the DOM, so wait until the editor is mounted.
  useEffect(() => {
    if (!editor) return;
    const apply = () => applyPageSetup(editor, pageSetup);
    if (editor.isInitialized) apply();
    else editor.on("create", apply);
    return () => void editor.off("create", apply);
  }, [editor, pageSetup]);

  // Keep a draft so a reload does not lose the document.
  useEffect(() => {
    if (!editor) return;
    let timer: ReturnType<typeof setTimeout>;
    const store = () => {
      clearTimeout(timer);
      timer = setTimeout(() => saveDraft({ name: fileName, content: editor.getJSON(), pageSetup }), 500);
    };
    store();
    editor.on("update", store);
    return () => {
      clearTimeout(timer);
      editor.off("update", store);
    };
  }, [editor, fileName, pageSetup]);

  useEffect(() => {
    document.documentElement.dataset.theme = dark ? "dark" : "light";
    localStorage.setItem("dodgethedoc.theme", dark ? "dark" : "light");
  }, [dark]);

  useEffect(() => {
    document.title = `${dirty ? "• " : ""}${fileName} - dodgethedoc`;
  }, [dirty, fileName]);

  // Runs a file action and shows what went wrong instead of failing silently.
  const guarded = useCallback(async (action: () => Promise<void>) => {
    try {
      setMessage("");
      await action();
    } catch (error) {
      console.error(error);
      setMessage(error instanceof Error ? error.message : String(error));
    } finally {
      setBusy("");
    }
  }, []);

  const confirmDiscard = () => !dirty || window.confirm("You have unsaved changes. Discard them?");

  const newDocument = () => {
    if (!editor || !confirmDiscard()) return;
    editor.commands.setContent(EMPTY_DOCUMENT);
    setPageSetup(DEFAULT_PAGE_SETUP);
    setFileName(UNTITLED);
    setReport(null);
    fileHandle.current = undefined;
    setDirty(false);
  };

  const open = () =>
    guarded(async () => {
      if (!editor || !confirmDiscard()) return;
      const file = await openDocx();
      if (!file) return;
      // A large file takes seconds: say so, and let the screen show it before the work starts.
      setBusy(`Opening ${file.name}…`);
      await new Promise((resolve) => setTimeout(resolve, 30));
      const imported = await importDocx(file.data).catch((error: unknown) => {
        throw new Error(`${file.name}: ${error instanceof Error ? error.message : String(error)}`);
      });
      editor.commands.setContent(imported.content);
      setPageSetup(imported.pageSetup);
      setFileName(file.name);
      setReport(imported.report.length ? { name: file.name, items: imported.report } : null);
      fileHandle.current = file.handle;
      setDirty(false);
    });

  const save = useCallback(
    (saveAs: boolean) =>
      guarded(async () => {
        if (!editor) return;
        const blob = await exportDocx(editor.getJSON(), pageSetup);
        const saved = await saveFile(blob, fileName, saveAs ? undefined : fileHandle.current);
        if (!saved) return;
        fileHandle.current = saved.handle;
        setFileName(saved.name);
        setDirty(false);
        setMessage(`Saved ${saved.name}`);
        setTimeout(() => setMessage((current) => (current.startsWith("Saved") ? "" : current)), 2500);
      }),
    [editor, fileName, guarded, pageSetup],
  );

  // A copy in another format. The document being edited stays the .docx.
  const exportAs = (kind: "md" | "html" | "txt") =>
    guarded(async () => {
      if (!editor) return;
      const name = fileName.replace(/\.docx$/i, "");
      const text = kind === "md" ? toMarkdown(editor.getJSON()) : kind === "html" ? toHtmlPage(editor, name) : toText(editor);
      const saved = await saveFile(new Blob([text], { type: "text/plain" }), `${name}.${kind}`, undefined, kind);
      if (saved) setMessage(`Saved ${saved.name}`);
    });

  // The paper size for printing follows the page setup.
  useEffect(() => {
    const { width, height } = pageDimensions(pageSetup);
    const style = document.getElementById("print-page") ?? document.head.appendChild(Object.assign(document.createElement("style"), { id: "print-page" }));
    style.textContent = `@page { size: ${width}px ${height}px; margin: 0; }`;
  }, [pageSetup]);

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s") {
        event.preventDefault();
        void save(event.shiftKey);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [save]);

  const changePageSetup = (setup: PageSetup) => {
    setPageSetup(setup);
    setDirty(true);
  };

  if (!editor) return null;

  const showPanel = (tab: PanelTab) => {
    setPanelTab(tab);
    setPanelOpen(true);
  };
  const sheet = pageDimensions(pageSetup);
  const view = {
    zoom,
    onZoom: setZoom,
    onFitWidth: () => canvas.current && setZoom(Math.max(0.5, Math.min(2, (canvas.current.clientWidth - 48) / sheet.width))),
    dark,
    onToggleDark: () => setDark(!dark),
  };
  // The page whose top half is in view.
  const onScroll = (event: React.UIEvent<HTMLElement>) =>
    setPage(Math.min(pages, Math.floor((event.currentTarget.scrollTop + event.currentTarget.clientHeight / 2) / ((sheet.height + PAGE_GAP) * zoom)) + 1));
  const status = busy
    ? { text: busy, tone: "dirty" as const }
    : message && !message.startsWith("Saved")
    ? { text: message, tone: "error" as const }
    : { text: `${fileName} · ${dirty ? "Unsaved changes" : "Saved"}`, tone: dirty ? ("dirty" as const) : ("ok" as const) };

  return (
    <div className="app">
      <Ribbon
        editor={editor}
        file={{ onNew: newDocument, onOpen: open, onSave: () => save(false), onSaveAs: () => save(true), onExport: exportAs, onPrint: () => printDocument(editor.view.dom, pageDimensions(pageSetup)) }}
        view={view}
        pageSetup={pageSetup}
        onPageSetup={changePageSetup}
        status={status}
        panelOpen={panelOpen}
        onTogglePanel={() => setPanelOpen(!panelOpen)}
        onShowPanel={showPanel}
      />
      <div className="workspace">
        <div className="stage">
        <main className="canvas" ref={canvas} onScroll={onScroll}>
          <div
            className="pages"
            style={{ zoom }}
            // Like Word: double-click the header or footer of a page to edit it.
            onDoubleClick={(event) => {
              const target = event.target as HTMLElement;
              // The strip between two pages, or the top margin of the first page.
              const inTopMargin =
                target.classList.contains("tiptap") && event.clientY - target.getBoundingClientRect().top < pageSetup.marginTop * zoom;
              if (inTopMargin || target.closest(".rm-page-header, .rm-page-footer, .breaker")) showPanel("document");
            }}
          >
            <EditorContent editor={editor} />
            <TableHandles editor={editor} zoom={zoom} />
            <LinkBubble editor={editor} zoom={zoom} />
          </div>
        </main>
          {report && <OpenReport key={report.name} {...report} onClose={() => setReport(null)} />}
          <StatusPill words={counts.words} page={page} pages={pages} view={view} />
        </div>
        {panelOpen && <Panel editor={editor} counts={counts} tab={panelTab} onTab={setPanelTab} pageSetup={pageSetup} onPageSetup={changePageSetup} />}
      </div>
    </div>
  );
}
