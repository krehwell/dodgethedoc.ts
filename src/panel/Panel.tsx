import type { Editor } from "@tiptap/core";
import type { PageSetup } from "../editor/pageSetup";
import { DocumentPanel } from "./DocumentPanel";
import { PreviewPanel } from "./PreviewPanel";
import { ReviewPanel } from "./ReviewPanel";
import { SelectionPanel } from "./SelectionPanel";

export type PanelTab = "selection" | "document" | "review" | "preview";

const TABS: { id: PanelTab; label: string }[] = [
  { id: "selection", label: "Selection" },
  { id: "document", label: "Document" },
  { id: "review", label: "Review" },
]; // "preview" (the Word preview) is opened from the View tab and shows its tab only then.

interface Props {
  editor: Editor;
  counts: { words: number; characters: number };
  tab: PanelTab;
  onTab: (tab: PanelTab) => void;
  pageSetup: PageSetup;
  onPageSetup: (setup: PageSetup) => void;
}

// The properties panel on the right. "Selection" follows the cursor (text, table, image),
// "Document" holds the page and header/footer settings.
export function Panel({ editor, counts, tab, onTab, pageSetup, onPageSetup }: Props) {
  return (
    <aside className={`panel ${tab === "preview" ? "panel--wide" : ""}`} aria-label="Properties">
      <div className="panel-tabs" role="tablist">
        {(tab === "preview" ? [...TABS, { id: "preview" as const, label: "Word preview" }] : TABS).map((item) => (
          <button key={item.id} type="button" role="tab" aria-selected={tab === item.id} onClick={() => onTab(item.id)}>
            {item.label}
          </button>
        ))}
      </div>
      <div className="panel-body">
        {tab === "selection" && <SelectionPanel editor={editor} counts={counts} />}
        {tab === "document" && <DocumentPanel pageSetup={pageSetup} onPageSetup={onPageSetup} />}
        {tab === "review" && <ReviewPanel editor={editor} />}
        {tab === "preview" && <PreviewPanel editor={editor} pageSetup={pageSetup} />}
      </div>
    </aside>
  );
}
