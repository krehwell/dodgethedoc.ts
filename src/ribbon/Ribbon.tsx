import type { Editor } from "@tiptap/core";
import { PanelRight, Redo2, Undo2 } from "lucide-react";
import { useEffect, useState } from "react";
import type { PageSetup } from "../editor/pageSetup";
import type { PanelTab } from "../panel/Panel";
import { type FileActions, FileTab } from "./FileTab";
import { HomeTab } from "./HomeTab";
import { InsertTab } from "./InsertTab";
import { LayoutTab } from "./LayoutTab";
import { ReviewTab } from "./ReviewTab";
import { TableTab } from "./TableTab";
import { type ViewControls, ViewTab } from "./ViewTab";
import { ToolbarButton } from "./controls";
import { useToolState } from "./toolState";

const TABS = ["File", "Home", "Insert", "Layout", "Review", "View"] as const;
type Tab = (typeof TABS)[number] | "Table";

interface Props {
  editor: Editor;
  file: FileActions;
  view: ViewControls;
  pageSetup: PageSetup;
  onPageSetup: (setup: PageSetup) => void;
  // What the top right corner says: "Saved", "Unsaved changes" or an error.
  status: { text: string; tone: "ok" | "dirty" | "error" };
  panelOpen: boolean;
  onTogglePanel: () => void;
  // Opens the properties panel on a tab.
  onShowPanel: (tab: PanelTab) => void;
}

// The top of the app: undo/redo, the tabs, and the tools of the chosen tab in labelled groups.
export function Ribbon({ editor, file, view, pageSetup, onPageSetup, status, panelOpen, onTogglePanel, onShowPanel }: Props) {
  const state = useToolState(editor);
  const [tab, setTab] = useState<Tab>("Home");

  // The Table tab only exists while the cursor is in a table.
  useEffect(() => {
    if (!state.inTable && tab === "Table") setTab("Home");
  }, [state.inTable, tab]);

  const chain = () => editor.chain().focus();
  const tabs: Tab[] = state.inTable ? [...TABS, "Table"] : [...TABS];

  return (
    <header className="ribbon">
      <div className="rb-top">
        <ToolbarButton label="Undo" onClick={() => chain().undo().run()} disabled={!state.canUndo}><Undo2 size={16} /></ToolbarButton>
        <ToolbarButton label="Redo" onClick={() => chain().redo().run()} disabled={!state.canRedo}><Redo2 size={16} /></ToolbarButton>
        <div className="rb-tabs" role="tablist">
          {tabs.map((name) => (
            <button
              key={name}
              type="button"
              role="tab"
              aria-selected={tab === name}
              className={name === "Table" ? "rb-tab rb-tab--context" : "rb-tab"}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => setTab(name)}
            >
              {name}
            </button>
          ))}
        </div>
        <span className={`rb-status rb-status--${status.tone}`} role="status">{status.text}</span>
        <ToolbarButton label={panelOpen ? "Hide properties" : "Show properties"} active={panelOpen} onClick={onTogglePanel}><PanelRight size={16} /></ToolbarButton>
      </div>
      <div className="rb-body" role="toolbar" aria-label={`${tab} tools`}>
        {tab === "File" && <FileTab file={file} />}
        {tab === "Home" && <HomeTab editor={editor} state={state} />}
        {tab === "Insert" && (
          <InsertTab
            editor={editor}
            state={state}
            pageSetup={pageSetup}
            onPageSetup={onPageSetup}
            onEditEdges={() => onShowPanel("document")}
          />
        )}
        {tab === "Layout" && <LayoutTab editor={editor} pageSetup={pageSetup} onPageSetup={onPageSetup} onCustom={() => onShowPanel("document")} />}
        {tab === "Review" && <ReviewTab editor={editor} state={state} onShowReview={() => onShowPanel("review")} />}
        {tab === "View" && <ViewTab view={view} onWordPreview={() => onShowPanel("preview")} />}
        {tab === "Table" && <TableTab editor={editor} state={state} />}
      </div>
    </header>
  );
}
