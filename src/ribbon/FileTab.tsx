import { FileCode, FileDown, FilePlus, FileText, FolderOpen, Globe, Printer, Save } from "lucide-react";
import { Divider, RibbonGroup, ToolbarButton } from "./controls";

const ICON = 22;

export interface FileActions {
  onNew: () => void;
  onOpen: () => void;
  onSave: () => void;
  onSaveAs: () => void;
  onExport: (kind: "md" | "html" | "txt") => void;
  onPrint: () => void;
}

export function FileTab({ file }: { file: FileActions }) {
  return (
    <>
      <RibbonGroup label="Document">
      <ToolbarButton label="New" caption="New" onClick={file.onNew}><FilePlus size={ICON} /></ToolbarButton>
      <ToolbarButton label="Open" caption="Open" onClick={file.onOpen}><FolderOpen size={ICON} /></ToolbarButton>
      <ToolbarButton label="Save" caption="Save" onClick={file.onSave}><Save size={ICON} /></ToolbarButton>
      <ToolbarButton label="Save as" caption="Save as" onClick={file.onSaveAs}><FileDown size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Save a copy as">
        <ToolbarButton label="PDF or print" caption="PDF / Print" onClick={file.onPrint}><Printer size={ICON} /></ToolbarButton>
        <ToolbarButton label="Markdown" caption="Markdown" onClick={() => file.onExport("md")}><FileCode size={ICON} /></ToolbarButton>
        <ToolbarButton label="Web page" caption="Web page" onClick={() => file.onExport("html")}><Globe size={ICON} /></ToolbarButton>
        <ToolbarButton label="Plain text" caption="Plain text" onClick={() => file.onExport("txt")}><FileText size={ICON} /></ToolbarButton>
      </RibbonGroup>
    </>
  );
}
