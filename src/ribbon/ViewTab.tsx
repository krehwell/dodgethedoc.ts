import { FileSearch, Moon, MoveHorizontal, Search, Sun } from "lucide-react";
import { Divider, MenuItem, RibbonGroup, ToolbarButton, ToolbarMenu } from "./controls";
import { ZOOM_LEVELS } from "./options";

const ICON = 22;

// Zoom and theme, shared by the View tab and the status pill.
export interface ViewControls {
  zoom: number;
  onZoom: (zoom: number) => void;
  // Zoom so the page fills the width of the window.
  onFitWidth: () => void;
  dark: boolean;
  onToggleDark: () => void;
}

export function ViewTab({ view, onWordPreview }: { view: ViewControls; onWordPreview: () => void }) {
  const percent = `${Math.round(view.zoom * 100)}%`;
  return (
    <>
      <RibbonGroup label="Zoom">
        <ToolbarMenu label="Zoom" caption={`Zoom ${percent}`} icon={<Search size={ICON} />}>
          {(close) =>
            ZOOM_LEVELS.map((level) => (
              <MenuItem key={level} active={level === view.zoom} onClick={() => (close(), view.onZoom(level))}>
                {Math.round(level * 100)}%
              </MenuItem>
            ))
          }
        </ToolbarMenu>
        <ToolbarButton label="Page width" caption="Page width" onClick={view.onFitWidth}><MoveHorizontal size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Show">
        <ToolbarButton label="Word preview" caption="Word preview" onClick={onWordPreview}><FileSearch size={ICON} /></ToolbarButton>
        <ToolbarButton label={view.dark ? "Light mode" : "Dark mode"} caption={view.dark ? "Light mode" : "Dark mode"} onClick={view.onToggleDark}>
          {view.dark ? <Sun size={ICON} /> : <Moon size={ICON} />}
        </ToolbarButton>
      </RibbonGroup>
    </>
  );
}
