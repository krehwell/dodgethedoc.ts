import type { Editor } from "@tiptap/core";
import { File, MoveVertical, RotateCw, SeparatorHorizontal } from "lucide-react";
import { MARGIN_PRESETS, PAGE_SIZES, type PageSetup, type PageSizeName } from "../editor/pageSetup";
import { Divider, MenuItem, RibbonGroup, ToolbarMenu } from "./controls";

const ICON = 22;
const cm = (px: number) => +((px / 96) * 2.54).toFixed(1);

interface Props {
  editor: Editor;
  pageSetup: PageSetup;
  onPageSetup: (setup: PageSetup) => void;
  // Opens the page settings in the properties panel.
  onCustom: () => void;
}

export function LayoutTab({ editor, pageSetup, onPageSetup, onCustom }: Props) {
  const set = (patch: Partial<PageSetup>) => onPageSetup({ ...pageSetup, ...patch });
  const isPreset = (preset: (typeof MARGIN_PRESETS)[number]) =>
    pageSetup.marginTop === preset.vertical &&
    pageSetup.marginBottom === preset.vertical &&
    pageSetup.marginLeft === preset.horizontal &&
    pageSetup.marginRight === preset.horizontal;

  return (
    <>
      <RibbonGroup label="Page setup">
        <ToolbarMenu label="Margins" caption="Margins" icon={<MoveVertical size={ICON} />}>
          {(close) => (
            <>
              {MARGIN_PRESETS.map((preset) => (
                <MenuItem
                  key={preset.label}
                  active={isPreset(preset)}
                  onClick={() => (
                    close(),
                    set({ marginTop: preset.vertical, marginBottom: preset.vertical, marginLeft: preset.horizontal, marginRight: preset.horizontal })
                  )}
                >
                  <span className="tb-two-line">{preset.label}<small>{preset.hint}</small></span>
                </MenuItem>
              ))}
              <hr />
              <MenuItem onClick={() => (close(), onCustom())}>Custom margins…</MenuItem>
            </>
          )}
        </ToolbarMenu>
        <ToolbarMenu label="Orientation" caption="Orientation" icon={<RotateCw size={ICON} />}>
          {(close) => (
            <>
              <MenuItem active={!pageSetup.landscape} onClick={() => (close(), set({ landscape: false }))}>
                <span className="tb-two-line">Portrait<small>Taller than wide</small></span>
              </MenuItem>
              <MenuItem active={pageSetup.landscape} onClick={() => (close(), set({ landscape: true }))}>
                <span className="tb-two-line">Landscape<small>Wider than tall</small></span>
              </MenuItem>
            </>
          )}
        </ToolbarMenu>
        <ToolbarMenu label="Size" caption="Size" icon={<File size={ICON} />}>
          {(close) =>
            (Object.keys(PAGE_SIZES) as PageSizeName[]).map((size) => (
              <MenuItem key={size} active={!pageSetup.custom && pageSetup.size === size} onClick={() => (close(), set({ size, custom: undefined }))}>
                <span className="tb-two-line">{size}<small>{cm(PAGE_SIZES[size].width)} × {cm(PAGE_SIZES[size].height)} cm</small></span>
              </MenuItem>
            ))
          }
        </ToolbarMenu>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Breaks">
        <ToolbarMenu label="Breaks" caption="Breaks" icon={<SeparatorHorizontal size={ICON} />}>
          {(close) => (
            <MenuItem onClick={() => (close(), editor.chain().focus().insertPageBreak().run())}>
              <span className="tb-two-line">Page<small>Start the next page here.</small></span>
              <kbd>Ctrl ↵</kbd>
            </MenuItem>
          )}
        </ToolbarMenu>
      </RibbonGroup>
    </>
  );
}
