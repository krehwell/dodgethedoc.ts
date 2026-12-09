import type { Editor } from "@tiptap/core";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Baseline,
  Bold,
  Code,
  Highlighter,
  IndentDecrease,
  IndentIncrease,
  Italic,
  List,
  ListOrdered,
  RemoveFormatting,
  Strikethrough,
  Subscript,
  Superscript,
  Underline,
  UnfoldVertical,
} from "lucide-react";
import type { CSSProperties } from "react";
import { wordSpacingToCss } from "../docx/units";
import { Divider, MenuItem, RibbonGroup, Row, Rows, Swatches, ToolbarButton, ToolbarMenu, ToolbarSelect } from "./controls";
import { FONT_FAMILIES, FONT_SIZES, HIGHLIGHT_COLORS, LINE_SPACINGS, LIST_FORMATS, TEXT_COLORS, TEXT_STYLES } from "./options";
import { ALIGNS, type ToolState, setAlign, setTextStyle } from "./toolState";

const ICON = 16;
export const ALIGN_ICONS = {
  left: <AlignLeft size={ICON} />,
  center: <AlignCenter size={ICON} />,
  right: <AlignRight size={ICON} />,
  justify: <AlignJustify size={ICON} />,
};

// How each style looks in the gallery. Close to document.css, small enough to fit a card.
const STYLE_LOOKS: Record<string, CSSProperties> = {
  paragraph: {},
  h1: { fontSize: 20, fontWeight: 700 },
  h2: { fontSize: 18, fontWeight: 700 },
  h3: { fontSize: 16, fontWeight: 700 },
  h4: { fontSize: 14, fontWeight: 700 },
  blockquote: { fontStyle: "italic", borderLeft: "3px solid currentColor", paddingLeft: 6 },
  codeBlock: { fontFamily: '"Courier New", monospace', fontSize: 13 },
};

export function HomeTab({ editor, state }: { editor: Editor; state: ToolState }) {
  const chain = () => editor.chain().focus();
  // A font or size that came from a Word file may not be in the list: show it anyway.
  const sizes = [...new Set([...FONT_SIZES, state.fontSize])].sort((a, b) => a - b);
  const fonts = FONT_FAMILIES.some((font) => font.value === state.fontFamily)
    ? FONT_FAMILIES
    : [...FONT_FAMILIES, { value: state.fontFamily, label: state.fontFamily }];

  return (
    <>
      <RibbonGroup label="Font">
        <Rows>
          <Row>
            <ToolbarSelect
              label="Font family"
              value={state.fontFamily}
              options={fonts}
              onChange={(font) => (font ? chain().setFontFamily(font).run() : chain().unsetFontFamily().run())}
              width={150}
            />
            <ToolbarSelect
              label="Font size"
              value={String(state.fontSize)}
              options={sizes.map((size) => ({ value: String(size), label: String(size) }))}
              onChange={(size) => chain().setFontSize(`${size}pt`).run()}
              width={62}
            />
            <ToolbarButton label="Clear formatting" onClick={() => chain().unsetAllMarks().run()}><RemoveFormatting size={ICON} /></ToolbarButton>
          </Row>
          <Row>
            <ToolbarButton label="Bold" active={state.bold} onClick={() => chain().toggleBold().run()}><Bold size={ICON} /></ToolbarButton>
            <ToolbarButton label="Italic" active={state.italic} onClick={() => chain().toggleItalic().run()}><Italic size={ICON} /></ToolbarButton>
            <ToolbarButton label="Underline" active={state.underline} onClick={() => chain().toggleUnderline().run()}><Underline size={ICON} /></ToolbarButton>
            <ToolbarButton label="Strikethrough" active={state.strike} onClick={() => chain().toggleStrike().run()}><Strikethrough size={ICON} /></ToolbarButton>
            <ToolbarButton label="Subscript" active={state.subscript} onClick={() => chain().unsetSuperscript().toggleSubscript().run()}><Subscript size={ICON} /></ToolbarButton>
            <ToolbarButton label="Superscript" active={state.superscript} onClick={() => chain().unsetSubscript().toggleSuperscript().run()}><Superscript size={ICON} /></ToolbarButton>
            <ToolbarButton label="Code" active={state.code} onClick={() => chain().toggleCode().run()}><Code size={ICON} /></ToolbarButton>
            <ToolbarMenu label="Highlight" icon={<Highlighter size={ICON} />} active={state.highlight}>
              {(close) => (
                <>
                  <Swatches colors={HIGHLIGHT_COLORS} onPick={(color) => (close(), chain().setBackgroundColor(color).run())} />
                  <MenuItem onClick={() => (close(), chain().unsetBackgroundColor().run())}>No highlight</MenuItem>
                </>
              )}
            </ToolbarMenu>
            <ToolbarMenu label="Text color" icon={<Baseline size={ICON} style={{ color: state.color || undefined }} />}>
              {(close) => (
                <>
                  <Swatches colors={TEXT_COLORS} onPick={(color) => (close(), chain().setColor(color).run())} />
                  <MenuItem onClick={() => (close(), chain().unsetColor().run())}>Default color</MenuItem>
                </>
              )}
            </ToolbarMenu>
          </Row>
        </Rows>
      </RibbonGroup>
      <Divider />

      <RibbonGroup label="Paragraph">
        <Rows>
          <Row>
            <ToolbarButton label="Bullet list" active={state.bulletList} onClick={() => chain().toggleBulletList().run()}><List size={ICON} /></ToolbarButton>
            <ToolbarButton label="Numbered list" active={state.orderedList} onClick={() => chain().toggleOrderedList().run()}><ListOrdered size={ICON} /></ToolbarButton>
            <ToolbarMenu label="Numbering styles" icon={<span className="tb-text">1.</span>} disabled={!state.orderedList}>
              {(close) =>
                LIST_FORMATS.map((format) => (
                  <MenuItem
                    key={format.label}
                    active={state.listType === format.value}
                    onClick={() => (close(), chain().updateAttributes("orderedList", { type: format.value }).run())}
                  >
                    {format.label}
                  </MenuItem>
                ))
              }
            </ToolbarMenu>
            <ToolbarButton label="Outdent" disabled={!state.canOutdent} onClick={() => chain().liftListItem("listItem").run()}><IndentDecrease size={ICON} /></ToolbarButton>
            <ToolbarButton label="Indent" disabled={!state.canIndent} onClick={() => chain().sinkListItem("listItem").run()}><IndentIncrease size={ICON} /></ToolbarButton>
          </Row>
          <Row>
            {ALIGNS.map((align) => (
              <ToolbarButton
                key={align}
                label={align === "justify" ? "Justify" : `Align ${align}`}
                active={state.align === align}
                onClick={() => setAlign(editor, align)}
              >
                {ALIGN_ICONS[align]}
              </ToolbarButton>
            ))}
            <ToolbarMenu label="Line spacing" icon={<UnfoldVertical size={ICON} />}>
              {(close) => (
                <>
                  {LINE_SPACINGS.map((spacing) => (
                    <MenuItem
                      key={spacing}
                      active={state.lineHeight === wordSpacingToCss(spacing)}
                      onClick={() => (close(), chain().setBlockLineHeight(wordSpacingToCss(spacing)).run())}
                    >
                      {spacing.toFixed(2).replace(/0$/, "")}
                    </MenuItem>
                  ))}
                  <MenuItem active={state.lineHeight === null} onClick={() => (close(), chain().unsetBlockLineHeight().run())}>Default</MenuItem>
                </>
              )}
            </ToolbarMenu>
          </Row>
        </Rows>
      </RibbonGroup>
      <Divider />

      <RibbonGroup label="Styles">
        <div className="rb-styles">
          {TEXT_STYLES.map((style) => (
            <button
              key={style.value}
              type="button"
              className="rb-style"
              aria-label={`Style: ${style.label}`}
              aria-pressed={state.textStyle === style.value}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => setTextStyle(editor, style.value)}
            >
              <span className="rb-style-look" style={STYLE_LOOKS[style.value]}>AaBbCcDd</span>
              <span>{style.label}</span>
            </button>
          ))}
        </div>
      </RibbonGroup>
    </>
  );
}
