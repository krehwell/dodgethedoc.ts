import type { Editor } from "@tiptap/core";
import { NodeSelection } from "@tiptap/pm/state";
import {
  ArrowDown,
  ArrowDownAZ,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  ArrowUpAZ,
  Baseline,
  BetweenHorizontalEnd,
  BetweenHorizontalStart,
  BetweenVerticalEnd,
  BetweenVerticalStart,
  ChevronRight,
  Columns3,
  Copy,
  TableCellsMerge,
  TableCellsSplit,
  Trash2,
} from "lucide-react";
import { type ReactNode, useState } from "react";
import { wordSpacingToCss } from "../docx/units";
import { IMAGE_WRAPS, type ImageWrap, wrapSides } from "../editor/ImageBox";
import { distributeColumns, duplicateColumn, duplicateRow, moveColumn, moveRow, sortColumn } from "../editor/tableCommands";
import { ALIGN_ICONS } from "../ribbon/HomeTab";
import { FONT_FAMILIES, FONT_SIZES, HIGHLIGHT_COLORS, LINE_SPACINGS, TEXT_COLORS, TEXT_STYLES } from "../ribbon/options";
import { ALIGNS, setAlign, setTextStyle, useToolState } from "../ribbon/toolState";

const NODE_LABELS: Record<string, string> = {
  paragraph: "Paragraph",
  heading: "Heading",
  blockquote: "Quote",
  codeBlock: "Code block",
  bulletList: "Bullet list",
  orderedList: "Numbered list",
  listItem: "Item",
  table: "Table",
  tableRowGroup: "Rows",
  tableRow: "Row",
  tableCell: "Cell",
  tableHeader: "Header cell",
  image: "Image",
  math: "Equation",
  textBox: "Text box",
  wordObject: "Word object",
};

// What can be done with the thing at the cursor. The sections follow the selection:
// text always, "Image" for a selected image, "Table" inside a table.
export function SelectionPanel({ editor, counts }: { editor: Editor; counts: { words: number; characters: number } }) {
  const state = useToolState(editor);
  const chain = () => editor.chain().focus();
  const path = ["Document", ...state.path.split(" ").filter(Boolean).map((name) => NODE_LABELS[name] ?? name)];

  return (
    <>
      <nav className="crumbs" aria-label="Where the cursor is">
        {path.map((name, index) => (
          <span key={index}>{name}{index < path.length - 1 && <ChevronRight size={12} />}</span>
        ))}
      </nav>

      {state.imageWidth !== null && (
        <Section title="Image">
          <div className="field-grid">
            <Field label="Width in px">
              <SizeInput label="Image width" value={state.imageWidth} onCommit={(width) => resizeImage(editor, width, null)} />
            </Field>
            <Field label="Height in px">
              <SizeInput label="Image height" value={state.imageHeight ?? 0} onCommit={(height) => resizeImage(editor, null, height)} />
            </Field>
          </div>
          <Field label="Wrap text">
            <Segments
              label="Wrap text"
              options={IMAGE_WRAPS.map((wrap) => ({ value: wrap, label: WRAPS[wrap].label, icon: <WrapIcon wrap={wrap} /> }))}
              value={state.imageWrap}
              onPick={(wrap) => setImage(editor, { wrap, side: wrapSides(wrap).includes(state.imageSide) ? state.imageSide : "left" })}
            />
            <p className="field-hint"><strong>{WRAPS[state.imageWrap].label}.</strong> {WRAPS[state.imageWrap].hint}</p>
          </Field>
          {/* In the line the image moves with its paragraph, out of it the image has a side of its own. */}
          <Field label={state.imageWrap === "inline" ? "Position on the line" : "Side of the page"}>
            <Segments
              label="Image position"
              options={(state.imageWrap === "inline" ? ALIGNS.slice(0, 3) : wrapSides(state.imageWrap)).map((align) => ({ value: align, label: `Image ${align}`, icon: ALIGN_ICONS[align] }))}
              value={state.imageWrap === "inline" ? state.align : state.imageSide}
              onPick={(align) => (state.imageWrap === "inline" ? setAlign(editor, align) : setImage(editor, { side: align }))}
            />
          </Field>
          <button type="button" className="panel-danger" onClick={() => chain().deleteSelection().run()}>Delete image</button>
        </Section>
      )}

      <Section title="Text">
        <Field label="Style">
          <select aria-label="Style" value={state.textStyle} onChange={(event) => setTextStyle(editor, event.target.value)}>
            {TEXT_STYLES.map((style) => <option key={style.value} value={style.value}>{style.label}</option>)}
          </select>
        </Field>
        <Field label="Font">
          <select
            aria-label="Font"
            value={state.fontFamily}
            onChange={(event) => (event.target.value ? chain().setFontFamily(event.target.value).run() : chain().unsetFontFamily().run())}
          >
            {FONT_FAMILIES.map((font) => <option key={font.value} value={font.value}>{font.label}</option>)}
            {!FONT_FAMILIES.some((font) => font.value === state.fontFamily) && <option>{state.fontFamily}</option>}
          </select>
        </Field>
        <div className="field-grid">
          <Field label="Size in pt">
            <select aria-label="Size" value={state.fontSize} onChange={(event) => chain().setFontSize(`${event.target.value}pt`).run()}>
              {[...new Set([...FONT_SIZES, state.fontSize])].sort((a, b) => a - b).map((size) => <option key={size}>{size}</option>)}
            </select>
          </Field>
          <Field label="Line spacing">
            <select
              aria-label="Line spacing"
              value={state.lineHeight ?? ""}
              onChange={(event) => (event.target.value ? chain().setBlockLineHeight(event.target.value).run() : chain().unsetBlockLineHeight().run())}
            >
              <option value="">Default</option>
              {LINE_SPACINGS.map((spacing) => <option key={spacing} value={wordSpacingToCss(spacing)}>{spacing.toFixed(2).replace(/0$/, "")}</option>)}
            </select>
          </Field>
        </div>
        <div className="segments" role="group" aria-label="Text color">
          {TEXT_COLORS.slice(0, 7).map((color, index) => (
            <button
              key={color}
              type="button"
              aria-label={index === 0 ? "Default color" : `Color ${color}`}
              title={index === 0 ? "Default color" : color}
              aria-pressed={index === 0 ? !state.color : state.color === color}
              onMouseDown={(event) => event.preventDefault()}
              onClick={() => (index === 0 ? chain().unsetColor().run() : chain().setColor(color).run())}
            >
              <Baseline size={16} style={{ color }} />
            </button>
          ))}
        </div>
        {state.imageWidth === null && (
          <Segments
            label="Alignment"
            options={ALIGNS.map((align) => ({ value: align, label: align === "justify" ? "Justify" : `Align ${align}`, icon: ALIGN_ICONS[align] }))}
            value={state.align}
            onPick={(align) => setAlign(editor, align)}
          />
        )}
      </Section>

      {state.table && (
        <Section title="Table">
          <Toggle label="Header row" on={state.table.headerRow} onChange={() => chain().toggleHeaderRow().run()} />
          <Toggle label="Header column" on={state.table.headerColumn} onChange={() => chain().toggleHeaderColumn().run()} />
          <Field label="Rows">
            <Icons
              items={[
                ["Insert row above", <BetweenVerticalStart size={16} style={{ rotate: "90deg" }} />, () => chain().addRowBefore().run()],
                ["Insert row below", <BetweenVerticalEnd size={16} style={{ rotate: "90deg" }} />, () => chain().addRowAfter().run()],
                ["Move row up", <ArrowUp size={16} />, () => moveRow(editor, -1), !state.table.canMoveUp],
                ["Move row down", <ArrowDown size={16} />, () => moveRow(editor, 1), !state.table.canMoveDown],
                ["Duplicate row", <Copy size={16} />, () => duplicateRow(editor), !state.table.canDuplicate],
                ["Delete row", <Trash2 size={16} className="danger" />, () => chain().deleteRow().run()],
              ]}
            />
          </Field>
          <Field label="Columns">
            <Icons
              items={[
                ["Insert column left", <BetweenHorizontalStart size={16} style={{ rotate: "90deg" }} />, () => chain().addColumnBefore().run()],
                ["Insert column right", <BetweenHorizontalEnd size={16} style={{ rotate: "90deg" }} />, () => chain().addColumnAfter().run()],
                ["Move column left", <ArrowLeft size={16} />, () => moveColumn(editor, -1), !state.table.canMoveLeft],
                ["Move column right", <ArrowRight size={16} />, () => moveColumn(editor, 1), !state.table.canMoveRight],
                ["Duplicate column", <Copy size={16} />, () => duplicateColumn(editor), !state.table.canDuplicate],
                ["Sort ascending", <ArrowDownAZ size={16} />, () => sortColumn(editor, false), !state.table.canSort],
                ["Sort descending", <ArrowUpAZ size={16} />, () => sortColumn(editor, true), !state.table.canSort],
                ["Delete column", <Trash2 size={16} className="danger" />, () => chain().deleteColumn().run()],
              ]}
            />
          </Field>
          <Field label="Cells (drag over cells to select several)">
            <Icons
              items={[
                ["Merge cells", <TableCellsMerge size={16} />, () => chain().mergeCells().run(), !state.canMerge],
                ["Split cell", <TableCellsSplit size={16} />, () => chain().splitCell().run(), !state.canSplit],
                ["Even column widths", <Columns3 size={16} />, () => distributeColumns(editor), state.table.evenColumns],
              ]}
            />
          </Field>
          <Field label="Color of selected cells">
            <div className="swatch-line">
              {HIGHLIGHT_COLORS.map((color) => (
                <button key={color} type="button" className="tb-swatch" aria-label={`Cell color ${color}`} title={color} style={{ background: color }} onClick={() => chain().setCellAttribute("background", color).run()} />
              ))}
              <button type="button" className="tb-swatch tb-swatch--none" aria-label="No cell color" title="No color" onClick={() => chain().setCellAttribute("background", null).run()} />
            </div>
          </Field>
          <button type="button" className="panel-danger" onClick={() => chain().deleteTable().run()}>Delete table</button>
        </Section>
      )}

      <Section title="Document">
        <dl className="counts">
          <dt>Words</dt><dd>{counts.words}</dd>
          <dt>Characters</dt><dd>{counts.characters}</dd>
        </dl>
      </Section>
    </>
  );
}

// Sets one side of the selected image, the other side follows to keep its shape.
// The image stays selected, so the panel keeps showing it.
// Changes the selected image and keeps it selected.
function setImage(editor: Editor, change: Record<string, unknown> | ((attrs: Record<string, unknown>) => Record<string, unknown>)) {
  editor.commands.command(({ tr, state }) => {
    const { from } = state.selection;
    const node = state.doc.nodeAt(from);
    if (node?.type.name !== "image") return false;
    tr.setNodeMarkup(from, undefined, { ...node.attrs, ...(typeof change === "function" ? change(node.attrs) : change) });
    tr.setSelection(NodeSelection.create(tr.doc, from));
    return true;
  });
}

function resizeImage(editor: Editor, width: number | null, height: number | null) {
  setImage(editor, (attrs) => {
    const ratio = (Number(attrs.width) || 1) / (Number(attrs.height) || 1);
    return width !== null ? { width, height: Math.round(width / ratio) } : { width: Math.round(height! * ratio), height: height! };
  });
}

const WRAPS: Record<ImageWrap, { label: string; hint: string }> = {
  inline: { label: "In line with text", hint: "The image sits in the line like a big letter." },
  square: { label: "Square", hint: "The text flows beside the image." },
  tight: { label: "Tight", hint: "Word hugs the shape of the picture. Here it looks like Square." },
  topBottom: { label: "Top and bottom", hint: "The image has its own line, no text beside it." },
  behind: { label: "Behind text", hint: "The image takes no room, the text runs over it." },
  front: { label: "In front of text", hint: "The image takes no room and covers the text." },
};

// Word's wrap pictures: lines of text and where the image is among them.
function WrapIcon({ wrap }: { wrap: ImageWrap }) {
  const line = (y: number, from = 2, to = 18) => <path key={`${y}-${from}`} d={`M${from} ${y}H${to}`} />;
  const lines = (...ys: number[]) => ys.map((y) => line(y));
  const picture = (x: number, y: number, size = 8) => <rect x={x} y={y} width={size} height={size} rx={1.5} fill="var(--accent)" stroke="none" />;
  const drawings: Record<ImageWrap, ReactNode> = {
    inline: <>{lines(3.5, 16.5)}{line(12, 2, 5)}{picture(6.5, 6, 7)}{line(12, 15, 18)}</>,
    square: <>{lines(3.5, 16.5)}{picture(2, 6)}{line(7.5, 12, 18)}{line(12, 12, 18)}</>,
    tight: <>{lines(3.5, 16.5)}<circle cx={6} cy={10} r={4} fill="var(--accent)" stroke="none" />{line(7.5, 11, 18)}{line(12, 11.5, 18)}</>,
    topBottom: <>{lines(2.5, 17.5)}{picture(6, 6)}</>,
    behind: <><g opacity={0.45}>{picture(5, 5, 10)}</g>{lines(3.5, 7.5, 12, 16.5)}</>,
    front: <>{lines(3.5, 7.5, 12, 16.5)}{picture(5, 5, 10)}</>,
  };
  return (
    <svg width={20} height={20} viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth={1.5} strokeLinecap="round" aria-hidden="true">
      {drawings[wrap]}
    </svg>
  );
}

// A number that is applied when it is complete (Enter or leaving the field), so typing
// "300" does not resize to 3 and 30 on the way.
function SizeInput({ label, value, onCommit }: { label: string; value: number; onCommit: (value: number) => void }) {
  const [draft, setDraft] = useState<string | null>(null);
  const commit = () => {
    const number = Math.round(Number(draft));
    if (draft !== null && number >= 16 && number <= 2000 && number !== value) onCommit(number);
    setDraft(null);
  };
  return (
    <input
      type="number"
      aria-label={label}
      min={16}
      max={2000}
      value={draft ?? (value || "")}
      onChange={(event) => setDraft(event.target.value)}
      onBlur={commit}
      onKeyDown={(event) => event.key === "Enter" && commit()}
    />
  );
}

export function Section({ title, children }: { title: string; children: ReactNode }) {
  return (
    <details className="panel-section" open>
      <summary>{title}</summary>
      {children}
    </details>
  );
}

function Field({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="field">
      <span>{label}</span>
      {children}
    </div>
  );
}

function Toggle({ label, on, onChange }: { label: string; on: boolean; onChange: () => void }) {
  return (
    <button type="button" className="toggle" role="switch" aria-checked={on} onClick={onChange}>
      <span className="toggle-track" />
      {label}
    </button>
  );
}

// A row of small icon buttons: [label, icon, action, disabled?].
function Icons({ items }: { items: [string, ReactNode, () => void, boolean?][] }) {
  return (
    <div className="icon-line">
      {items.map(([label, icon, run, disabled]) => (
        <button key={label} type="button" aria-label={label} title={label} disabled={disabled} onMouseDown={(event) => event.preventDefault()} onClick={run}>
          {icon}
        </button>
      ))}
    </div>
  );
}

interface SegmentsProps<T extends string> {
  label: string;
  options: { value: T; label: string; icon: ReactNode }[];
  value: T;
  onPick: (value: T) => void;
}

// A row of buttons where one is chosen.
function Segments<T extends string>({ label, options, value, onPick }: SegmentsProps<T>) {
  return (
    <div className="segments" role="group" aria-label={label}>
      {options.map((option) => (
        <button
          key={option.value}
          type="button"
          aria-label={option.label}
          title={option.label}
          aria-pressed={value === option.value}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => onPick(option.value)}
        >
          {option.icon}
        </button>
      ))}
    </div>
  );
}
