import { ChevronDown } from "lucide-react";
import { type ReactNode, useEffect, useRef, useState } from "react";

// Toolbar clicks must not take the focus (and the selection) away from the editor.
const keepFocus = (event: React.MouseEvent) => event.preventDefault();

interface ButtonProps {
  label: string;
  onClick: () => void;
  active?: boolean;
  disabled?: boolean;
  // Shown under the icon: makes it one of the large ribbon buttons.
  caption?: string;
  children: ReactNode;
}

export function ToolbarButton({ label, onClick, active, disabled, caption, children }: ButtonProps) {
  return (
    <button
      type="button"
      className={caption ? "tb-button tb-button--big" : "tb-button"}
      aria-label={label}
      title={label}
      aria-pressed={active}
      disabled={disabled}
      onMouseDown={keepFocus}
      onClick={onClick}
    >
      {children}
      {caption && <span>{caption}</span>}
    </button>
  );
}

// A labelled block of tools in the ribbon ("Font", "Paragraph"...).
export function RibbonGroup({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="rb-group" role="group" aria-label={label}>
      <div className="rb-tools">{children}</div>
      <div className="rb-label">{label}</div>
    </div>
  );
}

// Tools of a group stacked in rows.
export function Rows({ children }: { children: ReactNode }) {
  return <div className="rb-rows">{children}</div>;
}
export function Row({ children }: { children: ReactNode }) {
  return <div className="rb-row">{children}</div>;
}

interface SelectProps {
  label: string;
  value: string;
  options: readonly { value: string; label: string }[];
  onChange: (value: string) => void;
  width: number;
}

export function ToolbarSelect({ label, value, options, onChange, width }: SelectProps) {
  return (
    <select
      className="tb-select"
      aria-label={label}
      title={label}
      value={value}
      style={{ width }}
      onChange={(event) => onChange(event.target.value)}
    >
      {options.map((option) => (
        <option key={option.value} value={option.value}>
          {option.label}
        </option>
      ))}
    </select>
  );
}

interface MenuProps {
  label: string;
  icon: ReactNode;
  active?: boolean;
  disabled?: boolean;
  align?: "left" | "right";
  caption?: string;
  // Receives `close` so an item can dismiss the menu after it ran.
  children: (close: () => void) => ReactNode;
}

// A toolbar button that opens a small panel below it.
export function ToolbarMenu({ label, icon, active, disabled, align = "left", caption, children }: MenuProps) {
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: PointerEvent) => {
      if (!root.current?.contains(event.target as Node)) setOpen(false);
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") setOpen(false);
    };
    document.addEventListener("pointerdown", onPointerDown);
    document.addEventListener("keydown", onKeyDown);
    return () => {
      document.removeEventListener("pointerdown", onPointerDown);
      document.removeEventListener("keydown", onKeyDown);
    };
  }, [open]);

  return (
    <div className="tb-menu" ref={root}>
      <button
        type="button"
        className={caption ? "tb-button tb-button--big" : "tb-button tb-button--menu"}
        aria-label={label}
        title={label}
        aria-haspopup="true"
        aria-expanded={open}
        aria-pressed={active}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() => setOpen(!open)}
      >
        {caption ? <span className="tb-big-icon">{icon}<ChevronDown size={11} /></span> : <>{icon}<ChevronDown size={12} /></>}
        {caption && <span>{caption}</span>}
      </button>
      {open && <div className={`tb-panel tb-panel--${align}`}>{children(() => setOpen(false))}</div>}
    </div>
  );
}

export function MenuItem({ onClick, active, disabled, children }: Omit<ButtonProps, "label" | "caption">) {
  return (
    <button
      type="button"
      className="tb-item"
      aria-pressed={active}
      disabled={disabled}
      onMouseDown={keepFocus}
      onClick={onClick}
    >
      {children}
    </button>
  );
}

export function Swatches({ colors, onPick }: { colors: string[]; onPick: (color: string) => void }) {
  return (
    <div className="tb-swatches">
      {colors.map((color) => (
        <button
          key={color}
          type="button"
          className="tb-swatch"
          aria-label={color}
          title={color}
          style={{ background: color }}
          onMouseDown={keepFocus}
          onClick={() => onPick(color)}
        />
      ))}
    </div>
  );
}

export const Divider = () => <span className="tb-divider" />;
