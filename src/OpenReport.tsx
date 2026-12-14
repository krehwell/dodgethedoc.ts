import { X } from "lucide-react";
import type { ReportItem } from "./docx/importDocx";

const STATES: Record<ReportItem["state"], string> = {
  edit: "you can edit these",
  kept: "shown, and saved exactly as in Word",
  changed: "shown in a simpler way",
};

interface Props {
  name: string;
  items: ReportItem[];
  onClose: () => void;
}

// Shown after a Word file is opened: what was in it that goes beyond plain text, and what
// happens to each. It leaves by itself when its timer line has run out, and waits while
// the pointer is on it.
export function OpenReport({ name, items, onClose }: Props) {
  return (
    <aside className="report" aria-label={`What is in ${name}`}>
      <header>
        <strong>In {name}</strong>
        <button type="button" aria-label="Close" onClick={onClose}><X size={14} /></button>
      </header>
      <ul>
        {items.map((item, index) => (
          <li key={item.label} data-state={item.state} style={{ animationDelay: `${120 + index * 60}ms` }}>
            <span className="report-dot" />
            <span>
              {item.label}
              <small>{STATES[item.state]}</small>
            </span>
            {item.state !== "changed" && <b>{item.count}</b>}
          </li>
        ))}
      </ul>
      <span className="report-timer" onAnimationEnd={onClose} />
    </aside>
  );
}
