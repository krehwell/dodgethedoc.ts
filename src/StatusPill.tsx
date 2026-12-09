import { ChevronDown, MoveHorizontal } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import type { ViewControls } from "./ribbon/ViewTab";

interface Props {
  words: number;
  page: number;
  pages: number;
  view: ViewControls;
}

// Bottom right of the page area: where you are, how long the document is, and the zoom.
// A click opens the zoom slider.
export function StatusPill({ words, page, pages, view }: Props) {
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  const percent = Math.round(view.zoom * 100);

  useEffect(() => {
    if (!open) return;
    const close = (event: Event) => {
      if (event instanceof KeyboardEvent ? event.key === "Escape" : !root.current?.contains(event.target as Node)) setOpen(false);
    };
    document.addEventListener("pointerdown", close);
    document.addEventListener("keydown", close);
    return () => {
      document.removeEventListener("pointerdown", close);
      document.removeEventListener("keydown", close);
    };
  }, [open]);

  return (
    <div className="pill" ref={root}>
      {open && (
        <div className="pill-popover" role="dialog" aria-label="View">
          <strong>View</strong>
          <label className="pill-zoom">
            <span>Zoom</span>
            <output>{percent} %</output>
            <input
              type="range"
              aria-label="Zoom"
              min={50}
              max={200}
              step={5}
              value={percent}
              onChange={(event) => view.onZoom(Number(event.target.value) / 100)}
            />
            <button type="button" aria-label="Fit page width" title="Fit page width" onClick={view.onFitWidth}><MoveHorizontal size={16} /></button>
          </label>
        </div>
      )}
      <button type="button" className="pill-button" aria-expanded={open} aria-haspopup="dialog" onClick={() => setOpen(!open)}>
        Page {page} of {pages} · {words} {words === 1 ? "word" : "words"} · {percent}%
        <ChevronDown size={14} />
      </button>
    </div>
  );
}
