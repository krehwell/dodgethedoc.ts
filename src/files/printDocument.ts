// "PDF / Print": prints the pages exactly as they look on screen.
//
// The pages on screen are one long strip (the pagination library draws the sheet edges into
// it), and the browser cannot cut that strip into sheets by itself: it moves the strip's
// page footers around. So for printing, every sheet gets its own window onto a copy of the
// strip, moved up to show that sheet.
// shortcut: one copy of the whole document per page, slow past about 100 pages. Print from
// Word (save as .docx) for very long documents.
export function printDocument(strip: HTMLElement, sheet: { width: number; height: number }) {
  const zoom = strip.getBoundingClientRect().width / strip.offsetWidth || 1;
  const top = strip.getBoundingClientRect().top;
  // A sheet starts at the top, and below each grey gap between two sheets.
  const starts = [0, ...[...strip.querySelectorAll(".rm-pagination-gap")].map((gap) => (gap.getBoundingClientRect().bottom - top) / zoom)];
  starts.pop(); // the gap after the last sheet starts nothing

  const sheets = document.createElement("div");
  sheets.id = "print-sheets";
  const fields = [...strip.querySelectorAll("textarea")];
  for (const start of starts) {
    const window = document.createElement("div");
    window.style.cssText = `width: ${sheet.width}px; height: ${sheet.height}px; overflow: hidden; break-after: page;`;
    const copy = strip.cloneNode(true) as HTMLElement;
    copy.removeAttribute("contenteditable");
    copy.style.marginTop = `${-start}px`;
    // A copied text field shows its first text, not what was typed since.
    copy.querySelectorAll("textarea").forEach((field, index) => (field.textContent = fields[index]?.value ?? ""));
    window.append(copy);
    sheets.append(window);
  }
  document.body.append(sheets);

  // Printed pages are light, also in dark mode.
  const theme = document.documentElement.dataset.theme;
  document.documentElement.dataset.theme = "light";
  const done = () => {
    sheets.remove();
    document.documentElement.dataset.theme = theme;
  };
  addEventListener("afterprint", done, { once: true });
  print();
}
