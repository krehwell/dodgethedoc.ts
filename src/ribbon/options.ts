// Choices offered by the toolbar selects and menus.

export const TEXT_STYLES = [
  { value: "paragraph", label: "Normal" },
  { value: "h1", label: "Heading 1" },
  { value: "h2", label: "Heading 2" },
  { value: "h3", label: "Heading 3" },
  { value: "h4", label: "Heading 4" },
  { value: "blockquote", label: "Quote" },
  { value: "codeBlock", label: "Code block" },
] as const;

// Carlito is bundled and has the same metrics as Calibri, the others are on most computers.
export const FONT_FAMILIES = [
  { value: "", label: "Default · Calibri" },
  { value: "Arial", label: "Arial" },
  { value: "Times New Roman", label: "Times New Roman" },
  { value: "Georgia", label: "Georgia" },
  { value: "Verdana", label: "Verdana" },
  { value: "Courier New", label: "Courier New" },
];

// In points, like Word.
export const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
export const DEFAULT_FONT_SIZE = 12;

export const TEXT_COLORS = [
  "#222325", "#6b7280", "#b91c1c", "#c2410c", "#a16207", "#15803d", "#0e7490", "#1d4ed8", "#6d28d9", "#be185d",
];
export const HIGHLIGHT_COLORS = [
  "#fef08a", "#fed7aa", "#fecaca", "#bbf7d0", "#a5f3fc", "#bfdbfe", "#ddd6fe", "#fbcfe8", "#e5e7eb",
];

// Word-style line spacing multiples.
export const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3];

export const LIST_FORMATS = [
  { value: null, label: "Automatic (1. a. i.)" },
  { value: "1", label: "1. 2. 3." },
  { value: "a", label: "a. b. c." },
  { value: "A", label: "A. B. C." },
  { value: "i", label: "i. ii. iii." },
  { value: "I", label: "I. II. III." },
] as const;

export const ZOOM_LEVELS = [0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 2];
