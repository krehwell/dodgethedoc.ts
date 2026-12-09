// Unit conversions between the editor (CSS px, pt) and DOCX (twips, half-points, EMU).

export const TWIPS_PER_PX = 15; // 1440 twips per inch / 96 px per inch
export const EMU_PER_PX = 9525;

export const pxToTwips = (px: number) => Math.round(px * TWIPS_PER_PX);
export const twipsToPx = (twips: number) => Math.round(twips / TWIPS_PER_PX);

// CSS font-size ("12pt", "16px") to DOCX half-points.
export function cssFontSizeToHalfPoints(size: string): number | undefined {
  const value = parseFloat(size);
  if (!Number.isFinite(value)) return undefined;
  const points = size.trim().endsWith("px") ? value * 0.75 : value;
  return Math.round(points * 2);
}

export const halfPointsToCss = (halfPoints: number) => `${halfPoints / 2}pt`;

// Word's "single" line spacing is about 1.22 x the font size for Calibri/Carlito,
// while CSS line-height 1 is exactly the font size. This factor keeps both looking the same.
const SINGLE_SPACING_IN_CSS = 1.22;
export const WORD_SINGLE_LINE = 240;

export const wordSpacingToCss = (multiple: number) => String(+(multiple * SINGLE_SPACING_IN_CSS).toFixed(2));
export const cssLineHeightToWordLine = (lineHeight: string) =>
  Math.round((parseFloat(lineHeight) / SINGLE_SPACING_IN_CSS) * WORD_SINGLE_LINE);
export const wordLineToCss = (line: number) => wordSpacingToCss(line / WORD_SINGLE_LINE);

// Any CSS color ("#abc", "rgb(1, 2, 3)", "red") to "RRGGBB". Undefined when it cannot be read.
export function cssColorToHex(color: string): string | undefined {
  const hex = color.trim().match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i)?.[1];
  if (hex) return (hex.length === 3 ? [...hex].map((c) => c + c).join("") : hex).toUpperCase();
  const rgb = color.match(/rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/i);
  if (rgb) {
    return rgb
      .slice(1, 4)
      .map((part) => Number(part).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase();
  }
  if (typeof document === "undefined") return undefined;
  const context = document.createElement("canvas").getContext("2d");
  if (!context) return undefined;
  context.fillStyle = "#000001";
  context.fillStyle = color;
  const resolved = context.fillStyle;
  return resolved === "#000001" ? undefined : cssColorToHex(resolved);
}

export const DEFAULT_FONT = "Calibri";

// First family of a CSS font-family list, without quotes.
export const firstFontFamily = (fontFamily: string) =>
  fontFamily.split(",")[0]?.trim().replace(/^["']|["']$/g, "") || undefined;
