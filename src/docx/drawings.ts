// Pictures of the Word objects the editor cannot edit: a chart drawn from the numbers Word
// keeps in the file, and simple shapes. The objects themselves are saved back untouched
// (see WordObject.ts), these drawings are only what you look at meanwhile.
import { attr, child, children, descendants, tag, val } from "./xml";

// Office's default series colors.
const PALETTE = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E", "#636363", "#997300"];
const INK = "#595959";
const GRID = "#D9D9D9";
const FONT = "font-family='Calibri, Carlito, Arial, sans-serif'";

const escape = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const clip = (text: string, length: number) => (text.length > length ? `${text.slice(0, length - 1)}…` : text);
const round = (value: number) => +value.toFixed(1);
const compact = (value: number) => new Intl.NumberFormat("en", { notation: "compact", maximumFractionDigits: 1 }).format(value);

interface Series {
  name: string;
  values: number[];
  color?: string;
}

// The cached points of <c:cat>, <c:val>, <c:tx>: Word stores what it last showed.
const inside = (holder: Element | undefined, name: string) => (holder ? descendants(holder, name) : []);
const points = (holder: Element | undefined) =>
  inside(holder, "pt").map((point) => [Number(attr(point, "idx")), child(point, "v")?.textContent ?? ""] as const);
const solidColor = (holder: Element | undefined) => {
  const color = val(inside(holder, "srgbClr")[0]);
  return color ? `#${color}` : undefined;
};

export function chartSvg(root: Element, width: number, height: number): string | undefined {
  const plot = descendants(root, "plotArea")[0];
  const groups = plot ? children(plot).filter((element) => /^(bar|bar3D|line|line3D|area|area3D|pie|pie3D|doughnut|scatter)Chart$/.test(tag(element))) : [];
  const first = groups[0];
  if (!first) return undefined;
  const kind = tag(first).replace(/(3D)?Chart$/, "");

  let categories: string[] = [];
  const series: Series[] = groups.flatMap((group) =>
    children(group, "ser").map((item) => {
      const names = points(child(item, "cat") ?? child(item, "xVal"));
      if (names.length > categories.length) categories = names.map(([, text]) => text);
      const values: number[] = [];
      for (const [index, text] of points(child(item, "val") ?? child(item, "yVal"))) values[index] = Number(text) || 0;
      const shape = child(item, "spPr");
      return {
        name: points(child(item, "tx"))[0]?.[1] ?? "",
        values: Array.from(values, (value) => value ?? 0),
        color: solidColor(kind === "line" || kind === "scatter" ? (child(shape, "ln") ?? shape) : shape),
      };
    }),
  );
  if (!series.length) return undefined;
  const count = Math.max(categories.length, ...series.map((item) => item.values.length));
  categories = Array.from({ length: count }, (_, index) => categories[index] ?? String(index + 1));

  const title = inside(child(child(root, "chart") ?? root, "title"), "t").map((item) => item.textContent).join("");
  const isPie = kind === "pie" || kind === "doughnut";
  const legend = isPie ? categories.map((name, index) => ({ name, color: PALETTE[index % PALETTE.length]! })) : series.map((item, index) => ({ name: item.name, color: item.color ?? PALETTE[index % PALETTE.length]! }));
  const showLegend = isPie || (series.length > 1 && legend.some((item) => item.name));

  const top = title ? 34 : 12;
  const bottom = height - (showLegend ? 26 : 8);
  let body = "";

  if (isPie) {
    const values = series[0]!.values.map((value) => Math.max(0, value));
    const total = values.reduce((sum, value) => sum + value, 0) || 1;
    const radius = Math.max(10, Math.min(width - 24, bottom - top - 8) / 2);
    const cx = width / 2;
    const cy = (top + bottom) / 2;
    let angle = -Math.PI / 2;
    values.forEach((value, index) => {
      const sweep = (value / total) * Math.PI * 2;
      const [x1, y1] = [cx + radius * Math.cos(angle), cy + radius * Math.sin(angle)];
      angle += sweep;
      const [x2, y2] = [cx + radius * Math.cos(angle), cy + radius * Math.sin(angle)];
      const color = PALETTE[index % PALETTE.length];
      // A full circle cannot be drawn as one arc.
      body += sweep > Math.PI * 2 - 0.001
        ? `<circle cx='${cx}' cy='${cy}' r='${round(radius)}' fill='${color}'/>`
        : `<path d='M${cx} ${cy}L${round(x1)} ${round(y1)}A${round(radius)} ${round(radius)} 0 ${sweep > Math.PI ? 1 : 0} 1 ${round(x2)} ${round(y2)}Z' fill='${color}' stroke='#fff' stroke-width='1.5'/>`;
    });
    if (kind === "doughnut") body += `<circle cx='${cx}' cy='${cy}' r='${round(radius * 0.55)}' fill='#fff'/>`;
  } else {
    const horizontal = kind === "bar" && val(child(first, "barDir")) === "bar";
    const stacked = /stacked/i.test(val(child(first, "grouping")) ?? "");
    const totals = categories.map((_, index) => series.reduce((sum, item) => sum + Math.max(0, item.values[index] ?? 0), 0));
    const all = series.flatMap((item) => item.values);
    const highest = Math.max(0, ...(stacked ? totals : all));
    const lowest = Math.min(0, ...all);
    // Round steps for the value axis: 1, 2 or 5 times a power of ten.
    const rough = (highest - lowest || 1) / 5;
    const power = 10 ** Math.floor(Math.log10(rough));
    const step = [1, 2, 5, 10].map((factor) => factor * power).find((size) => size >= rough)!;
    const min = Math.floor(lowest / step) * step;
    const max = Math.ceil(highest / step) * step || step;

    const left = horizontal ? Math.min(width * 0.3, 16 + Math.max(...categories.map((name) => name.length)) * 6.5) : 16 + compact(max).length * 7;
    const right = width - 14;
    const floor = bottom - 22;
    // Along the value axis and along the category axis, in px.
    const valueAt = (value: number) => (horizontal ? left + ((value - min) / (max - min)) * (right - left) : floor - ((value - min) / (max - min)) * (floor - top));
    const band = ((horizontal ? floor - top : right - left) / count) || 1;
    const bandStart = (index: number) => (horizontal ? top : left) + index * band;

    for (let tick = min; tick <= max + step / 2; tick += step) {
      const at = round(valueAt(tick));
      body += horizontal
        ? `<line x1='${at}' x2='${at}' y1='${top}' y2='${floor}' stroke='${GRID}'/><text x='${at}' y='${floor + 15}' text-anchor='middle'>${compact(tick)}</text>`
        : `<line x1='${left}' x2='${right}' y1='${at}' y2='${at}' stroke='${GRID}'/><text x='${left - 6}' y='${at + 4}' text-anchor='end'>${compact(tick)}</text>`;
    }
    const labelLength = Math.max(3, Math.floor(band / 6.5));
    categories.forEach((name, index) => {
      const middle = round(bandStart(index) + band / 2);
      body += horizontal
        ? `<text x='${left - 6}' y='${middle + 4}' text-anchor='end'>${escape(clip(name, Math.floor(left / 6.5)))}</text>`
        : `<text x='${middle}' y='${floor + 15}' text-anchor='middle'>${escape(clip(name, labelLength))}</text>`;
    });

    if (kind === "bar") {
      const slots = stacked ? 1 : series.length;
      const thick = (band * 0.7) / slots;
      const below = categories.map(() => 0);
      series.forEach((item, order) => {
        const color = legend[order]!.color;
        item.values.forEach((value, index) => {
          const from = stacked ? below[index]! : 0;
          if (stacked) below[index] = from + value;
          const [a, b] = [valueAt(from), valueAt(from + value)];
          const across = round(bandStart(index) + band * 0.15 + (stacked ? 0 : order * thick));
          const [start, length] = [round(Math.min(a, b)), round(Math.abs(a - b))];
          body += horizontal
            ? `<rect x='${start}' y='${across}' width='${length}' height='${round(thick)}' fill='${color}'/>`
            : `<rect x='${across}' y='${start}' width='${round(thick)}' height='${length}' fill='${color}'/>`;
        });
      });
    } else {
      series.forEach((item, order) => {
        const color = legend[order]!.color;
        const path = item.values.map((value, index) => `${round(bandStart(index) + band / 2)} ${round(valueAt(value))}`);
        if (!path.length) return;
        if (kind === "area") body += `<path d='M${path.join("L")}L${round(bandStart(path.length - 1) + band / 2)} ${round(valueAt(0))}L${round(bandStart(0) + band / 2)} ${round(valueAt(0))}Z' fill='${color}' fill-opacity='0.75'/>`;
        else body += `<path d='M${path.join("L")}' fill='none' stroke='${color}' stroke-width='2.25' stroke-linejoin='round' stroke-linecap='round'/>`;
      });
    }
  }

  if (showLegend) {
    // Centered under the plot, as many entries as fit.
    const widths = legend.map((item) => 22 + clip(item.name, 18).length * 6.2);
    let shown = legend.length;
    while (shown > 1 && widths.slice(0, shown).reduce((sum, item) => sum + item, 0) > width - 16) shown--;
    let x = (width - widths.slice(0, shown).reduce((sum, item) => sum + item, 0)) / 2;
    legend.slice(0, shown).forEach((item, index) => {
      body += `<rect x='${round(x)}' y='${height - 18}' width='8' height='8' fill='${item.color}'/><text x='${round(x + 12)}' y='${height - 10}'>${escape(clip(item.name, 18))}</text>`;
      x += widths[index]!;
    });
  }

  return (
    `<svg xmlns='http://www.w3.org/2000/svg' width='${width}' height='${height}' viewBox='0 0 ${width} ${height}' ${FONT} font-size='11' fill='${INK}'>` +
    `<rect width='${width}' height='${height}' fill='#fff'/><rect x='0.5' y='0.5' width='${width - 1}' height='${height - 1}' fill='none' stroke='${GRID}'/>` +
    (title ? `<text x='${width / 2}' y='22' text-anchor='middle' font-size='15'>${escape(clip(title, Math.floor(width / 8)))}</text>` : "") +
    `${body}</svg>`
  );
}

// A drawn shape without text (<wps:wsp>): the common outlines, with its fill and line color.
export function shapeSvg(drawing: Element, width: number, height: number): string | undefined {
  const shapes = descendants(drawing, "wsp");
  const shape = shapes[0];
  if (!shape || shapes.length > 1) return undefined;
  const properties = child(shape, "spPr");
  const preset = attr(child(properties, "prstGeom"), "prst") ?? "rect";
  const line = child(properties, "ln");
  const fill = child(properties, "noFill") ? "none" : (solidColor(child(properties, "solidFill")) ?? "#4472C4");
  const stroke = child(line, "noFill") ? "none" : (solidColor(line) ?? "#2F528F");
  const thick = Math.max(1, Math.round(Number(attr(line, "w") ?? 12700) / 12700));
  const [w, h, inset] = [Math.max(width, thick * 2), Math.max(height, thick * 2), thick / 2];
  const [x2, y2] = [w - inset, h - inset];
  const outlines: Record<string, string> = {
    rect: `<rect x='${inset}' y='${inset}' width='${w - thick}' height='${h - thick}'`,
    roundRect: `<rect x='${inset}' y='${inset}' width='${w - thick}' height='${h - thick}' rx='${round(Math.min(w, h) / 6)}'`,
    ellipse: `<ellipse cx='${w / 2}' cy='${h / 2}' rx='${(w - thick) / 2}' ry='${(h - thick) / 2}'`,
    triangle: `<path d='M${w / 2} ${inset}L${x2} ${y2}L${inset} ${y2}Z'`,
    diamond: `<path d='M${w / 2} ${inset}L${x2} ${h / 2}L${w / 2} ${y2}L${inset} ${h / 2}Z'`,
    rightArrow: `<path d='M${inset} ${h * 0.3}H${w * 0.6}V${inset}L${x2} ${h / 2}L${w * 0.6} ${y2}V${h * 0.7}H${inset}Z'`,
    leftArrow: `<path d='M${x2} ${h * 0.3}H${w * 0.4}V${inset}L${inset} ${h / 2}L${w * 0.4} ${y2}V${h * 0.7}H${x2}Z'`,
    line: `<path d='M${inset} ${inset}L${x2} ${y2}'`,
    straightConnector1: `<path d='M${inset} ${inset}L${x2} ${y2}'`,
  };
  const outline = outlines[preset];
  if (!outline) return undefined;
  return `<svg xmlns='http://www.w3.org/2000/svg' width='${w}' height='${h}' viewBox='0 0 ${w} ${h}'>${outline} fill='${fill}' stroke='${stroke}' stroke-width='${thick}'/></svg>`;
}
