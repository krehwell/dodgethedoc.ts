// Word equations (OMML, <m:oMath>) to MathML, which browsers draw themselves.
// The equation is saved back exactly as it was read, this is only for showing it.
import { child, children, parseXml, tag, toggle, val } from "./xml";

const escape = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const operator = (text: string) => `<mo>${escape(text)}</mo>`;

const row = (element: Element | undefined) => `<mrow>${element ? children(element).map(convert).join("") : ""}</mrow>`;
const part = (element: Element, name: string) => row(child(element, name));
// A setting like <m:dPr><m:begChr m:val="["/></m:dPr>. An empty value is a real choice ("no bracket").
const setting = (element: Element, name: string, fallback: string) => val(child(child(element, `${tag(element)}Pr`), name)) ?? fallback;

function run(element: Element): string {
  const text = children(element, "t").map((item) => item.textContent ?? "").join("");
  const properties = child(element, "rPr");
  if (child(properties, "nor")) return `<mtext>${escape(text)}</mtext>`;
  // Upright text is a name such as "sin" or "lim": one piece, not three variables.
  if (val(child(properties, "sty")) === "p" && /^\p{L}+$/u.test(text)) return `<mi mathvariant="normal">${escape(text)}</mi>`;
  return (text.match(/\d+(?:[.,]\d+)*|\s+|./gsu) ?? [])
    .map((token) =>
      /^\d/.test(token) ? `<mn>${token}</mn>` : /^\s/.test(token) ? '<mspace width="0.3em"/>' : /\p{L}/u.test(token) ? `<mi>${escape(token)}</mi>` : operator(token),
    )
    .join("");
}

function convert(element: Element): string {
  const name = tag(element);
  switch (name) {
    case "r":
      return run(element);
    case "f": {
      const type = setting(element, "type", "bar");
      if (type === "lin") return `<mrow>${part(element, "num")}${operator("/")}${part(element, "den")}</mrow>`;
      return `<mfrac${type === "noBar" ? ' linethickness="0"' : ""}>${part(element, "num")}${part(element, "den")}</mfrac>`;
    }
    case "sSup":
      return `<msup>${part(element, "e")}${part(element, "sup")}</msup>`;
    case "sSub":
      return `<msub>${part(element, "e")}${part(element, "sub")}</msub>`;
    case "sSubSup":
      return `<msubsup>${part(element, "e")}${part(element, "sub")}${part(element, "sup")}</msubsup>`;
    case "sPre":
      return `<mmultiscripts>${part(element, "e")}<mprescripts/>${part(element, "sub")}${part(element, "sup")}</mmultiscripts>`;
    case "rad":
      return toggle(child(element, "radPr"), "degHide")
        ? `<msqrt>${part(element, "e")}</msqrt>`
        : `<mroot>${part(element, "e")}${part(element, "deg")}</mroot>`;
    case "nary": {
      // Sum, product, integral: the sign with its limits, then what it applies to.
      const sign = operator(setting(element, "chr", "∫"));
      const wrap = setting(element, "limLoc", "subSup") === "undOvr" ? "munderover" : "msubsup";
      return `<mrow><${wrap}>${sign}${part(element, "sub")}${part(element, "sup")}</${wrap}>${part(element, "e")}</mrow>`;
    }
    case "d": {
      const separator = operator(setting(element, "sepChr", "|"));
      const inside = children(element, "e").map(row).join(separator);
      return `<mrow>${operator(setting(element, "begChr", "("))}${inside}${operator(setting(element, "endChr", ")"))}</mrow>`;
    }
    case "func":
      return `<mrow>${part(element, "fName")}${operator("⁡")}${part(element, "e")}</mrow>`;
    case "limLow":
      return `<munder>${part(element, "e")}${part(element, "lim")}</munder>`;
    case "limUpp":
      return `<mover>${part(element, "e")}${part(element, "lim")}</mover>`;
    case "acc":
      return `<mover accent="true">${part(element, "e")}${operator(setting(element, "chr", "̂"))}</mover>`;
    case "bar":
      return setting(element, "pos", "bot") === "top"
        ? `<mover>${part(element, "e")}${operator("‾")}</mover>`
        : `<munder>${part(element, "e")}${operator("_")}</munder>`;
    case "groupChr": {
      const wrap = setting(element, "pos", "bot") === "top" ? "mover" : "munder";
      return `<${wrap}>${part(element, "e")}${operator(setting(element, "chr", "⏟"))}</${wrap}>`;
    }
    case "m":
      return `<mtable>${children(element, "mr").map((line) => `<mtr>${children(line, "e").map((cell) => `<mtd>${row(cell)}</mtd>`).join("")}</mtr>`).join("")}</mtable>`;
    case "eqArr":
      return `<mtable columnalign="left">${children(element, "e").map((line) => `<mtr><mtd>${row(line)}</mtd></mtr>`).join("")}</mtable>`;
    default:
      // Settings (<m:fPr>, <m:ctrlPr>...) draw nothing. Any other wrapper shows what is in it.
      return name.endsWith("Pr") ? "" : row(element);
  }
}

export function ommlToMathML(source: string | Element): string {
  const root = typeof source === "string" ? parseXml(source).documentElement : source;
  const block = tag(root) === "oMathPara";
  const body = block ? children(root, "oMath").map(row).join("<mspace linebreak='newline'/>") : row(root);
  return `<math xmlns="http://www.w3.org/1998/Math/MathML" display="${block ? "block" : "inline"}">${body}</math>`;
}
