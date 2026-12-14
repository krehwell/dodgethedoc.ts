import { Node } from "@tiptap/core";
import { ommlToMathML } from "../docx/omml";

// A file that belongs to a kept object (a chart's data, its embedded spreadsheet...).
export interface KeptPart {
  path: string;
  // Content type from [Content_Types].xml, empty for .rels files.
  type: string;
  data: string; // base64
}
// A link from the document to a part, as in word/_rels/document.xml.rels.
export interface KeptRelation {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

export type WordObjectKind = "chart" | "diagram" | "shape" | "object" | "picture";
const LABELS: Record<WordObjectKind, string> = {
  chart: "Chart",
  diagram: "SmartArt",
  shape: "Shape",
  object: "Embedded object",
  picture: "Picture",
};

// Something from a Word file the editor cannot edit: a chart, SmartArt, a drawn shape, an
// embedded object. It is shown as a picture (or a labelled box), can be moved and deleted,
// and is written back to the .docx exactly as it was read, with the files it needs.
export const WordObject = Node.create({
  name: "wordObject",
  group: "inline",
  inline: true,
  atom: true,
  draggable: true,

  addAttributes() {
    const hidden = (fallback: unknown) => ({ default: fallback, rendered: false });
    return {
      kind: hidden("object"),
      xml: hidden(""),
      relations: hidden([]),
      parts: hidden([]),
      // An SVG drawing, or the data URL of a picture inside the object. Empty: a labelled box.
      preview: hidden(""),
      width: hidden(240),
      height: hidden(120),
    };
  },

  parseHTML() {
    // The whole object travels in one attribute, so cut and paste keeps it.
    // shortcut: that puts its files (base64) into the page. Fine for charts and SmartArt, heavy
    // for a large embedded file. A store beside the document would fix that.
    return [
      {
        tag: "span[data-word-object]",
        getAttrs: (element) => {
          try {
            return JSON.parse(element.dataset.wordObject ?? "");
          } catch {
            return false; // pasted from somewhere else: not one of ours
          }
        },
      },
    ];
  },

  renderHTML({ node }) {
    const { kind, preview, width, height } = node.attrs as { kind: WordObjectKind; preview: string; width: number; height: number };
    const label = `${LABELS[kind]} from Word, saved as it is`;
    const src = preview.startsWith("<svg") ? `data:image/svg+xml;utf8,${encodeURIComponent(preview)}` : preview;
    return [
      "span",
      { class: "word-object", "data-kind": kind, "data-word-object": JSON.stringify(node.attrs), title: label, style: `width: ${width}px; aspect-ratio: ${width} / ${height}` },
      src ? ["img", { src, alt: label, draggable: "false" }] : ["span", { class: "word-object-label" }, LABELS[kind]],
    ];
  },
});

// A Word equation. `omml` is the equation as Word wrote it (<m:oMath> or <m:oMathPara>):
// it is shown through MathML and saved back unchanged.
export const MathNode = Node.create({
  name: "math",
  group: "inline",
  inline: true,
  atom: true,

  addAttributes() {
    return { omml: { default: "", rendered: false } };
  },

  parseHTML() {
    return [{ tag: "span[data-omml]", getAttrs: (element) => ({ omml: element.dataset.omml ?? "" }) }];
  },

  renderHTML({ node }) {
    const element = document.createElement("span");
    element.className = "math";
    element.dataset.omml = node.attrs.omml;
    element.innerHTML = ommlToMathML(node.attrs.omml);
    return element;
  },
});
