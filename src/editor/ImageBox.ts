import Image from "@tiptap/extension-image";
import { NodeSelection } from "@tiptap/pm/state";

const CORNERS = ["nw", "ne", "sw", "se"] as const;
const MIN_SIZE = 24;

// The image with corner handles to resize it.
// While a handle is dragged only an outline changes size; the image gets the new size when
// the button is released. Resizing the image itself during the drag makes the pages reflow
// under the pointer, and near a page edge the image jumps to the next page mid-drag.
// To move an image: drag it (not a handle) to another place in the text.
export const ImageBox = Image.extend({
  addNodeView() {
    return ({ node, view, getPos }) => {
      let current = node;
      const dom = document.createElement("span");
      dom.className = "image-box";
      const picture = document.createElement("img");
      dom.append(picture);

      const show = () => {
        picture.src = current.attrs.src;
        picture.alt = current.attrs.alt ?? "";
        if (current.attrs.title) picture.title = current.attrs.title;
        if (current.attrs.width) picture.style.width = `${current.attrs.width}px`;
        picture.style.aspectRatio = current.attrs.width && current.attrs.height ? `${current.attrs.width} / ${current.attrs.height}` : "";
      };
      show();

      for (const corner of CORNERS) {
        const handle = document.createElement("span");
        handle.className = `image-handle image-handle--${corner}`;
        handle.addEventListener("pointerdown", (event) => {
          event.preventDefault();
          event.stopPropagation();
          const box = picture.getBoundingClientRect();
          // The page area is zoomed with CSS: pointer distances are in screen pixels.
          const zoom = box.width / picture.offsetWidth || 1;
          const start = { x: event.clientX, width: picture.offsetWidth, height: picture.offsetHeight };
          const page = getComputedStyle(view.dom);
          const maxWidth = view.dom.clientWidth - parseFloat(page.paddingLeft) - parseFloat(page.paddingRight);
          // The outline grows the way the image will: from the top, and from the side the
          // paragraph is aligned to (from the middle when centered).
          const align = getComputedStyle(dom.parentElement ?? dom).textAlign;
          const side = align === "center" ? "center" : align === "right" || align === "end" ? "right" : "left";
          const outline = document.createElement("span");
          outline.className = `image-outline image-outline--${side}`;
          dom.append(outline);
          let size = { width: start.width, height: start.height };

          const onMove = (move: PointerEvent) => {
            // A centered image grows on both sides, so the handle stays under the pointer.
            const delta = ((move.clientX - start.x) / zoom) * (corner.endsWith("e") ? 1 : -1) * (side === "center" ? 2 : 1);
            const width = Math.round(Math.max(MIN_SIZE, Math.min(maxWidth, start.width + delta)));
            size = { width, height: Math.round((width / start.width) * start.height) };
            outline.style.width = `${size.width}px`;
            outline.style.height = `${size.height}px`;
            outline.dataset.size = `${size.width} × ${size.height}`;
          };
          const onUp = () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
            outline.remove();
            const pos = getPos();
            if (pos === undefined || size.width === start.width) return;
            const tr = view.state.tr.setNodeMarkup(pos, undefined, { ...current.attrs, ...size });
            view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)).scrollIntoView());
          };
          window.addEventListener("pointermove", onMove);
          window.addEventListener("pointerup", onUp);
        });
        dom.append(handle);
      }

      return {
        dom,
        update(updated) {
          if (updated.type !== current.type) return false;
          current = updated;
          show();
          return true;
        },
        // The handles are ours, the editor must not react to them.
        stopEvent: (event) => (event.target as Element).classList?.contains("image-handle") ?? false,
        ignoreMutation: () => true,
      };
    };
  },
});
