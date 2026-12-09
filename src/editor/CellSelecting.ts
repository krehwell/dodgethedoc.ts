import { Extension } from "@tiptap/core";
import { Plugin } from "@tiptap/pm/state";
import { tableEditing } from "@tiptap/pm/tables";

// Selecting several cells by dragging over them (and with Shift + arrows), which merging
// cells needs. The paginated table leaves this plugin of the normal table out.
//
// Only its mouse, key and drawing parts are used. Its "repair the table" step is left out:
// it does not know the row groups of the paginated table and would damage tables with
// vertically merged cells. For the same reason dragging does nothing in those tables.
export const CellSelecting = Extension.create({
  name: "cellSelecting",

  addProseMirrorPlugins() {
    const plugin = tableEditing();
    const mousedown = plugin.props.handleDOMEvents?.mousedown;
    return [
      new Plugin({
        key: plugin.spec.key,
        state: plugin.spec.state,
        props: {
          ...plugin.props,
          handleDOMEvents: {
            mousedown(view, event) {
              const position = view.posAtCoords({ left: event.clientX, top: event.clientY });
              if (!position) return false;
              const $pos = view.state.doc.resolve(position.pos);
              for (let depth = $pos.depth; depth > 0; depth--) {
                if ($pos.node(depth).type.name === "tableRowGroup") return false;
              }
              return mousedown?.call(plugin, view, event) ?? false;
            },
          },
        },
      }),
    ];
  },
});
