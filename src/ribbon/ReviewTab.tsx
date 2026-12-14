import type { Editor } from "@tiptap/core";
import { Check, MessageSquarePlus, MessagesSquare, Undo2 } from "lucide-react";
import { commentAuthor } from "../panel/ReviewPanel";
import { Divider, RibbonGroup, ToolbarButton } from "./controls";
import type { ToolState } from "./toolState";

const ICON = 22;

// Comments and tracked changes. Accept and Reject work on the selection, or on the whole
// document when nothing is selected.
export function ReviewTab({ editor, state, onShowReview }: { editor: Editor; state: ToolState; onShowReview: () => void }) {
  const chain = () => editor.chain().focus();
  const scope = state.changesSelected ? "the changes in the selection" : "all changes";
  return (
    <>
      <RibbonGroup label="Comments">
        <ToolbarButton label="Comment on the selection" caption="New comment" disabled={state.emptySelection} onClick={() => (chain().addComment(commentAuthor()).run(), onShowReview())}>
          <MessageSquarePlus size={ICON} />
        </ToolbarButton>
        <ToolbarButton label="Show comments and changes" caption="Show all" onClick={onShowReview}><MessagesSquare size={ICON} /></ToolbarButton>
      </RibbonGroup>
      <Divider />
      <RibbonGroup label="Tracked changes">
        <ToolbarButton label={`Accept ${scope}`} caption="Accept" disabled={!state.hasChanges} onClick={() => chain().acceptChanges().run()}><Check size={ICON} /></ToolbarButton>
        <ToolbarButton label={`Reject ${scope}`} caption="Reject" disabled={!state.hasChanges} onClick={() => chain().rejectChanges().run()}><Undo2 size={ICON} /></ToolbarButton>
      </RibbonGroup>
    </>
  );
}
