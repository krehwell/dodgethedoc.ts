import type { JSONContent } from "@tiptap/core";
import { DEFAULT_PAGE_SETUP, type PageSetup, edgeText } from "../editor/pageSetup";

// The unsaved document survives a reload. Kept in localStorage.
// shortcut: localStorage holds about 5 MB, so a document with many images is not kept
// (the write fails quietly). Move to IndexedDB if that starts to matter.
const KEY = "dodgethedoc.draft";

export interface Draft {
  name: string;
  content: JSONContent;
  pageSetup: PageSetup;
}

export function loadDraft(): Draft | null {
  try {
    const raw = localStorage.getItem(KEY);
    if (!raw) return null;
    const draft = JSON.parse(raw) as Draft;
    // Drafts from before headers had three formatted slots kept four plain strings.
    const old = draft.pageSetup as unknown as Record<string, string>;
    draft.pageSetup = {
      ...DEFAULT_PAGE_SETUP,
      ...draft.pageSetup,
      header: draft.pageSetup.header ?? { left: edgeText(old.headerLeft ?? ""), center: [], right: edgeText(old.headerRight ?? "") },
      footer: draft.pageSetup.footer ?? { left: edgeText(old.footerLeft ?? ""), center: [], right: edgeText(old.footerRight ?? "") },
    };
    return draft;
  } catch {
    return null;
  }
}

export function saveDraft(draft: Draft) {
  try {
    localStorage.setItem(KEY, JSON.stringify(draft));
  } catch {
    localStorage.removeItem(KEY);
  }
}
