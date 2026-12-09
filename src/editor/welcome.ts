import type { JSONContent } from "@tiptap/core";

// What a brand new document starts with.
export const EMPTY_DOCUMENT: JSONContent = { type: "doc", content: [{ type: "paragraph" }] };
