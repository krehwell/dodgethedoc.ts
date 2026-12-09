// Opening and saving files on the user's own disk.
// Chromium over https/localhost gets the File System Access API, so "Save" writes back to
// the same file. Everywhere else falls back to a file input and a download.

export interface OpenedFile {
  name: string;
  data: ArrayBuffer;
  // Present only when the browser lets us write back to the same file.
  handle?: FileSystemFileHandle;
}

// The kinds of file the app writes. `docx` is also the one it opens.
export const FILE_TYPES = {
  docx: { description: "Word document", accept: { "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"] } },
  md: { description: "Markdown", accept: { "text/markdown": [".md"] } },
  html: { description: "Web page", accept: { "text/html": [".html"] } },
  txt: { description: "Plain text", accept: { "text/plain": [".txt"] } },
};
export type FileKind = keyof typeof FILE_TYPES;
const DOCX_TYPE = FILE_TYPES.docx;

type PickerWindow = Window & {
  showOpenFilePicker?: (options: object) => Promise<FileSystemFileHandle[]>;
  showSaveFilePicker?: (options: object) => Promise<FileSystemFileHandle>;
};

const pickers = window as PickerWindow;

const isAbort = (error: unknown) => error instanceof DOMException && error.name === "AbortError";

export async function openDocx(): Promise<OpenedFile | null> {
  if (pickers.showOpenFilePicker) {
    try {
      const [handle] = await pickers.showOpenFilePicker({ types: [DOCX_TYPE] });
      if (!handle) return null;
      const file = await handle.getFile();
      return { name: file.name, data: await file.arrayBuffer(), handle };
    } catch (error) {
      if (isAbort(error)) return null;
      throw error;
    }
  }
  return new Promise((resolve, reject) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = ".docx";
    input.onchange = () => {
      const file = input.files?.[0];
      if (!file) return resolve(null);
      file.arrayBuffer().then((data) => resolve({ name: file.name, data }), reject);
    };
    input.oncancel = () => resolve(null);
    input.click();
  });
}

async function write(handle: FileSystemFileHandle, blob: Blob) {
  const writable = await handle.createWritable();
  await writable.write(blob);
  await writable.close();
}

// Saves to `handle` when given. Otherwise asks where to save (or downloads).
// Returns the handle to reuse for the next save, and the name it was saved under.
export async function saveFile(
  blob: Blob,
  suggestedName: string,
  handle?: FileSystemFileHandle,
  kind: FileKind = "docx",
): Promise<{ name: string; handle?: FileSystemFileHandle } | null> {
  if (handle) {
    await write(handle, blob);
    return { name: handle.name, handle };
  }
  if (pickers.showSaveFilePicker) {
    try {
      const picked = await pickers.showSaveFilePicker({ suggestedName, types: [FILE_TYPES[kind]] });
      await write(picked, blob);
      return { name: picked.name, handle: picked };
    } catch (error) {
      if (isAbort(error)) return null;
      throw error;
    }
  }
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = suggestedName;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return { name: suggestedName };
}

export function readAsDataUrl(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
}
