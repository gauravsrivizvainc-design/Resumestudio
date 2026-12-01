import { DocxPackageMeta, ResumeDocument } from '../types/document';

const AUTOSAVE_KEY = 'resume_studio_pro_autosave_v1';

interface SerializedDocxMeta extends Omit<DocxPackageMeta, 'zipEntries'> {
  zipEntriesB64: Record<string, string>;
}

interface SerializedDocument extends Omit<ResumeDocument, 'docxMeta'> {
  docxMeta?: SerializedDocxMeta;
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function base64ToUint8(b64: string): Uint8Array {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

export function saveDocumentToStorage(doc: ResumeDocument): boolean {
  try {
    let serializedMeta: SerializedDocxMeta | undefined;
    if (doc.docxMeta) {
      const zipEntriesB64: Record<string, string> = {};
      let totalBytes = 0;
      for (const [k, v] of Object.entries(doc.docxMeta.zipEntries)) {
        totalBytes += v.byteLength;
        zipEntriesB64[k] = uint8ToBase64(v);
      }
      // Keep within safe localStorage budget (~2.5 MB raw)
      if (totalBytes < 2_500_000) {
        const { zipEntries: _ignored, ...rest } = doc.docxMeta;
        serializedMeta = { ...rest, zipEntriesB64 };
      }
    }
    const payload: SerializedDocument = {
      ...doc,
      docxMeta: serializedMeta,
    };
    localStorage.setItem(AUTOSAVE_KEY, JSON.stringify(payload));
    return true;
  } catch {
    // Fallback: save without binary zipEntries if quota exceeded
    try {
      const fallback: SerializedDocument = { ...doc, docxMeta: undefined };
      localStorage.setItem(AUTOSAVE_KEY, JSON.stringify(fallback));
      return true;
    } catch {
      return false;
    }
  }
}

export function loadDocumentFromStorage(): ResumeDocument | null {
  try {
    const raw = localStorage.getItem(AUTOSAVE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as SerializedDocument;
    if (!parsed || !Array.isArray(parsed.sections)) return null;
    let docxMeta: DocxPackageMeta | undefined;
    if (parsed.docxMeta) {
      const zipEntries: Record<string, Uint8Array> = {};
      for (const [k, v] of Object.entries(parsed.docxMeta.zipEntriesB64 || {})) {
        zipEntries[k] = base64ToUint8(v);
      }
      const { zipEntriesB64: _ignored, ...rest } = parsed.docxMeta;
      docxMeta = { ...rest, zipEntries };
    }
    return { ...parsed, docxMeta };
  } catch {
    return null;
  }
}

export function clearStoredDocument(): void {
  try {
    localStorage.removeItem(AUTOSAVE_KEY);
  } catch {
    // Ignore
  }
}
