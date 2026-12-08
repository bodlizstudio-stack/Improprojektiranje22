import type { DocumentMetadata } from "@/lib/schemas/document";

export const BROWSER_LEDGER_STORAGE_KEY = "inpro22_browser_ledger_v1";
export const BROWSER_FILES_DB_NAME = "inpro22_browser_files_v1";
export const BROWSER_FILES_STORE_NAME = "files";
export const DEFAULT_STARTING_ID = 70001;

export interface BrowserLedgerRecord {
  id: string;
  docId: number;
  metadata: DocumentMetadata;
  originalFileName: string;
  fileSizeBytes: number | null;
  archivedOffDesk: boolean;
  confirmedAt: string;
}

export interface BrowserLedgerState {
  version: 1;
  nextId: number;
  updatedAt: string;
  documents: BrowserLedgerRecord[];
}

export interface StoredBrowserFile {
  uid: string;
  fileName: string;
  mimeType: string;
  bytes: Uint8Array;
}

function createEmptyBrowserLedger(): BrowserLedgerState {
  return {
    version: 1,
    nextId: DEFAULT_STARTING_ID,
    updatedAt: new Date().toISOString(),
    documents: [],
  };
}

function computeNextId(
  documents: BrowserLedgerRecord[],
  candidateNextId?: number
): number {
  const maxDocId = documents.reduce(
    (max, doc) => (Number.isInteger(doc.docId) ? Math.max(max, doc.docId) : max),
    DEFAULT_STARTING_ID - 1
  );
  const candidate =
    typeof candidateNextId === "number" && Number.isInteger(candidateNextId)
      ? candidateNextId
      : DEFAULT_STARTING_ID;
  return Math.max(DEFAULT_STARTING_ID, candidate, maxDocId + 1);
}

export function readBrowserLedger(): BrowserLedgerState {
  if (typeof window === "undefined") {
    return createEmptyBrowserLedger();
  }
  try {
    const raw = window.localStorage.getItem(BROWSER_LEDGER_STORAGE_KEY);
    if (!raw) {
      return createEmptyBrowserLedger();
    }
    const parsed = JSON.parse(raw) as Partial<BrowserLedgerState>;
    const documents = Array.isArray(parsed.documents)
      ? parsed.documents.filter(
          (item): item is BrowserLedgerRecord =>
            Boolean(item) &&
            typeof item.id === "string" &&
            typeof item.docId === "number" &&
            Boolean(item.metadata)
        )
      : [];
    return {
      version: 1,
      nextId: computeNextId(documents, parsed.nextId),
      updatedAt:
        typeof parsed.updatedAt === "string"
          ? parsed.updatedAt
          : new Date().toISOString(),
      documents: [...documents].sort((a, b) => a.docId - b.docId),
    };
  } catch {
    return createEmptyBrowserLedger();
  }
}

export function writeBrowserLedger(
  documents: BrowserLedgerRecord[],
  nextId: number
): BrowserLedgerState {
  const sorted = [...documents].sort((a, b) => a.docId - b.docId);
  const normalized: BrowserLedgerState = {
    version: 1,
    nextId: computeNextId(sorted, nextId),
    updatedAt: new Date().toISOString(),
    documents: sorted,
  };
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(
        BROWSER_LEDGER_STORAGE_KEY,
        JSON.stringify(normalized)
      );
    } catch {
      // Prezri napako lokalne shrambe (npr. zasebni način ali polna kvota)
    }
  }
  return normalized;
}

export function clearBrowserLedger(): void {
  if (typeof window === "undefined") return;
  try {
    window.localStorage.removeItem(BROWSER_LEDGER_STORAGE_KEY);
  } catch {
    // Prezri napako brisanja lokalne shrambe
  }
}

function openBrowserFilesDb(): Promise<IDBDatabase | null> {
  if (typeof window === "undefined" || !("indexedDB" in window)) {
    return Promise.resolve(null);
  }
  return new Promise((resolve) => {
    try {
      const request = window.indexedDB.open(BROWSER_FILES_DB_NAME, 1);
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(BROWSER_FILES_STORE_NAME)) {
          db.createObjectStore(BROWSER_FILES_STORE_NAME, { keyPath: "uid" });
        }
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => resolve(null);
      request.onblocked = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function saveBrowserFileBytes(
  uid: string,
  fileName: string,
  mimeType: string,
  bytes: Uint8Array
): Promise<void> {
  const db = await openBrowserFilesDb();
  if (!db) return;
  try {
    await new Promise<void>((resolve) => {
      const tx = db.transaction(BROWSER_FILES_STORE_NAME, "readwrite");
      const store = tx.objectStore(BROWSER_FILES_STORE_NAME);
      store.put({
        uid,
        fileName,
        mimeType,
        bytes: bytes.slice(),
      } satisfies StoredBrowserFile);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
      tx.onabort = () => resolve();
    });
  } catch {
    // Prezri napako IndexedDB
  } finally {
    db.close();
  }
}

export async function getBrowserFileBytes(
  uid: string
): Promise<{ bytes: Uint8Array; fileName: string; mimeType: string } | null> {
  const db = await openBrowserFilesDb();
  if (!db) return null;
  try {
    return await new Promise((resolve) => {
      const tx = db.transaction(BROWSER_FILES_STORE_NAME, "readonly");
      const store = tx.objectStore(BROWSER_FILES_STORE_NAME);
      const req = store.get(uid);
      req.onsuccess = () => {
        const result = req.result as Partial<StoredBrowserFile> | undefined;
        if (!result || !result.bytes) {
          resolve(null);
          return;
        }
        const rawBytes =
          result.bytes instanceof Uint8Array
            ? result.bytes
            : new Uint8Array(result.bytes as ArrayBuffer);
        resolve({
          bytes: rawBytes.slice(),
          fileName: result.fileName || "dokument.pdf",
          mimeType: result.mimeType || "application/pdf",
        });
      };
      req.onerror = () => resolve(null);
      tx.onabort = () => resolve(null);
    });
  } catch {
    return null;
  } finally {
    db.close();
  }
}

export async function deleteBrowserFileBytes(uid: string): Promise<void> {
  const db = await openBrowserFilesDb();
  if (!db) return;
  try {
    await new Promise<void>((resolve) => {
      const tx = db.transaction(BROWSER_FILES_STORE_NAME, "readwrite");
      tx.objectStore(BROWSER_FILES_STORE_NAME).delete(uid);
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
      tx.onabort = () => resolve();
    });
  } catch {
    // Prezri napako IndexedDB
  } finally {
    db.close();
  }
}

export async function clearAllBrowserFileBytes(): Promise<void> {
  const db = await openBrowserFilesDb();
  if (!db) return;
  try {
    await new Promise<void>((resolve) => {
      const tx = db.transaction(BROWSER_FILES_STORE_NAME, "readwrite");
      tx.objectStore(BROWSER_FILES_STORE_NAME).clear();
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
      tx.onabort = () => resolve();
    });
  } catch {
    // Prezri napako IndexedDB
  } finally {
    db.close();
  }
}
