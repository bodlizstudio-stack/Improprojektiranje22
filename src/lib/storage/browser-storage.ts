import {
  DEFAULT_GEMINI_MODEL,
  DEFAULT_QUEUE_SPEED,
  isAllowedGeminiModel,
  type AllowedGeminiModel,
  type QueueSpeedMode,
} from "@/lib/ai/types";
import {
  DEFAULT_COMPANIES,
  DEFAULT_FILENAME_RULE,
  FilenameRuleConfigSchema,
  migrateCompaniesRegistry,
  sanitizeCompaniesRegistry,
  type CompanyOption,
  type DocumentMetadata,
  type FilenameRuleConfig,
} from "@/lib/schemas/document";
import { migrateWorkspaceQueueSpeed } from "@/lib/workspace-helpers";

export const PERSISTENT_SETTINGS_STORAGE_KEY = "inpro_persistent_settings_v1";
export const LEGACY_SETTINGS_STORAGE_KEY = "inpro22_workspace_settings_v1";
export const LEGACY_FILENAME_RULE_STORAGE_KEY = "inpro22_filename_rule_v1";
export const BROWSER_LEDGER_STORAGE_KEY = "inpro22_browser_ledger_v1";
export const LINKED_EXCEL_META_STORAGE_KEY = "inpro_linked_excel_meta_v1";
export const LINKED_EXCEL_IDB_UID = "__inpro_linked_excel_v1__";
export const TERMINSKI_PLAN_EXCEL_IDB_UID =
  "__inpro_terminski_plan_excel_v1__";
export const BROWSER_FILES_DB_NAME = "inpro22_browser_files_v1";
export const BROWSER_FILES_STORE_NAME = "files";
export const DEFAULT_STARTING_ID = 70001;

export interface PersistedLinkedExcelMeta {
  fileName: string;
  fileSizeBytes: number;
  sheetName: string;
  existingRows: number;
  maxId: number | null;
  nextId: number;
  hasIssueDateColumn: boolean;
  issueDateColumnHeader: string | null;
  issueDateColumnLetter: string | null;
  willAddIssueDateColumn: boolean;
  updatedAt: string;
}

export type StorageLike = Pick<Storage, "getItem" | "setItem" | "removeItem">;

export interface PersistentWorkspaceSettings {
  version: 1;
  nextId: number;
  companies: CompanyOption[];
  geminiModel: AllowedGeminiModel;
  queueSpeed: QueueSpeedMode;
  namingRule: FilenameRuleConfig;
  updatedAt: string;
}

export interface BrowserLedgerRecord {
  id: string;
  docId: number;
  metadata: DocumentMetadata;
  originalFileName: string;
  fileSizeBytes: number | null;
  extractedTextPreview?: string | null;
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

function resolveStorage(storage?: StorageLike | null): StorageLike | null {
  if (storage !== undefined) return storage;
  if (typeof window === "undefined") return null;
  try {
    return window.localStorage;
  } catch {
    return null;
  }
}

export function createDefaultPersistentSettings(): PersistentWorkspaceSettings {
  return {
    version: 1,
    nextId: DEFAULT_STARTING_ID,
    companies: DEFAULT_COMPANIES.map((c) => ({
      code: c.code,
      name: c.name,
      aliases: [...c.aliases],
    })),
    geminiModel: DEFAULT_GEMINI_MODEL,
    queueSpeed: DEFAULT_QUEUE_SPEED,
    namingRule: { ...DEFAULT_FILENAME_RULE },
    updatedAt: new Date().toISOString(),
  };
}

function normalizePositiveInt(value: unknown): number | null {
  if (typeof value === "number" && Number.isInteger(value) && value >= 1) {
    return value;
  }
  return null;
}

function normalizeQueueSpeed(value: unknown): QueueSpeedMode {
  if (value === "auto" || value === "fast" || value === "free_safe") {
    return value;
  }
  return DEFAULT_QUEUE_SPEED;
}

function normalizePersistentSettings(
  raw: Partial<PersistentWorkspaceSettings> | null | undefined,
  fallback?: PersistentWorkspaceSettings
): PersistentWorkspaceSettings {
  const base = fallback ?? createDefaultPersistentSettings();
  const nextId = normalizePositiveInt(raw?.nextId) ?? base.nextId;
  const companies =
    Array.isArray(raw?.companies) && raw.companies.length > 0
      ? sanitizeCompaniesRegistry(raw.companies)
      : base.companies;
  const geminiModel =
    typeof raw?.geminiModel === "string" &&
    isAllowedGeminiModel(raw.geminiModel)
      ? raw.geminiModel
      : base.geminiModel;
  const queueSpeed =
    raw?.queueSpeed !== undefined
      ? normalizeQueueSpeed(raw.queueSpeed)
      : base.queueSpeed;
  let namingRule = base.namingRule;
  if (raw?.namingRule) {
    const parsedRule = FilenameRuleConfigSchema.safeParse(raw.namingRule);
    if (parsedRule.success) {
      namingRule = parsedRule.data;
    }
  }
  return {
    version: 1,
    nextId,
    companies,
    geminiModel,
    queueSpeed,
    namingRule,
    updatedAt:
      typeof raw?.updatedAt === "string" && raw.updatedAt
        ? raw.updatedAt
        : new Date().toISOString(),
  };
}

/**
 * Prebere enotni trajni ključ `inpro_persistent_settings_v1`.
 * Če še ne obstaja, enkrat varno migrira podatke iz starejših ključev
 * (`inpro22_workspace_settings_v1`, `inpro22_filename_rule_v1`, `inpro22_browser_ledger_v1`)
 * in pri tem NIKOLI ne prepiše višjega `nextId` z `70001`.
 */
export function readPersistentSettings(
  storage?: StorageLike | null
): { settings: PersistentWorkspaceSettings; foundInStorage: boolean; migrated: boolean } {
  const store = resolveStorage(storage);
  if (!store) {
    return {
      settings: createDefaultPersistentSettings(),
      foundInStorage: false,
      migrated: false,
    };
  }

  try {
    const rawPrimary = store.getItem(PERSISTENT_SETTINGS_STORAGE_KEY);
    if (rawPrimary) {
      const parsed = JSON.parse(
        rawPrimary
      ) as Partial<PersistentWorkspaceSettings>;
      return {
        settings: normalizePersistentSettings(parsed),
        foundInStorage: true,
        migrated: false,
      };
    }
  } catch {
    // Poskusi varno migracijo iz starejših ključev spodaj
  }

  // Migracija iz starejših ključev (enkratna, samo ko nov ključ še ne obstaja)
  const defaults = createDefaultPersistentSettings();
  let hasLegacyData = false;
  let migratedNextId: number | null = null;
  let migratedCompanies: CompanyOption[] = defaults.companies;
  let migratedModel: AllowedGeminiModel = defaults.geminiModel;
  let migratedSpeed: QueueSpeedMode = defaults.queueSpeed;
  let migratedRule: FilenameRuleConfig = defaults.namingRule;

  try {
    const rawLegacySettings = store.getItem(LEGACY_SETTINGS_STORAGE_KEY);
    if (rawLegacySettings) {
      hasLegacyData = true;
      const parsed = JSON.parse(rawLegacySettings) as {
        startingId?: unknown;
        nextId?: unknown;
        companies?: CompanyOption[];
        companiesMigrationVersion?: number;
        geminiModel?: unknown;
        queueSpeed?: unknown;
        queueSpeedMigrationVersion?: unknown;
      };
      const legacyId =
        normalizePositiveInt(parsed.nextId) ??
        normalizePositiveInt(parsed.startingId);
      if (legacyId !== null) {
        migratedNextId =
          migratedNextId === null ? legacyId : Math.max(migratedNextId, legacyId);
      }
      if (Array.isArray(parsed.companies) && parsed.companies.length > 0) {
        migratedCompanies =
          parsed.companiesMigrationVersion === 2
            ? sanitizeCompaniesRegistry(parsed.companies)
            : migrateCompaniesRegistry(parsed.companies).companies;
      }
      if (
        typeof parsed.geminiModel === "string" &&
        isAllowedGeminiModel(parsed.geminiModel)
      ) {
        migratedModel = parsed.geminiModel;
      }
      migratedSpeed = migrateWorkspaceQueueSpeed(parsed).queueSpeed;
    }
  } catch {
    // Prezri poškodovan stari ključ
  }

  try {
    const rawLegacyRule = store.getItem(LEGACY_FILENAME_RULE_STORAGE_KEY);
    if (rawLegacyRule) {
      const parsedRule = FilenameRuleConfigSchema.safeParse(
        JSON.parse(rawLegacyRule)
      );
      if (parsedRule.success) {
        hasLegacyData = true;
        migratedRule = parsedRule.data;
      }
    }
  } catch {
    // Prezri poškodovan stari ključ pravila
  }

  try {
    const rawLedger = store.getItem(BROWSER_LEDGER_STORAGE_KEY);
    if (rawLedger) {
      hasLegacyData = true;
      const parsedLedger = JSON.parse(rawLedger) as Partial<BrowserLedgerState>;
      const ledgerNextId = normalizePositiveInt(parsedLedger.nextId);
      if (ledgerNextId !== null) {
        migratedNextId =
          migratedNextId === null
            ? ledgerNextId
            : Math.max(migratedNextId, ledgerNextId);
      }
      if (Array.isArray(parsedLedger.documents)) {
        const maxDocId = parsedLedger.documents.reduce(
          (max, doc) =>
            doc && typeof doc.docId === "number" && Number.isInteger(doc.docId)
              ? Math.max(max, doc.docId)
              : max,
          0
        );
        if (maxDocId >= 1) {
          migratedNextId =
            migratedNextId === null
              ? maxDocId + 1
              : Math.max(migratedNextId, maxDocId + 1);
        }
      }
    }
  } catch {
    // Prezri poškodovan ledger
  }

  const resolvedSettings: PersistentWorkspaceSettings = {
    version: 1,
    nextId: migratedNextId ?? DEFAULT_STARTING_ID,
    companies: migratedCompanies,
    geminiModel: migratedModel,
    queueSpeed: migratedSpeed,
    namingRule: migratedRule,
    updatedAt: new Date().toISOString(),
  };

  if (hasLegacyData) {
    try {
      store.setItem(
        PERSISTENT_SETTINGS_STORAGE_KEY,
        JSON.stringify(resolvedSettings)
      );
    } catch {
      // Prezri napako shrambe
    }
  }

  return {
    settings: resolvedSettings,
    foundInStorage: hasLegacyData,
    migrated: hasLegacyData,
  };
}

export function writePersistentSettings(
  input: Omit<PersistentWorkspaceSettings, "version" | "updatedAt"> & {
    updatedAt?: string;
  },
  storage?: StorageLike | null
): PersistentWorkspaceSettings {
  const normalized = normalizePersistentSettings({
    ...input,
    version: 1,
    updatedAt: input.updatedAt ?? new Date().toISOString(),
  });
  const store = resolveStorage(storage);
  if (store) {
    try {
      store.setItem(
        PERSISTENT_SETTINGS_STORAGE_KEY,
        JSON.stringify(normalized)
      );
    } catch {
      // Prezri napako shrambe
    }
  }
  return normalized;
}

export function updatePersistentSettings(
  patch: Partial<Omit<PersistentWorkspaceSettings, "version" | "updatedAt">>,
  storage?: StorageLike | null
): PersistentWorkspaceSettings {
  const current = readPersistentSettings(storage).settings;
  const merged = normalizePersistentSettings(
    {
      ...current,
      ...patch,
      updatedAt: new Date().toISOString(),
    },
    current
  );
  const store = resolveStorage(storage);
  if (store) {
    try {
      store.setItem(PERSISTENT_SETTINGS_STORAGE_KEY, JSON.stringify(merged));
    } catch {
      // Prezri napako shrambe
    }
  }
  return merged;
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
  const hasCandidate =
    typeof candidateNextId === "number" &&
    Number.isInteger(candidateNextId) &&
    candidateNextId >= 1;
  const candidate = hasCandidate ? candidateNextId : DEFAULT_STARTING_ID;
  if (documents.length === 0) {
    return candidate;
  }
  const maxDocId = documents.reduce(
    (max, doc) => (Number.isInteger(doc.docId) ? Math.max(max, doc.docId) : max),
    0
  );
  return Math.max(candidate, maxDocId + 1);
}

export function readBrowserLedger(
  storage?: StorageLike | null
): BrowserLedgerState {
  const store = resolveStorage(storage);
  if (!store) {
    return createEmptyBrowserLedger();
  }
  try {
    const raw = store.getItem(BROWSER_LEDGER_STORAGE_KEY);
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
  nextId: number,
  storage?: StorageLike | null
): BrowserLedgerState {
  const sorted = [...documents].sort((a, b) => a.docId - b.docId);
  const normalized: BrowserLedgerState = {
    version: 1,
    nextId: computeNextId(sorted, nextId),
    updatedAt: new Date().toISOString(),
    documents: sorted,
  };
  const store = resolveStorage(storage);
  if (store) {
    try {
      store.setItem(BROWSER_LEDGER_STORAGE_KEY, JSON.stringify(normalized));
    } catch {
      // Prezri napako lokalne shrambe (npr. zasebni način ali polna kvota)
    }
  }
  return normalized;
}

export function clearBrowserLedger(storage?: StorageLike | null): void {
  const store = resolveStorage(storage);
  if (!store) return;
  try {
    store.removeItem(BROWSER_LEDGER_STORAGE_KEY);
  } catch {
    // Prezri napako brisanja lokalne shrambe
  }
}

/**
 * Shrani samo lahke metapodatke povezanega Excela v `localStorage` (~300 B, NIKOLI binarne datoteke!)
 * ter surove bajte `.xlsx` datoteke izključno v `IndexedDB`.
 */
export async function saveLinkedExcelInBrowser(
  meta: Omit<PersistedLinkedExcelMeta, "updatedAt"> & { updatedAt?: string },
  bytes: Uint8Array,
  storage?: StorageLike | null
): Promise<PersistedLinkedExcelMeta> {
  const normalizedMeta: PersistedLinkedExcelMeta = {
    fileName: meta.fileName,
    fileSizeBytes: meta.fileSizeBytes || bytes.byteLength,
    sheetName: meta.sheetName,
    existingRows: meta.existingRows,
    maxId: meta.maxId,
    nextId: meta.nextId,
    hasIssueDateColumn: Boolean(meta.hasIssueDateColumn),
    issueDateColumnHeader: meta.issueDateColumnHeader ?? "DATUM DOKUMENTA",
    issueDateColumnLetter: meta.issueDateColumnLetter ?? "P",
    willAddIssueDateColumn: Boolean(meta.willAddIssueDateColumn),
    updatedAt: meta.updatedAt ?? new Date().toISOString(),
  };

  await saveBrowserFileBytes(
    LINKED_EXCEL_IDB_UID,
    normalizedMeta.fileName,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    bytes
  );

  const store = resolveStorage(storage);
  if (store) {
    try {
      store.setItem(
        LINKED_EXCEL_META_STORAGE_KEY,
        JSON.stringify(normalizedMeta)
      );
    } catch {
      // Prezri napako lokalne shrambe
    }
  }

  return normalizedMeta;
}

export function readLinkedExcelMetaOnly(
  storage?: StorageLike | null
): PersistedLinkedExcelMeta | null {
  const store = resolveStorage(storage);
  if (!store) return null;
  try {
    const raw = store.getItem(LINKED_EXCEL_META_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<PersistedLinkedExcelMeta>;
    if (
      !parsed ||
      typeof parsed.fileName !== "string" ||
      typeof parsed.nextId !== "number"
    ) {
      return null;
    }
    return {
      fileName: parsed.fileName,
      fileSizeBytes:
        typeof parsed.fileSizeBytes === "number" ? parsed.fileSizeBytes : 0,
      sheetName:
        typeof parsed.sheetName === "string" && parsed.sheetName
          ? parsed.sheetName
          : "List1",
      existingRows:
        typeof parsed.existingRows === "number" ? parsed.existingRows : 0,
      maxId: typeof parsed.maxId === "number" ? parsed.maxId : null,
      nextId: parsed.nextId,
      hasIssueDateColumn: Boolean(parsed.hasIssueDateColumn),
      issueDateColumnHeader: parsed.issueDateColumnHeader ?? "DATUM DOKUMENTA",
      issueDateColumnLetter: parsed.issueDateColumnLetter ?? "P",
      willAddIssueDateColumn: Boolean(parsed.willAddIssueDateColumn),
      updatedAt:
        typeof parsed.updatedAt === "string"
          ? parsed.updatedAt
          : new Date().toISOString(),
    };
  } catch {
    return null;
  }
}

export function clearLinkedExcelMetaOnly(storage?: StorageLike | null): void {
  const store = resolveStorage(storage);
  if (!store) return;
  try {
    store.removeItem(LINKED_EXCEL_META_STORAGE_KEY);
  } catch {
    // Prezri napako brisanja
  }
}

export async function loadLinkedExcelFromBrowser(
  storage?: StorageLike | null
): Promise<{ meta: PersistedLinkedExcelMeta; bytes: Uint8Array } | null> {
  const meta = readLinkedExcelMetaOnly(storage);
  if (!meta) return null;
  const stored = await getBrowserFileBytes(LINKED_EXCEL_IDB_UID);
  if (!stored || stored.bytes.byteLength === 0) {
    clearLinkedExcelMetaOnly(storage);
    return null;
  }
  return {
    meta: {
      ...meta,
      fileSizeBytes: stored.bytes.byteLength,
    },
    bytes: stored.bytes,
  };
}

export async function clearLinkedExcelFromBrowser(
  storage?: StorageLike | null
): Promise<void> {
  clearLinkedExcelMetaOnly(storage);
  await deleteBrowserFileBytes(LINKED_EXCEL_IDB_UID);
}

/**
 * Ob odjavi iz spletnega načina počisti izključno začasni seznam dokumentov,
 * metapodatke povezanega Excela in binarne datoteke v IndexedDB.
 * Trajnih nastavitev (`inpro_persistent_settings_v1`) NIKOLI ne briše.
 */
export async function clearBrowserTemporaryWorkspaceData(
  storage?: StorageLike | null
): Promise<void> {
  clearBrowserLedger(storage);
  clearLinkedExcelMetaOnly(storage);
  await clearAllBrowserFileBytes();
}

let cachedDbPromise: Promise<IDBDatabase | null> | null = null;
let writeQueuePromise: Promise<void> = Promise.resolve();

function openBrowserFilesDb(): Promise<IDBDatabase | null> {
  if (typeof window === "undefined" || !("indexedDB" in window)) {
    return Promise.resolve(null);
  }
  if (cachedDbPromise) {
    return cachedDbPromise;
  }
  cachedDbPromise = new Promise((resolve) => {
    try {
      const request = window.indexedDB.open(BROWSER_FILES_DB_NAME, 1);
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(BROWSER_FILES_STORE_NAME)) {
          db.createObjectStore(BROWSER_FILES_STORE_NAME, { keyPath: "uid" });
        }
      };
      request.onsuccess = () => {
        const db = request.result;
        db.onversionchange = () => {
          db.close();
          cachedDbPromise = null;
        };
        db.onclose = () => {
          cachedDbPromise = null;
        };
        resolve(db);
      };
      request.onerror = () => {
        cachedDbPromise = null;
        resolve(null);
      };
      request.onblocked = () => {
        cachedDbPromise = null;
        resolve(null);
      };
    } catch {
      cachedDbPromise = null;
      resolve(null);
    }
  });
  return cachedDbPromise;
}

function enqueueDbWrite(task: () => Promise<void>): Promise<void> {
  const next = writeQueuePromise.then(task, task);
  writeQueuePromise = next.catch(() => {});
  return next;
}

async function putChunkInIndexedDb(entries: StoredBrowserFile[]): Promise<void> {
  if (entries.length === 0) return;
  const db = await openBrowserFilesDb();
  if (!db) return;
  try {
    await new Promise<void>((resolve) => {
      const tx = db.transaction(BROWSER_FILES_STORE_NAME, "readwrite");
      const store = tx.objectStore(BROWSER_FILES_STORE_NAME);
      for (const entry of entries) {
        store.put({
          uid: entry.uid,
          fileName: entry.fileName,
          mimeType: entry.mimeType,
          bytes: entry.bytes.slice(),
        } satisfies StoredBrowserFile);
      }
      tx.oncomplete = () => resolve();
      tx.onerror = () => resolve();
      tx.onabort = () => resolve();
    });
  } catch {
    cachedDbPromise = null;
  }
}

export async function saveBrowserFileBytes(
  uid: string,
  fileName: string,
  mimeType: string,
  bytes: Uint8Array
): Promise<void> {
  await enqueueDbWrite(() =>
    putChunkInIndexedDb([{ uid, fileName, mimeType, bytes }])
  );
}

/**
 * Zaporedno shrani več datotek v IndexedDB v manjših transakcijah,
 * da se transakcije pri velikih bulk paketih ne sesujejo.
 */
export async function saveBrowserFilesBatch(
  entries: StoredBrowserFile[],
  chunkSize = 5
): Promise<void> {
  if (entries.length === 0) return;
  const safeChunkSize = Math.max(1, Math.floor(chunkSize));
  for (let i = 0; i < entries.length; i += safeChunkSize) {
    const chunk = entries.slice(i, i + safeChunkSize);
    await enqueueDbWrite(() => putChunkInIndexedDb(chunk));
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
    cachedDbPromise = null;
    return null;
  }
}

export async function deleteBrowserFileBytes(uid: string): Promise<void> {
  await enqueueDbWrite(async () => {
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
      cachedDbPromise = null;
    }
  });
}

export async function clearAllBrowserFileBytes(): Promise<void> {
  await enqueueDbWrite(async () => {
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
      cachedDbPromise = null;
    }
  });
}
