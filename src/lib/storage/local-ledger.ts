import crypto from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";
import {
  normalizeCurrencyCode,
  type DocumentMetadata,
  type ValutaDokumenta,
} from "@/lib/schemas/document";
import { extractSafeFileExtension } from "@/lib/security/pdf-validator";
import { getLocalDataDir } from "./local-data-dir";

export interface LocalDocumentRecord {
  id: string;
  docId: number;
  datumA: string;
  datumPrejema: string;
  datumDokumenta?: string;
  mesecObracuna: string;
  vrstaDokumenta: DocumentMetadata["vrstaDokumenta"];
  podjetje: string;
  sifraPodjetja: string;
  stInterneFakture: string;
  stDobaviteljeveFakture: string;
  naslovnik: string;
  vrstaStoritve: string;
  neto: number | null;
  ddv: number | null;
  bruto: number | null;
  valuta?: ValutaDokumenta;
  placano: DocumentMetadata["placano"];
  zalozenaSredstva: DocumentMetadata["zalozenaSredstva"];
  vkljuciVTerminskiPlan?: boolean;
  imeDatotekePoMeri?: string;
  originalFileName: string;
  generatedFileName: string;
  fileExtension?: string;
  localArchiveRelPath: string | null;
  fileSizeBytes: number | null;
  createdAt: string;
  updatedAt: string;
}

export interface LocalLedgerFile {
  version: 1;
  nextId: number;
  updatedAt: string;
  documents: LocalDocumentRecord[];
}

const DEFAULT_STARTING_ID = 70001;
const UUID_REGEX =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

let ledgerQueue: Promise<unknown> = Promise.resolve();

function withLedgerLock<T>(fn: () => Promise<T>): Promise<T> {
  const run = ledgerQueue.then(fn, fn);
  ledgerQueue = run.then(
    () => undefined,
    () => undefined
  );
  return run;
}

export function getLedgerFilePath(customPath?: string): string {
  if (customPath) return path.resolve(customPath);
  return path.join(getLocalDataDir(), "evidenca.json");
}

function createEmptyLedger(): LocalLedgerFile {
  return {
    version: 1,
    nextId: DEFAULT_STARTING_ID,
    updatedAt: new Date().toISOString(),
    documents: [],
  };
}

function computeNextId(
  documents: LocalDocumentRecord[],
  currentNextId?: number
): number {
  const hasCandidate =
    typeof currentNextId === "number" &&
    Number.isInteger(currentNextId) &&
    currentNextId >= 1;
  const candidate = hasCandidate ? currentNextId : DEFAULT_STARTING_ID;
  if (documents.length === 0) {
    return candidate;
  }
  const maxDocId = documents.reduce(
    (max, doc) => (Number.isInteger(doc.docId) ? Math.max(max, doc.docId) : max),
    0
  );
  return Math.max(candidate, maxDocId + 1);
}

/**
 * Atomsko posodobi ročno nastavljeni `nextId` v lokalni evidenci (`./data/evidenca.json`),
 * ne da bi spreminjal obstoječe dokumente.
 */
export async function setLocalLedgerNextId(
  nextId: number,
  customPath?: string
): Promise<number> {
  if (!Number.isInteger(nextId) || nextId < 1) {
    const ledger = await readLedger(customPath);
    return ledger.nextId;
  }
  return withLedgerLock(async () => {
    const ledger = await readLedger(customPath);
    const updated: LocalLedgerFile = {
      ...ledger,
      nextId,
      updatedAt: new Date().toISOString(),
    };
    const filePath = getLedgerFilePath(customPath);
    const dir = path.dirname(filePath);
    await fs.mkdir(dir, { recursive: true });
    const tmpPath = path.join(
      dir,
      `.evidenca.${process.pid}.${crypto.randomUUID()}.tmp`
    );
    await fs.writeFile(tmpPath, JSON.stringify(updated, null, 2), "utf8");
    try {
      await fs.rename(tmpPath, filePath);
    } catch (renameErr) {
      const code =
        renameErr && typeof renameErr === "object" && "code" in renameErr
          ? String((renameErr as { code?: unknown }).code)
          : "";
      if (code === "EPERM" || code === "EEXIST") {
        await fs.copyFile(tmpPath, filePath);
        await fs.unlink(tmpPath).catch(() => {});
      } else {
        await fs.unlink(tmpPath).catch(() => {});
        throw renameErr;
      }
    }
    return updated.nextId;
  });
}

export async function readLedger(
  customPath?: string
): Promise<LocalLedgerFile> {
  const filePath = getLedgerFilePath(customPath);
  try {
    const raw = await fs.readFile(filePath, "utf8");
    const parsed = JSON.parse(raw) as Partial<LocalLedgerFile>;
    const documents = Array.isArray(parsed.documents)
      ? parsed.documents.map((doc) => ({
          ...doc,
          datumDokumenta:
            typeof doc.datumDokumenta === "string"
              ? doc.datumDokumenta
              : typeof (doc as { datumIzdaje?: unknown }).datumIzdaje === "string"
              ? String((doc as { datumIzdaje?: unknown }).datumIzdaje)
              : "",
          valuta: normalizeCurrencyCode(doc.valuta),
          vkljuciVTerminskiPlan: Boolean(doc.vkljuciVTerminskiPlan),
          imeDatotekePoMeri:
            typeof doc.imeDatotekePoMeri === "string"
              ? doc.imeDatotekePoMeri
              : "",
        }))
      : [];
    return {
      version: 1,
      nextId: computeNextId(documents, parsed.nextId),
      updatedAt:
        typeof parsed.updatedAt === "string"
          ? parsed.updatedAt
          : new Date().toISOString(),
      documents,
    };
  } catch (err) {
    if (
      err &&
      typeof err === "object" &&
      "code" in err &&
      (err as { code?: string }).code === "ENOENT"
    ) {
      return createEmptyLedger();
    }
    throw err;
  }
}

async function writeLedgerAtomic(
  ledger: LocalLedgerFile,
  customPath?: string
): Promise<void> {
  const filePath = getLedgerFilePath(customPath);
  const dir = path.dirname(filePath);
  await fs.mkdir(dir, { recursive: true });

  const normalized: LocalLedgerFile = {
    version: 1,
    nextId: computeNextId(ledger.documents, ledger.nextId),
    updatedAt: new Date().toISOString(),
    documents: [...ledger.documents].sort((a, b) => a.docId - b.docId),
  };

  const tmpPath = path.join(
    dir,
    `.evidenca.${process.pid}.${crypto.randomUUID()}.tmp`
  );
  const content = JSON.stringify(normalized, null, 2);

  await fs.writeFile(tmpPath, content, "utf8");
  try {
    await fs.rename(tmpPath, filePath);
  } catch (renameErr) {
    const code =
      renameErr && typeof renameErr === "object" && "code" in renameErr
        ? String((renameErr as { code?: unknown }).code)
        : "";
    if (code === "EPERM" || code === "EEXIST") {
      await fs.copyFile(tmpPath, filePath);
      await fs.unlink(tmpPath).catch(() => {});
    } else {
      await fs.unlink(tmpPath).catch(() => {});
      throw renameErr;
    }
  }
}

function matchesIdentifier(
  record: LocalDocumentRecord,
  idOrDocId: string
): boolean {
  const trimmed = idOrDocId.trim();
  if (UUID_REGEX.test(trimmed)) {
    return record.id === trimmed;
  }
  if (/^\d+$/.test(trimmed)) {
    const num = Number(trimmed);
    return Number.isSafeInteger(num) && record.docId === num;
  }
  return false;
}

export function isValidDocumentIdentifier(idOrDocId: string): boolean {
  const trimmed = idOrDocId.trim();
  if (UUID_REGEX.test(trimmed)) return true;
  if (/^\d+$/.test(trimmed)) {
    const num = Number(trimmed);
    return Number.isSafeInteger(num) && num >= 1;
  }
  return false;
}

export async function listLocalDocuments(
  customPath?: string
): Promise<{ documents: LocalDocumentRecord[]; nextId: number }> {
  const ledger = await readLedger(customPath);
  return {
    documents: [...ledger.documents].sort((a, b) => a.docId - b.docId),
    nextId: ledger.nextId,
  };
}

export async function findLocalDocument(
  idOrDocId: string,
  customPath?: string
): Promise<LocalDocumentRecord | null> {
  if (!isValidDocumentIdentifier(idOrDocId)) return null;
  const ledger = await readLedger(customPath);
  return ledger.documents.find((d) => matchesIdentifier(d, idOrDocId)) ?? null;
}

export async function upsertLocalDocument(
  input: {
    metadata: Omit<DocumentMetadata, "vkljuciVTerminskiPlan"> & {
      vkljuciVTerminskiPlan?: boolean;
    };
    originalFileName: string;
    generatedFileName: string;
    localArchiveRelPath: string | null;
    fileSizeBytes: number | null;
  },
  customPath?: string
): Promise<{
  record: LocalDocumentRecord;
  previousRecord: LocalDocumentRecord | null;
  nextId: number;
}> {
  return withLedgerLock(async () => {
    const ledger = await readLedger(customPath);
    const now = new Date().toISOString();
    const existingIdx = ledger.documents.findIndex(
      (d) => d.docId === input.metadata.id
    );
    const previousRecord =
      existingIdx >= 0 ? ledger.documents[existingIdx]! : null;

    const record: LocalDocumentRecord = {
      id: previousRecord?.id ?? crypto.randomUUID(),
      docId: input.metadata.id,
      datumA: input.metadata.datumA,
      datumPrejema: input.metadata.datumPrejema,
      datumDokumenta: input.metadata.datumDokumenta ?? "",
      mesecObracuna: input.metadata.mesecObracuna,
      vrstaDokumenta: input.metadata.vrstaDokumenta,
      podjetje: input.metadata.podjetje,
      sifraPodjetja: input.metadata.sifraPodjetja,
      stInterneFakture: input.metadata.stInterneFakture,
      stDobaviteljeveFakture: input.metadata.stDobaviteljeveFakture,
      naslovnik: input.metadata.naslovnik,
      vrstaStoritve: input.metadata.vrstaStoritve,
      neto: input.metadata.neto,
      ddv: input.metadata.ddv,
      bruto: input.metadata.bruto,
      valuta: normalizeCurrencyCode(input.metadata.valuta),
      placano: input.metadata.placano,
      zalozenaSredstva: input.metadata.zalozenaSredstva,
      vkljuciVTerminskiPlan: Boolean(input.metadata.vkljuciVTerminskiPlan),
      imeDatotekePoMeri: input.metadata.imeDatotekePoMeri ?? "",
      originalFileName: input.originalFileName,
      generatedFileName: input.generatedFileName,
      fileExtension:
        input.metadata.fileExtension ||
        extractSafeFileExtension(input.originalFileName) ||
        previousRecord?.fileExtension ||
        ".pdf",
      localArchiveRelPath:
        input.localArchiveRelPath ??
        previousRecord?.localArchiveRelPath ??
        null,
      fileSizeBytes: input.fileSizeBytes ?? previousRecord?.fileSizeBytes ?? null,
      createdAt: previousRecord?.createdAt ?? now,
      updatedAt: now,
    };

    if (existingIdx >= 0) {
      ledger.documents[existingIdx] = record;
    } else {
      ledger.documents.push(record);
    }

    ledger.nextId = computeNextId(ledger.documents, ledger.nextId);
    await writeLedgerAtomic(ledger, customPath);

    return {
      record,
      previousRecord,
      nextId: ledger.nextId,
    };
  });
}

export async function updateLocalDocument(
  idOrDocId: string,
  updater: (
    current: LocalDocumentRecord
  ) => LocalDocumentRecord | Promise<LocalDocumentRecord>,
  customPath?: string
): Promise<{
  record: LocalDocumentRecord;
  previousRecord: LocalDocumentRecord;
  nextId: number;
} | null> {
  if (!isValidDocumentIdentifier(idOrDocId)) return null;

  return withLedgerLock(async () => {
    const ledger = await readLedger(customPath);
    const idx = ledger.documents.findIndex((d) =>
      matchesIdentifier(d, idOrDocId)
    );
    if (idx < 0) return null;

    const previousRecord = ledger.documents[idx]!;
    const updated = await updater(previousRecord);
    const finalRecord: LocalDocumentRecord = {
      ...updated,
      id: previousRecord.id,
      createdAt: previousRecord.createdAt,
      updatedAt: new Date().toISOString(),
    };

    ledger.documents[idx] = finalRecord;
    ledger.nextId = computeNextId(ledger.documents, ledger.nextId);
    await writeLedgerAtomic(ledger, customPath);

    return {
      record: finalRecord,
      previousRecord,
      nextId: ledger.nextId,
    };
  });
}

export async function deleteLocalDocument(
  idOrDocId: string,
  customPath?: string
): Promise<{ removed: LocalDocumentRecord | null; nextId: number }> {
  if (!isValidDocumentIdentifier(idOrDocId)) {
    const ledger = await readLedger(customPath);
    return { removed: null, nextId: ledger.nextId };
  }

  return withLedgerLock(async () => {
    const ledger = await readLedger(customPath);
    const idx = ledger.documents.findIndex((d) =>
      matchesIdentifier(d, idOrDocId)
    );
    if (idx < 0) {
      return { removed: null, nextId: ledger.nextId };
    }

    const [removed] = ledger.documents.splice(idx, 1);
    ledger.nextId = computeNextId(ledger.documents, ledger.nextId);
    await writeLedgerAtomic(ledger, customPath);

    return { removed: removed ?? null, nextId: ledger.nextId };
  });
}

function formatLocalBackupTimestamp(date: Date): string {
  const pad = (n: number) => String(n).padStart(2, "0");
  const y = date.getFullYear();
  const m = pad(date.getMonth() + 1);
  const d = pad(date.getDate());
  const hh = pad(date.getHours());
  const mm = pad(date.getMinutes());
  const ss = pad(date.getSeconds());
  return `${y}-${m}-${d}_${hh}-${mm}-${ss}`;
}

/**
 * Odstrani le osirotele začasne .evidenca.*.tmp datoteke starejše od 5 minut.
 * Nikoli ne posega v .json datoteke, varnostne kopije ali mape arhiva.
 */
async function cleanupStaleTmpFiles(dirPath: string): Promise<void> {
  const MAX_AGE_MS = 5 * 60 * 1000;
  try {
    const entries = await fs.readdir(dirPath, { withFileTypes: true });
    const now = Date.now();
    for (const entry of entries) {
      if (!entry.isFile()) continue;
      if (!/^\.evidenca\..+\.tmp$/i.test(entry.name)) continue;
      const fullPath = path.join(dirPath, entry.name);
      try {
        const stat = await fs.stat(fullPath);
        if (now - stat.mtimeMs >= MAX_AGE_MS) {
          await fs.unlink(fullPath);
        }
      } catch {
        // Prezri posamezne datoteke, ki jih uporablja drug proces
      }
    }
  } catch {
    // Čiščenje začasnih datotek ne sme prekiniti glavne operacije
  }
}

export interface ArchiveAndClearResult {
  clearedCount: number;
  nextId: number;
  backupFileName: string;
  backupRelPath: string;
}

/**
 * Ustvari varnostno kopijo trenutne evidence v ./data/varnostne_kopije/
 * in izprazni seznam dokumentov ob OBVEZNEM ohranjanju nextId.
 * Nikoli ne briše datotek iz DRIVE_ARCHIVE_DIR ali ./data/arhiv.
 */
export async function archiveAndClearLocalLedger(
  customPath?: string,
  customBackupDir?: string,
  minNextId?: number
): Promise<ArchiveAndClearResult> {
  return withLedgerLock(async () => {
    const filePath = getLedgerFilePath(customPath);
    const dataDir = path.dirname(filePath);
    const backupDir = customBackupDir
      ? path.resolve(customBackupDir)
      : path.join(dataDir, "varnostne_kopije");

    const ledger = await readLedger(customPath);
    const baseNextId = computeNextId(ledger.documents, ledger.nextId);
    const preservedNextId =
      typeof minNextId === "number" && Number.isInteger(minNextId) && minNextId >= 1
        ? Math.max(baseNextId, minNextId)
        : baseNextId;
    const clearedCount = ledger.documents.length;

    await fs.mkdir(backupDir, { recursive: true });

    const stamp = formatLocalBackupTimestamp(new Date());
    let suffix = 0;
    let backupFileName = `evidenca_backup_${stamp}.json`;
    let backupPath = path.join(backupDir, backupFileName);

    const backupPayload: LocalLedgerFile = {
      version: 1,
      nextId: preservedNextId,
      updatedAt: ledger.updatedAt,
      documents: [...ledger.documents].sort((a, b) => a.docId - b.docId),
    };
    const backupContent = JSON.stringify(backupPayload, null, 2);

    while (true) {
      try {
        await fs.writeFile(backupPath, backupContent, {
          encoding: "utf8",
          flag: "wx",
        });
        break;
      } catch (err) {
        const code =
          err && typeof err === "object" && "code" in err
            ? String((err as { code?: unknown }).code)
            : "";
        if (code === "EEXIST" && suffix < 100) {
          suffix += 1;
          backupFileName = `evidenca_backup_${stamp}_${suffix}.json`;
          backupPath = path.join(backupDir, backupFileName);
          continue;
        }
        throw err;
      }
    }

    await writeLedgerAtomic(
      {
        version: 1,
        nextId: preservedNextId,
        updatedAt: new Date().toISOString(),
        documents: [],
      },
      customPath
    );

    await cleanupStaleTmpFiles(dataDir);

    const relFromCwd = path.relative(process.cwd(), backupPath);
    const backupRelPath = (
      relFromCwd && !relFromCwd.startsWith("..") && !path.isAbsolute(relFromCwd)
        ? relFromCwd
        : backupPath
    ).replace(/\\/g, "/");

    return {
      clearedCount,
      nextId: preservedNextId,
      backupFileName,
      backupRelPath,
    };
  });
}
