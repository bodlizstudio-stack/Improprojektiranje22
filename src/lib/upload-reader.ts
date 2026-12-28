import JSZip from "jszip";
import {
  inspectZipArchiveLimits,
  isUnsafeZipEntryPath,
  MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES,
  readZipEntryBytesSafe,
  ZIP_SLIP_ERROR_MESSAGE,
  ZipLimitError,
} from "@/lib/security/zip-guard";

interface WebkitFileSystemEntry {
  isFile: boolean;
  isDirectory: boolean;
  name: string;
}

interface WebkitFileSystemFileEntry extends WebkitFileSystemEntry {
  isFile: true;
  file: (
    successCallback: (file: File) => void,
    errorCallback?: (error: unknown) => void
  ) => void;
}

interface WebkitFileSystemDirectoryReader {
  readEntries: (
    successCallback: (entries: WebkitFileSystemEntry[]) => void,
    errorCallback?: (error: unknown) => void
  ) => void;
}

interface WebkitFileSystemDirectoryEntry extends WebkitFileSystemEntry {
  isDirectory: true;
  createReader: () => WebkitFileSystemDirectoryReader;
}

/**
 * Zanesljivo prebere binarno vsebino datoteke v spomin tudi na Windows/Chromium,
 * kjer lahko `file.size` ali prvi `arrayBuffer()` ob hitrem vlečenju vrne 0 B.
 */
export async function readFileBytesReliably(file: File): Promise<Uint8Array> {
  try {
    const buf = await file.arrayBuffer();
    if (buf.byteLength > 0) {
      return new Uint8Array(buf);
    }
  } catch {
    // Poskusi z rezervnimi metodami branja spodaj
  }

  if (typeof FileReader !== "undefined") {
    try {
      const readerBuf = await new Promise<ArrayBuffer>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => {
          if (reader.result instanceof ArrayBuffer) {
            resolve(reader.result);
          } else {
            resolve(new ArrayBuffer(0));
          }
        };
        reader.onerror = () => reject(reader.error ?? new Error("FileReader error"));
        reader.readAsArrayBuffer(file);
      });
      if (readerBuf.byteLength > 0) {
        return new Uint8Array(readerBuf);
      }
    } catch {
      // Nadaljuj s kratkim ponovnim poskusom
    }
  }

  await new Promise((resolve) => setTimeout(resolve, 150));
  try {
    const retryBuf = await file.slice().arrayBuffer();
    if (retryBuf.byteLength > 0) {
      return new Uint8Array(retryBuf);
    }
  } catch {
    // Datoteka ostaja nedostopna / prazna
  }

  return new Uint8Array(0);
}

export interface ExpandedZipResult {
  files: Array<{ name: string; bytes: Uint8Array }>;
  emptyFileNames: string[];
}

/**
 * Samodejno razpakira `.zip` arhiv in vrne vse veljavne (neprazne) datoteke
 * ter poimenski seznam morebitnih praznih (0 B) datotek v arhivu.
 */
export async function expandZipArchiveDetailed(
  zipBytes: Uint8Array
): Promise<ExpandedZipResult> {
  const zip = await inspectZipArchiveLimits(zipBytes);
  const files: Array<{ name: string; bytes: Uint8Array }> = [];
  const emptyFileNames: string[] = [];
  let totalExtractedBytes = 0;

  for (const entry of Object.values(zip.files)) {
    if (entry.dir) continue;
    if (isUnsafeZipEntryPath(entry.name)) {
      throw new ZipLimitError(ZIP_SLIP_ERROR_MESSAGE);
    }
    const normalized = entry.name.replace(/\\/g, "/");
    if (
      normalized.startsWith("__MACOSX/") ||
      normalized.includes("/__MACOSX/")
    ) {
      continue;
    }
    const baseName = normalized.split("/").pop()?.trim() || "";
    if (!baseName || baseName.startsWith("._")) {
      continue;
    }

    const bytes = await readZipEntryBytesSafe(entry);
    if (bytes.byteLength === 0) {
      emptyFileNames.push(baseName);
      continue;
    }

    totalExtractedBytes += bytes.byteLength;
    if (totalExtractedBytes > MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES) {
      throw new ZipLimitError(
        `Skupna razpakirana velikost ZIP arhiva presega dovoljeno mejo (${Math.round(
          MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES / (1024 * 1024)
        )} MB).`
      );
    }

    files.push({ name: baseName, bytes });
  }

  return { files, emptyFileNames };
}

/**
 * Samodejno razpakira `.zip` arhiv in vrne vse veljavne (neprazne) datoteke,
 * pri čemer preskoči mape ter skrite sistemske datoteke (`__MACOSX`, `._*`).
 */
export async function expandZipArchiveBytes(
  zipBytes: Uint8Array
): Promise<Array<{ name: string; bytes: Uint8Array }>> {
  const result = await expandZipArchiveDetailed(zipBytes);
  return result.files;
}

/**
 * V zanki prebere VSE bloke vnosov iz `FileSystemDirectoryReader.readEntries()`,
 * dokler `readEntries()` ne vrne praznega seznama `[]` (brskalniki pogosto
 * vrnejo največ 100 vnosov na klic).
 */
export async function readAllDirectoryEntries(
  reader: WebkitFileSystemDirectoryReader
): Promise<WebkitFileSystemEntry[]> {
  const allEntries: WebkitFileSystemEntry[] = [];
  const readBatch = () =>
    new Promise<WebkitFileSystemEntry[]>((resolve) => {
      try {
        reader.readEntries(
          (entries) => resolve(Array.isArray(entries) ? entries : []),
          () => resolve([])
        );
      } catch {
        resolve([]);
      }
    });

  while (true) {
    const batch = await readBatch();
    if (batch.length === 0) break;
    allEntries.push(...batch);
  }

  return allEntries;
}

async function mapWithConcurrency<T, R>(
  items: ReadonlyArray<T>,
  concurrency: number,
  mapper: (item: T, index: number) => Promise<R>
): Promise<R[]> {
  const results = new Array<R>(items.length);
  let nextIndex = 0;
  const workerCount = Math.max(1, Math.min(concurrency, items.length));

  const runWorker = async () => {
    while (true) {
      const idx = nextIndex++;
      if (idx >= items.length) break;
      results[idx] = await mapper(items[idx]!, idx);
    }
  };

  await Promise.all(Array.from({ length: workerCount }, () => runWorker()));
  return results;
}

async function readEntryFilesRecursively(
  entry: WebkitFileSystemEntry
): Promise<File[]> {
  if (entry.isFile) {
    const fileEntry = entry as WebkitFileSystemFileEntry;
    return new Promise<File[]>((resolve) => {
      try {
        fileEntry.file(
          (f) => resolve([f]),
          () => resolve([])
        );
      } catch {
        resolve([]);
      }
    });
  }

  if (entry.isDirectory) {
    const dirEntry = entry as WebkitFileSystemDirectoryEntry;
    const reader = dirEntry.createReader();
    const allChildEntries = await readAllDirectoryEntries(reader);
    if (allChildEntries.length === 0) return [];

    const nested = await mapWithConcurrency(
      allChildEntries,
      16,
      (child) => readEntryFilesRecursively(child)
    );
    const collected: File[] = [];
    for (const files of nested) {
      collected.push(...files);
    }
    return collected;
  }

  return [];
}

/**
 * Sinhrono zajame vse spuščene datoteke ali mape iz `DataTransfer`, preden brskalnik
 * ob prvem `await` sprosti začasne ročaje.
 */
export async function extractDroppedFilesFromDataTransfer(
  dataTransfer: DataTransfer
): Promise<File[]> {
  const fallbackFiles = Array.from(dataTransfer.files ?? []);
  const rawItems = Array.from(dataTransfer.items ?? []);

  const capturedEntries: Array<{
    entry: WebkitFileSystemEntry | null;
    fallbackFile: File | null;
  }> = [];

  for (const item of rawItems) {
    let entry: WebkitFileSystemEntry | null = null;
    let fallbackFile: File | null = null;
    const getter = (
      item as DataTransferItem & {
        webkitGetAsEntry?: () => WebkitFileSystemEntry | null;
      }
    ).webkitGetAsEntry;
    if (typeof getter === "function") {
      try {
        entry = getter.call(item);
      } catch {
        entry = null;
      }
    }
    if (typeof item.getAsFile === "function") {
      try {
        fallbackFile = item.getAsFile();
      } catch {
        fallbackFile = null;
      }
    }
    if (entry || fallbackFile) {
      capturedEntries.push({ entry, fallbackFile });
    }
  }

  if (capturedEntries.length > 0) {
    const nested = await mapWithConcurrency(
      capturedEntries,
      16,
      async (captured) => {
        if (captured.entry) {
          const fromEntry = await readEntryFilesRecursively(captured.entry);
          if (fromEntry.length > 0) return fromEntry;
        }
        return captured.fallbackFile ? [captured.fallbackFile] : [];
      }
    );
    const flattened = nested.flat();
    if (flattened.length > 0) {
      return flattened;
    }
  }

  return fallbackFiles;
}
