import JSZip from "jszip";
import {
  inspectZipArchiveLimits,
  MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES,
  readZipEntryBytesSafe,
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

/**
 * Samodejno razpakira `.zip` arhiv in vrne vse veljavne (neprazne) datoteke,
 * pri čemer preskoči mape ter skrite sistemske datoteke (`__MACOSX`, `._*`).
 */
export async function expandZipArchiveBytes(
  zipBytes: Uint8Array
): Promise<Array<{ name: string; bytes: Uint8Array }>> {
  const zip = await inspectZipArchiveLimits(zipBytes);
  const extracted: Array<{ name: string; bytes: Uint8Array }> = [];
  let totalExtractedBytes = 0;

  for (const entry of Object.values(zip.files)) {
    if (entry.dir) continue;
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
    if (bytes.byteLength === 0) continue;

    totalExtractedBytes += bytes.byteLength;
    if (totalExtractedBytes > MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES) {
      throw new ZipLimitError(
        `Skupna razpakirana velikost ZIP arhiva presega dovoljeno mejo (${Math.round(
          MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES / (1024 * 1024)
        )} MB).`
      );
    }

    extracted.push({ name: baseName, bytes });
  }

  return extracted;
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
    const collected: File[] = [];

    const readBatch = () =>
      new Promise<WebkitFileSystemEntry[]>((resolve) => {
        try {
          reader.readEntries(
            (entries) => resolve(entries),
            () => resolve([])
          );
        } catch {
          resolve([]);
        }
      });

    while (true) {
      const batch = await readBatch();
      if (batch.length === 0) break;
      const nested = await Promise.all(
        batch.map((child) => readEntryFilesRecursively(child))
      );
      for (const files of nested) {
        collected.push(...files);
      }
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

  const entries: WebkitFileSystemEntry[] = [];
  for (const item of rawItems) {
    const getter = (
      item as DataTransferItem & {
        webkitGetAsEntry?: () => WebkitFileSystemEntry | null;
      }
    ).webkitGetAsEntry;
    if (typeof getter === "function") {
      try {
        const entry = getter.call(item);
        if (entry) {
          entries.push(entry);
        }
      } catch {
        // Prezri posamezno nepodprto postavko
      }
    }
  }

  if (entries.length > 0) {
    const nested = await Promise.all(
      entries.map((entry) => readEntryFilesRecursively(entry))
    );
    const flattened = nested.flat();
    if (flattened.length > 0) {
      return flattened;
    }
  }

  return fallbackFiles;
}
