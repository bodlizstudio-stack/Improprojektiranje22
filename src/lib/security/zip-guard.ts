import JSZip from "jszip";

export const MAX_ZIP_ENTRIES = 200;
export const MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES = 50 * 1024 * 1024; // 50 MB
export const MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES = 250 * 1024 * 1024; // 250 MB

export class ZipLimitError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ZipLimitError";
  }
}

export const ZIP_SLIP_ERROR_MESSAGE =
  "ZIP arhiv vsebuje neveljavno pot (Zip Slip, npr. ../) in je bil zavrnjen.";

function decodeZipEntryName(raw: string): string {
  try {
    return decodeURIComponent(raw);
  } catch {
    return raw;
  }
}

/**
 * Zazna Zip Slip / path traversal v imenu vnosa (`../`, `..\`, `%2e%2e`, `%5c`, absolutne poti).
 */
export function isUnsafeZipEntryPath(entryName: string): boolean {
  const variants = [entryName, decodeZipEntryName(entryName)];
  for (const variant of variants) {
    const normalized = variant
      .replace(/%5c/gi, "/")
      .replace(/%2f/gi, "/")
      .replace(/\\/g, "/");
    if (
      normalized.startsWith("/") ||
      normalized.startsWith("//") ||
      /^[a-zA-Z]:/.test(normalized)
    ) {
      return true;
    }
    const parts = normalized.split("/");
    if (
      parts.some((part) => {
        const trimmed = part.trim();
        return trimmed === ".." || trimmed === "." || trimmed === "%2e%2e";
      })
    ) {
      return true;
    }
  }
  return false;
}

export interface ZipInspectOptions {
  maxEntries?: number;
  maxEntryBytes?: number;
  maxTotalBytes?: number;
}

function getReportedUncompressedSize(entry: JSZip.JSZipObject): number {
  const meta = (
    entry as unknown as { _data?: { uncompressedSize?: unknown } }
  )?._data;
  const raw = meta?.uncompressedSize;
  return typeof raw === "number" && Number.isFinite(raw) && raw >= 0 ? raw : 0;
}

/**
 * Pred razpakiranjem preveri število vnosov, posamično in skupno prijavljeno
 * razpakirano velikost ZIP/OOXML arhiva zaradi zaščite pred Zip Bomb napadi.
 */
export async function inspectZipArchiveLimits(
  bytes: Uint8Array | Buffer,
  options?: ZipInspectOptions
): Promise<JSZip> {
  const maxEntries = options?.maxEntries ?? MAX_ZIP_ENTRIES;
  const maxEntryBytes =
    options?.maxEntryBytes ?? MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES;
  const maxTotalBytes =
    options?.maxTotalBytes ?? MAX_ZIP_TOTAL_UNCOMPRESSED_BYTES;

  const zip = await JSZip.loadAsync(bytes);
  const allEntries = Object.values(zip.files);

  if (allEntries.length > maxEntries) {
    throw new ZipLimitError(
      `Arhiv presega največje dovoljeno število vnosov (${maxEntries}).`
    );
  }

  let declaredTotal = 0;
  for (const entry of allEntries) {
    if (isUnsafeZipEntryPath(entry.name)) {
      throw new ZipLimitError(ZIP_SLIP_ERROR_MESSAGE);
    }
    if (entry.dir) continue;
    const declaredSize = getReportedUncompressedSize(entry);
    if (declaredSize > maxEntryBytes) {
      throw new ZipLimitError(
        `Posamezna datoteka v arhivu presega največjo dovoljeno velikost (${Math.round(
          maxEntryBytes / (1024 * 1024)
        )} MB).`
      );
    }
    declaredTotal += declaredSize;
    if (declaredTotal > maxTotalBytes) {
      throw new ZipLimitError(
        `Skupna razpakirana velikost arhiva presega dovoljeno mejo (${Math.round(
          maxTotalBytes / (1024 * 1024)
        )} MB).`
      );
    }
  }

  return zip;
}

/**
 * Varno prebere bajte posameznega vnosa iz ZIP arhiva s sprotno kontrolo dejanske
 * razpakirane velikosti (ščiti tudi pred ponarejenimi ZIP glavami).
 */
export async function readZipEntryBytesSafe(
  entry: JSZip.JSZipObject,
  maxEntryBytes = MAX_ZIP_ENTRY_UNCOMPRESSED_BYTES
): Promise<Uint8Array> {
  const declaredSize = getReportedUncompressedSize(entry);
  if (declaredSize > maxEntryBytes) {
    throw new ZipLimitError(
      `Posamezna datoteka v arhivu presega največjo dovoljeno velikost (${Math.round(
        maxEntryBytes / (1024 * 1024)
      )} MB).`
    );
  }

  if (
    typeof window === "undefined" &&
    typeof entry.nodeStream === "function"
  ) {
    return new Promise<Uint8Array>((resolve, reject) => {
      const stream = entry.nodeStream("nodebuffer");
      const chunks: Buffer[] = [];
      let total = 0;
      let settled = false;

      const fail = (err: Error) => {
        if (settled) return;
        settled = true;
        if ("destroy" in stream && typeof stream.destroy === "function") {
          stream.destroy();
        }
        reject(err);
      };

      stream.on("data", (chunk: Buffer | Uint8Array) => {
        if (settled) return;
        const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        total += buf.byteLength;
        if (total > maxEntryBytes) {
          fail(
            new ZipLimitError(
              `Razpakirana datoteka v arhivu presega dovoljeno mejo (${Math.round(
                maxEntryBytes / (1024 * 1024)
              )} MB).`
            )
          );
          return;
        }
        chunks.push(buf);
      });

      stream.on("end", () => {
        if (settled) return;
        settled = true;
        resolve(new Uint8Array(Buffer.concat(chunks)));
      });

      stream.on("error", (err: Error) => {
        fail(err);
      });
    });
  }

  const bytes = await entry.async("uint8array");
  if (bytes.byteLength > maxEntryBytes) {
    throw new ZipLimitError(
      `Razpakirana datoteka v arhivu presega dovoljeno mejo (${Math.round(
        maxEntryBytes / (1024 * 1024)
      )} MB).`
    );
  }
  return bytes;
}
