export const MAX_XLSX_SIZE_MB = 50;
export const MAX_XLSX_SIZE_BYTES = MAX_XLSX_SIZE_MB * 1024 * 1024; // 50 MB

/**
 * Velikodušnejše omejitve za OOXML (.xlsx) arhive do 50 MB, kjer lahko razpakiran
 * `sheet1.xml` ali `sharedStrings.xml` zlahka preseže 50 MB ali vsebuje več sto internih delov
 * (grafi, risbe, slogi, vrtilne tabele), medtem ko privzeta meja v `zip-guard.ts` ostaja stroga.
 */
export const OOXML_ZIP_GUARD_OPTIONS = {
  maxEntries: 5000,
  maxEntryBytes: 350 * 1024 * 1024, // 350 MB
  maxTotalBytes: 600 * 1024 * 1024, // 600 MB
} as const;

export const LEGACY_XLS_ERROR_MESSAGE =
  "Datoteka je v starem formatu .xls – v Excelu jo najprej shranite kot .xlsx.";

export const PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE =
  "Excel datoteka je zaklenjena z geslom. V Excelu odstranite geslo in jo shranite kot odklenjeno .xlsx datoteko.";

// Čarobni bajti OOXML (.xlsx / ZIP): PK\x03\x04
const XLSX_MAGIC_BYTES = [0x50, 0x4b, 0x03, 0x04] as const;
// Čarobni bajti OLE2 Compound File Binary (stari .xls ali z geslom šifrirani .xlsx)
const OLE2_MAGIC_BYTES = [0xd0, 0xcf, 0x11, 0xe0] as const;

export interface XlsxValidationResult {
  valid: boolean;
  error?: string;
}

function bytesContainMarker(
  bytes: Uint8Array,
  marker: string,
  scanLimit = 128 * 1024
): boolean {
  const limit = Math.min(bytes.byteLength, scanLimit);
  const asciiLen = marker.length;

  // ASCII preverjanje
  for (let i = 0; i <= limit - asciiLen; i += 1) {
    let matched = true;
    for (let j = 0; j < asciiLen; j += 1) {
      if (bytes[i + j] !== marker.charCodeAt(j)) {
        matched = false;
        break;
      }
    }
    if (matched) return true;
  }

  // UTF-16LE preverjanje (OLE2 imena tokov so zapisana v UTF-16LE)
  const utf16Len = marker.length * 2;
  for (let i = 0; i <= limit - utf16Len; i += 1) {
    let matched = true;
    for (let j = 0; j < marker.length; j += 1) {
      if (bytes[i + j * 2] !== marker.charCodeAt(j) || bytes[i + j * 2 + 1] !== 0) {
        matched = false;
        break;
      }
    }
    if (matched) return true;
  }

  return false;
}

export function isOle2CompoundFile(bytes: Uint8Array): boolean {
  if (bytes.byteLength < OLE2_MAGIC_BYTES.length) return false;
  return OLE2_MAGIC_BYTES.every((byte, index) => bytes[index] === byte);
}

export function isEncryptedOle2Xlsx(bytes: Uint8Array): boolean {
  if (!isOle2CompoundFile(bytes)) return false;
  return (
    bytesContainMarker(bytes, "EncryptedPackage") ||
    bytesContainMarker(bytes, "EncryptionInfo")
  );
}

/**
 * Preveri velikost datoteke, končnico .xlsx, stari format .xls / geslo (OLE2)
 * ter podpis Magic Bytes (PK\x03\x04) neposredno v pomnilniku.
 */
export function validateXlsxBuffer(
  buffer: Uint8Array | Buffer,
  fileName: string
): XlsxValidationResult {
  if (!buffer || buffer.byteLength === 0) {
    return {
      valid: false,
      error: "Naložena Excel datoteka je prazna.",
    };
  }

  if (buffer.byteLength > MAX_XLSX_SIZE_BYTES) {
    return {
      valid: false,
      error: `Excel datoteka presega največjo dovoljeno velikost ${MAX_XLSX_SIZE_MB} MB.`,
    };
  }

  if (isOle2CompoundFile(buffer)) {
    if (isEncryptedOle2Xlsx(buffer)) {
      return {
        valid: false,
        error: PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE,
      };
    }
    return {
      valid: false,
      error: LEGACY_XLS_ERROR_MESSAGE,
    };
  }

  const lowerName = (fileName || "").toLowerCase();
  if (lowerName.endsWith(".xls")) {
    return {
      valid: false,
      error: LEGACY_XLS_ERROR_MESSAGE,
    };
  }

  if (!lowerName.endsWith(".xlsx")) {
    return {
      valid: false,
      error: "Dovoljene so izključno datoteke s končnico .xlsx.",
    };
  }

  if (buffer.byteLength < XLSX_MAGIC_BYTES.length) {
    return {
      valid: false,
      error: "Datoteka ni veljaven Excel (.xlsx) dokument.",
    };
  }

  const hasMagicHeader = XLSX_MAGIC_BYTES.every(
    (byte, index) => buffer[index] === byte
  );

  if (!hasMagicHeader) {
    return {
      valid: false,
      error:
        "Varnostna zavrnitev: vsebina datoteke ne ustreza veljavni obliki .xlsx.",
    };
  }

  return { valid: true };
}
