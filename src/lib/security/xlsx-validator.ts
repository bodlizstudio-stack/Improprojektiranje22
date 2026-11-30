export const MAX_XLSX_SIZE_BYTES = 15 * 1024 * 1024; // 15 MB

// Čarobni bajti OOXML (.xlsx / ZIP): PK\x03\x04
const XLSX_MAGIC_BYTES = [0x50, 0x4b, 0x03, 0x04] as const;

export interface XlsxValidationResult {
  valid: boolean;
  error?: string;
}

/**
 * Preveri velikost datoteke, končnico .xlsx ter podpis Magic Bytes (PK\x03\x04) neposredno v pomnilniku.
 */
export function validateXlsxBuffer(
  buffer: Buffer,
  fileName: string
): XlsxValidationResult {
  if (!fileName || !fileName.toLowerCase().endsWith(".xlsx")) {
    return {
      valid: false,
      error: "Dovoljene so izključno datoteke s končnico .xlsx.",
    };
  }

  if (!buffer || buffer.byteLength === 0) {
    return {
      valid: false,
      error: "Naložena Excel datoteka je prazna.",
    };
  }

  if (buffer.byteLength > MAX_XLSX_SIZE_BYTES) {
    return {
      valid: false,
      error: "Excel datoteka presega največjo dovoljeno velikost 15 MB.",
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
