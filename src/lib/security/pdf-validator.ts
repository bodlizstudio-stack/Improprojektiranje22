export const MAX_PDF_SIZE_MB = 50;
export const MAX_PDF_SIZE_BYTES = MAX_PDF_SIZE_MB * 1024 * 1024; // 50 MB

// Čarobni bajti PDF datoteke: %PDF-
const PDF_MAGIC_BYTES = [0x25, 0x50, 0x44, 0x46, 0x2d] as const;

export const BLOCKED_EXECUTABLE_EXTENSIONS = [
  ".exe",
  ".bat",
  ".cmd",
  ".com",
  ".msi",
  ".ps1",
  ".vbs",
  ".js",
  ".scr",
  ".dll",
  ".pif",
  ".sh",
] as const;

export const IMAGE_EXTENSIONS = [
  ".jpg",
  ".jpeg",
  ".png",
  ".webp",
] as const;

export const TEXT_EXTRACTABLE_EXTENSIONS = [
  ".docx",
  ".xlsx",
  ".txt",
  ".eml",
  ".dxf",
] as const;

export const CAD_EXTENSIONS = [".dxf", ".dwg"] as const;

/**
 * Preveri, ali je .dxf datoteka binarna (AutoCAD Binary DXF ali vsebuje NUL bajte).
 */
export function isBinaryDxfBuffer(buffer: Buffer): boolean {
  if (!buffer || buffer.byteLength === 0) return false;
  const asciiPrefix = buffer
    .subarray(0, Math.min(buffer.byteLength, 22))
    .toString("ascii");
  if (asciiPrefix.startsWith("AutoCAD Binary DXF")) {
    return true;
  }
  const scanLimit = Math.min(buffer.byteLength, 4096);
  for (let i = 0; i < scanLimit; i++) {
    if (buffer[i] === 0x00) {
      return true;
    }
  }
  return false;
}

function hasPdfMagicHeader(buffer: Buffer): boolean {
  if (!buffer || buffer.byteLength < PDF_MAGIC_BYTES.length) return false;
  const scanLimit = Math.min(buffer.byteLength, 1024);
  return (
    buffer.subarray(0, scanLimit).indexOf(Buffer.from(PDF_MAGIC_BYTES)) !== -1
  );
}

export interface PdfValidationResult {
  valid: boolean;
  error?: string;
}

export interface UploadedDocumentValidationResult {
  valid: boolean;
  error?: string;
  extension: string;
  isEmpty: boolean;
  isPdf: boolean;
  isImage: boolean;
  isTextExtractable: boolean;
  isCad: boolean;
  hasValidPdfHeader: boolean;
  canRunAi: boolean;
}

export function extractSafeFileExtension(fileName: string | null | undefined): string {
  if (!fileName) return "";
  const trimmed = fileName.trim();
  const lastSlash = Math.max(trimmed.lastIndexOf("/"), trimmed.lastIndexOf("\\"));
  const baseName = lastSlash >= 0 ? trimmed.slice(lastSlash + 1) : trimmed;
  const dotIdx = baseName.lastIndexOf(".");
  if (dotIdx <= 0 || dotIdx === baseName.length - 1) return "";
  const rawExt = baseName.slice(dotIdx).toLowerCase();
  return /^\.[a-z0-9]{1,12}$/.test(rawExt) ? rawExt : "";
}

export function isPdfFileName(fileName: string | null | undefined): boolean {
  return extractSafeFileExtension(fileName) === ".pdf";
}

export function isImageFileName(fileName: string | null | undefined): boolean {
  const ext = extractSafeFileExtension(fileName);
  return (IMAGE_EXTENSIONS as readonly string[]).includes(ext);
}

export function isTextExtractableFileName(
  fileName: string | null | undefined
): boolean {
  const ext = extractSafeFileExtension(fileName);
  return (TEXT_EXTRACTABLE_EXTENSIONS as readonly string[]).includes(ext);
}

export function isCadFileName(fileName: string | null | undefined): boolean {
  const ext = extractSafeFileExtension(fileName);
  return (CAD_EXTENSIONS as readonly string[]).includes(ext);
}

export function getMimeTypeForFileName(fileName: string | null | undefined): string {
  const ext = extractSafeFileExtension(fileName);
  switch (ext) {
    case ".pdf":
      return "application/pdf";
    case ".jpg":
    case ".jpeg":
      return "image/jpeg";
    case ".png":
      return "image/png";
    case ".webp":
      return "image/webp";
    case ".eml":
      return "message/rfc822";
    case ".dxf":
      return "application/dxf";
    case ".dwg":
      return "application/acad";
    case ".txt":
      return "text/plain; charset=utf-8";
    case ".csv":
      return "text/csv; charset=utf-8";
    case ".doc":
      return "application/msword";
    case ".docx":
      return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    case ".xls":
      return "application/vnd.ms-excel";
    case ".xlsx":
      return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    default:
      return "application/octet-stream";
  }
}

/**
 * Validira naloženi dokument (PDF, slika, DXF/DWG, Office, besedilo, prazni zapisi za ročni vnos).
 * Zavrne le nevarne izvršljive datoteke in datoteke nad 50 MB.
 */
export function validateUploadedDocumentBuffer(
  buffer: Buffer,
  fileName: string
): UploadedDocumentValidationResult {
  const extension = extractSafeFileExtension(fileName);
  const isPdf = extension === ".pdf";
  const isImage = (IMAGE_EXTENSIONS as readonly string[]).includes(extension);
  const isCad = (CAD_EXTENSIONS as readonly string[]).includes(extension);

  if (!fileName || !fileName.trim()) {
    return {
      valid: false,
      error: "Manjka ime datoteke.",
      extension,
      isEmpty: true,
      isPdf,
      isImage,
      isTextExtractable: false,
      isCad,
      hasValidPdfHeader: false,
      canRunAi: false,
    };
  }

  if ((BLOCKED_EXECUTABLE_EXTENSIONS as readonly string[]).includes(extension)) {
    return {
      valid: false,
      error: `Varnostna zavrnitev: izvršljive datoteke (${extension}) niso dovoljene.`,
      extension,
      isEmpty: !buffer || buffer.byteLength === 0,
      isPdf,
      isImage,
      isTextExtractable: false,
      isCad,
      hasValidPdfHeader: false,
      canRunAi: false,
    };
  }

  if (buffer && buffer.byteLength > MAX_PDF_SIZE_BYTES) {
    return {
      valid: false,
      error: `Datoteka presega največjo dovoljeno velikost ${MAX_PDF_SIZE_MB} MB.`,
      extension,
      isEmpty: false,
      isPdf,
      isImage,
      isTextExtractable: false,
      isCad,
      hasValidPdfHeader: false,
      canRunAi: false,
    };
  }

  const isEmpty = !buffer || buffer.byteLength === 0;
  const hasValidPdfHeader = isPdf && !isEmpty && hasPdfMagicHeader(buffer);
  const isBinaryDxf =
    extension === ".dxf" && !isEmpty && isBinaryDxfBuffer(buffer);
  const isTextExtractable =
    (TEXT_EXTRACTABLE_EXTENSIONS as readonly string[]).includes(extension) &&
    !isBinaryDxf;

  const canRunAi =
    !isEmpty && (hasValidPdfHeader || isImage || isTextExtractable);

  return {
    valid: true,
    extension,
    isEmpty,
    isPdf,
    isImage,
    isTextExtractable,
    isCad,
    hasValidPdfHeader,
    canRunAi,
  };
}

/**
 * Preveri velikost datoteke, končnico .pdf ter podpis Magic Bytes (%PDF-) neposredno v pomnilniku.
 */
export function validatePdfBuffer(
  buffer: Buffer,
  fileName: string
): PdfValidationResult {
  if (!fileName || !fileName.toLowerCase().endsWith(".pdf")) {
    return {
      valid: false,
      error: "Dovoljene so izključno datoteke s končnico .pdf.",
    };
  }

  if (!buffer || buffer.byteLength === 0) {
    return {
      valid: false,
      error: "Naložena PDF datoteka je prazna.",
    };
  }

  if (buffer.byteLength > MAX_PDF_SIZE_BYTES) {
    return {
      valid: false,
      error: `Datoteka presega največjo dovoljeno velikost ${MAX_PDF_SIZE_MB} MB.`,
    };
  }

  if (buffer.byteLength < PDF_MAGIC_BYTES.length) {
    return {
      valid: false,
      error: "Datoteka ni veljaven PDF dokument (manjka PDF podpis).",
    };
  }

  if (!hasPdfMagicHeader(buffer)) {
    return {
      valid: false,
      error:
        "Varnostna zavrnitev: vsebina datoteke ne ustreza veljavni PDF glavi (%PDF-).",
    };
  }

  return { valid: true };
}
