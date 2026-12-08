export const MAX_PDF_SIZE_MB = 50;
export const MAX_PDF_SIZE_BYTES = MAX_PDF_SIZE_MB * 1024 * 1024; // 50 MB

// Čarobni bajti PDF datoteke: %PDF-
const PDF_MAGIC_BYTES = [0x25, 0x50, 0x44, 0x46, 0x2d] as const;

export const ALLOWED_UPLOAD_EXTENSIONS = [
  ".pdf",
  ".jpg",
  ".jpeg",
  ".png",
  ".webp",
  ".docx",
  ".xlsx",
  ".txt",
  ".csv",
  ".eml",
  ".dxf",
  ".dwg",
] as const;

export function isAllowedUploadExtension(ext: string): boolean {
  return (ALLOWED_UPLOAD_EXTENSIONS as readonly string[]).includes(
    ext.toLowerCase()
  );
}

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
  ".csv",
  ".eml",
  ".dxf",
] as const;

export const CAD_EXTENSIONS = [".dxf", ".dwg"] as const;

const BINARY_DXF_PREFIX = "AutoCAD Binary DXF";

/**
 * Preveri, ali je .dxf datoteka binarna (AutoCAD Binary DXF ali vsebuje NUL bajte).
 */
export function isBinaryDxfBuffer(buffer: Uint8Array): boolean {
  if (!buffer || buffer.byteLength === 0) return false;
  if (buffer.byteLength >= BINARY_DXF_PREFIX.length) {
    let matchesPrefix = true;
    for (let i = 0; i < BINARY_DXF_PREFIX.length; i++) {
      if (buffer[i] !== BINARY_DXF_PREFIX.charCodeAt(i)) {
        matchesPrefix = false;
        break;
      }
    }
    if (matchesPrefix) return true;
  }
  const scanLimit = Math.min(buffer.byteLength, 4096);
  for (let i = 0; i < scanLimit; i++) {
    if (buffer[i] === 0x00) {
      return true;
    }
  }
  return false;
}

function hasPdfMagicHeader(buffer: Uint8Array): boolean {
  if (!buffer || buffer.byteLength < PDF_MAGIC_BYTES.length) return false;
  const scanLimit = Math.min(buffer.byteLength, 1024);
  const maxStart = scanLimit - PDF_MAGIC_BYTES.length;
  for (let i = 0; i <= maxStart; i++) {
    let matched = true;
    for (let j = 0; j < PDF_MAGIC_BYTES.length; j++) {
      if (buffer[i + j] !== PDF_MAGIC_BYTES[j]) {
        matched = false;
        break;
      }
    }
    if (matched) return true;
  }
  return false;
}

function hasJpegMagicHeader(buffer: Uint8Array): boolean {
  return (
    buffer.byteLength >= 3 &&
    buffer[0] === 0xff &&
    buffer[1] === 0xd8 &&
    buffer[2] === 0xff
  );
}

function hasPngMagicHeader(buffer: Uint8Array): boolean {
  return (
    buffer.byteLength >= 4 &&
    buffer[0] === 0x89 &&
    buffer[1] === 0x50 &&
    buffer[2] === 0x4e &&
    buffer[3] === 0x47
  );
}

function hasWebpMagicHeader(buffer: Uint8Array): boolean {
  return (
    buffer.byteLength >= 12 &&
    buffer[0] === 0x52 &&
    buffer[1] === 0x49 &&
    buffer[2] === 0x46 &&
    buffer[3] === 0x46 &&
    buffer[8] === 0x57 &&
    buffer[9] === 0x45 &&
    buffer[10] === 0x42 &&
    buffer[11] === 0x50
  );
}

function hasZipMagicHeader(buffer: Uint8Array): boolean {
  return (
    buffer.byteLength >= 4 &&
    buffer[0] === 0x50 &&
    buffer[1] === 0x4b &&
    buffer[2] === 0x03 &&
    buffer[3] === 0x04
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
  buffer: Uint8Array,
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

  if (!isAllowedUploadExtension(extension)) {
    return {
      valid: false,
      error: `Varnostna zavrnitev: vrsta datoteke (${
        extension || "brez končnice"
      }) ni na seznamu dovoljenih formatov.`,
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

  if (!isEmpty) {
    let magicError: string | null = null;
    if (isPdf && !hasValidPdfHeader) {
      magicError =
        "Datoteka ni veljaven PDF (manjka veljavna PDF glava %PDF-).";
    } else if ((extension === ".jpg" || extension === ".jpeg") && !hasJpegMagicHeader(buffer)) {
      magicError =
        "Varnostna zavrnitev: vsebina datoteke ne ustreza veljavnemu JPEG podpisu.";
    } else if (extension === ".png" && !hasPngMagicHeader(buffer)) {
      magicError =
        "Varnostna zavrnitev: vsebina datoteke ne ustreza veljavnemu PNG podpisu.";
    } else if (extension === ".webp" && !hasWebpMagicHeader(buffer)) {
      magicError =
        "Varnostna zavrnitev: vsebina datoteke ne ustreza veljavnemu WEBP podpisu.";
    } else if (
      (extension === ".docx" || extension === ".xlsx") &&
      !hasZipMagicHeader(buffer)
    ) {
      magicError = `Varnostna zavrnitev: vsebina datoteke ne ustreza veljavni OOXML obliki (${extension}).`;
    }

    if (magicError) {
      return {
        valid: false,
        error: magicError,
        extension,
        isEmpty: false,
        isPdf,
        isImage,
        isTextExtractable: false,
        isCad,
        hasValidPdfHeader,
        canRunAi: false,
      };
    }
  }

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
  buffer: Uint8Array,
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
