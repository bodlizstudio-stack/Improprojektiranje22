import { isSparseExtractedText } from "@/lib/ai/vision";
import {
  extractSafeFileExtension,
  isBinaryDxfBuffer,
  isImageFileName,
  isPdfFileName,
} from "@/lib/security/pdf-validator";
import {
  inspectZipArchiveLimits,
  readZipEntryBytesSafe,
  ZipLimitError,
} from "@/lib/security/zip-guard";

export const VERCEL_SAFE_UPLOAD_BYTES = Math.floor(3.5 * 1024 * 1024); // 3,5 MB
export const MAX_CLIENT_EXTRACTED_TEXT_CHARS = 38_000;
export const MAX_CLIENT_PDF_TEXT_PAGES = 15;
export const MAX_CLIENT_VISION_DIMENSION_PX = 1600;
export const CLIENT_VISION_JPEG_QUALITY = 0.8;
export const MAX_CLIENT_VISION_TOTAL_BYTES = Math.floor(3.2 * 1024 * 1024); // strogo pod 3,5 MB
const MAX_CLIENT_TEXT_SCAN_BYTES = 256 * 1024;
const MAX_CLIENT_PREVIEW_CHARS = 2_500;

export interface ClientVisionImage {
  mimeType: "image/jpeg";
  bytes: Uint8Array;
  fileName: string;
}

export interface ClientOfficeExtractResult {
  text: string;
  preview: string;
  warning?: string;
  manualOnly?: boolean;
}

export type ClientLightweightExtractPayload =
  | {
      mode: "client-text";
      clientExtractedText: string;
      preview: string;
      warning?: string;
    }
  | {
      mode: "client-vision";
      clientExtractedText?: string;
      preview?: string;
      visionImages: ClientVisionImage[];
      warning?: string;
    }
  | {
      mode: "client-manual";
      manualWarning: string;
    };

function normalizeWhitespace(raw: string): string {
  return raw
    .replace(/\uFEFF/g, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function finalizeTextResult(
  raw: string,
  maxChars: number,
  emptyWarning?: string
): ClientOfficeExtractResult {
  const normalized = normalizeWhitespace(raw);
  if (!normalized) {
    return {
      text: "",
      preview: "",
      warning:
        emptyWarning ??
        "Iz datoteke ni bilo mogoče izvleči berljivega besedila.",
    };
  }
  const text =
    normalized.length > maxChars ? normalized.slice(0, maxChars) : normalized;
  const preview =
    normalized.length > MAX_CLIENT_PREVIEW_CHARS
      ? `${normalized.slice(0, MAX_CLIENT_PREVIEW_CHARS).trimEnd()}…`
      : normalized;
  return { text, preview };
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_m, dec: string) => {
      const code = Number(dec);
      return Number.isFinite(code) && code > 0 ? String.fromCodePoint(code) : "";
    })
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex: string) => {
      const code = Number.parseInt(hex, 16);
      return Number.isFinite(code) && code > 0 ? String.fromCodePoint(code) : "";
    });
}

function stripWordXmlToText(xml: string): string {
  const withBreaks = xml
    .replace(/<w:tab[^>]*\/>/gi, "\t")
    .replace(/<w:br[^>]*\/>/gi, "\n")
    .replace(/<\/w:tc>/gi, " | ")
    .replace(/<\/w:p>/gi, "\n")
    .replace(/<\/w:tr>/gi, "\n");
  return decodeXmlEntities(withBreaks.replace(/<[^>]+>/g, ""));
}

const CP1250_FALLBACK_MAP: Record<number, string> = {
  0x8a: "Š",
  0x8e: "Ž",
  0x9a: "š",
  0x9e: "ž",
  0xc6: "Ć",
  0xc8: "Č",
  0xd0: "Đ",
  0xe6: "ć",
  0xe8: "č",
  0xf0: "đ",
};

function decodeBytesWithSlovenianFallback(bytes: Uint8Array): string {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch {
    try {
      return new TextDecoder("windows-1250").decode(bytes);
    } catch {
      let out = "";
      for (let i = 0; i < bytes.byteLength; i++) {
        const byte = bytes[i]!;
        if (byte < 0x80) {
          out += String.fromCharCode(byte);
        } else if (byte in CP1250_FALLBACK_MAP) {
          out += CP1250_FALLBACK_MAP[byte]!;
        } else {
          out += String.fromCharCode(byte);
        }
      }
      return out;
    }
  }
}

function decodeBase64ToBytes(compact: string): Uint8Array | null {
  const cleaned = compact.replace(/\s+/g, "");
  if (!cleaned || !/^[A-Za-z0-9+/=]+$/.test(cleaned)) return null;
  try {
    if (typeof Buffer !== "undefined") {
      return new Uint8Array(Buffer.from(cleaned, "base64"));
    }
    const binary = atob(cleaned);
    const out = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      out[i] = binary.charCodeAt(i);
    }
    return out;
  } catch {
    return null;
  }
}

function decodeRfc2047Header(raw: string): string {
  return raw.replace(
    /=\?([^?]+)\?([BQ])\?([^?]*)\?=/gi,
    (_m, charset: string, encoding: string, payload: string) => {
      try {
        const enc = encoding.toUpperCase();
        const isUtf8 = charset.toLowerCase().includes("utf-8");
        if (enc === "B") {
          const decoded = decodeBase64ToBytes(payload);
          if (!decoded) return _m;
          return new TextDecoder(isUtf8 ? "utf-8" : "latin1").decode(decoded);
        }
        const cleaned = payload.replace(/_/g, " ");
        const bytes: number[] = [];
        for (let i = 0; i < cleaned.length; i++) {
          if (
            cleaned[i] === "=" &&
            /^[0-9a-fA-F]{2}$/.test(cleaned.slice(i + 1, i + 3))
          ) {
            bytes.push(Number.parseInt(cleaned.slice(i + 1, i + 3), 16));
            i += 2;
          } else {
            bytes.push(cleaned.charCodeAt(i));
          }
        }
        return new TextDecoder(isUtf8 ? "utf-8" : "latin1").decode(
          new Uint8Array(bytes)
        );
      } catch {
        return _m;
      }
    }
  );
}

function decodeQuotedPrintableUtf8(input: string): string {
  const unfolded = input.replace(/=\r?\n/g, "");
  const bytes: number[] = [];
  const encoder = new TextEncoder();
  for (let i = 0; i < unfolded.length; i++) {
    if (
      unfolded[i] === "=" &&
      /^[0-9a-fA-F]{2}$/.test(unfolded.slice(i + 1, i + 3))
    ) {
      bytes.push(Number.parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      const code = unfolded.charCodeAt(i);
      if (code < 0x80) {
        bytes.push(code);
      } else {
        for (const b of encoder.encode(unfolded[i]!)) bytes.push(b);
      }
    }
  }
  return new TextDecoder("utf-8").decode(new Uint8Array(bytes));
}

function stripHtmlTagsToText(html: string): string {
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(?:p|div|li|tr|h[1-6])>/gi, "\n")
    .replace(/<[^>]+>/g, " ");
}

function extractEmlPartText(
  partHeadersRaw: string,
  partBodyRaw: string
): { kind: "plain" | "html" | "skip"; text: string } {
  const unfolded = partHeadersRaw.replace(/\n[ \t]+/g, " ");
  let contentType = "";
  let transferEncoding = "";
  let disposition = "";

  for (const line of unfolded.split("\n")) {
    const trimmed = line.trim();
    const ctMatch = /^content-type:\s*(.+)$/i.exec(trimmed);
    if (ctMatch?.[1]) contentType = ctMatch[1].toLowerCase();
    const cteMatch = /^content-transfer-encoding:\s*(.+)$/i.exec(trimmed);
    if (cteMatch?.[1]) transferEncoding = cteMatch[1].toLowerCase();
    const cdMatch = /^content-disposition:\s*(.+)$/i.exec(trimmed);
    if (cdMatch?.[1]) disposition = cdMatch[1].toLowerCase();
  }

  if (disposition.includes("attachment")) {
    return { kind: "skip", text: "" };
  }
  if (
    contentType &&
    !contentType.includes("text/plain") &&
    !contentType.includes("text/html")
  ) {
    return { kind: "skip", text: "" };
  }

  const isHtml = contentType.includes("text/html");
  let decoded = partBodyRaw;
  if (transferEncoding.includes("base64")) {
    const raw = decodeBase64ToBytes(partBodyRaw);
    decoded = raw ? decodeBytesWithSlovenianFallback(raw) : "";
  } else if (transferEncoding.includes("quoted-printable")) {
    decoded = decodeQuotedPrintableUtf8(partBodyRaw);
  } else {
    decoded = partBodyRaw
      .split("\n")
      .filter((line) => {
        const t = line.trim();
        return !(
          t.length >= 60 &&
          /^[A-Za-z0-9+/=]+$/.test(t) &&
          !t.includes(" ")
        );
      })
      .join("\n");
  }

  const text = decodeXmlEntities(
    isHtml ? stripHtmlTagsToText(decoded) : decoded
  ).trim();
  if (!text) return { kind: "skip", text: "" };
  return { kind: isHtml ? "html" : "plain", text };
}

function collectEmlBodyParts(
  headersRaw: string,
  bodyRaw: string,
  depth = 0
): string[] {
  if (depth > 4) return [];
  const unfolded = headersRaw.replace(/\n[ \t]+/g, " ");
  const boundaryMatch = /boundary\s*=\s*(?:"([^"]+)"|([^\s;]+))/i.exec(
    unfolded
  );
  const boundary = boundaryMatch?.[1] || boundaryMatch?.[2] || "";

  if (!boundary) {
    const part = extractEmlPartText(headersRaw, bodyRaw);
    return part.kind === "skip" ? [] : [part.text];
  }

  const marker = `--${boundary}`;
  const chunks = bodyRaw.split(marker);
  const plainParts: string[] = [];
  const htmlParts: string[] = [];

  for (let i = 1; i < chunks.length; i++) {
    let chunk = chunks[i]!;
    if (chunk.startsWith("--")) break;
    chunk = chunk.replace(/^\n/, "");
    const sepIdx = chunk.indexOf("\n\n");
    if (sepIdx < 0) continue;

    const subHeaders = chunk.slice(0, sepIdx);
    const subBody = chunk.slice(sepIdx + 2);
    const subUnfolded = subHeaders.replace(/\n[ \t]+/g, " ");

    if (/^content-type:\s*multipart\//im.test(subUnfolded)) {
      plainParts.push(...collectEmlBodyParts(subHeaders, subBody, depth + 1));
      continue;
    }

    const parsed = extractEmlPartText(subHeaders, subBody);
    if (parsed.kind === "plain") {
      plainParts.push(parsed.text);
    } else if (parsed.kind === "html") {
      htmlParts.push(parsed.text);
    }
  }

  return plainParts.length > 0 ? plainParts : htmlParts;
}

function parseSharedStringsXml(xml: string): string[] {
  const strings: string[] = [];
  const siRegex = /<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/gi;
  let siMatch: RegExpExecArray | null;
  while ((siMatch = siRegex.exec(xml)) !== null) {
    const siBody = siMatch[1] ?? "";
    const parts: string[] = [];
    const tRegex = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/gi;
    let tMatch: RegExpExecArray | null;
    while ((tMatch = tRegex.exec(siBody)) !== null) {
      parts.push(decodeXmlEntities(tMatch[1] ?? ""));
    }
    strings.push(parts.join("").trim());
  }
  return strings;
}

function parseWorksheetXml(
  xml: string,
  sharedStrings: string[],
  maxRows = 300,
  maxCols = 25
): string[] {
  const lines: string[] = [];
  const rowRegex = /<row(?:\s[^>]*)?>([\s\S]*?)<\/row>/gi;
  let rowMatch: RegExpExecArray | null;
  let rowCount = 0;

  while ((rowMatch = rowRegex.exec(xml)) !== null && rowCount < maxRows) {
    rowCount += 1;
    const rowBody = rowMatch[1] ?? "";
    const cells: string[] = [];
    const cellRegex = /<c\b([^>]*)>([\s\S]*?)<\/c>/gi;
    let cellMatch: RegExpExecArray | null;
    let colCount = 0;

    while ((cellMatch = cellRegex.exec(rowBody)) !== null && colCount < maxCols) {
      colCount += 1;
      const attrs = cellMatch[1] ?? "";
      const body = cellMatch[2] ?? "";
      const typeMatch = /\bt="([^"]+)"/i.exec(attrs);
      const cellType = typeMatch?.[1] ?? "";

      let text = "";
      if (cellType === "inlineStr") {
        const parts: string[] = [];
        const tRegex = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/gi;
        let tMatch: RegExpExecArray | null;
        while ((tMatch = tRegex.exec(body)) !== null) {
          parts.push(decodeXmlEntities(tMatch[1] ?? ""));
        }
        text = parts.join("").trim();
      } else {
        const vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/i.exec(body);
        const rawVal = vMatch ? decodeXmlEntities(vMatch[1] ?? "").trim() : "";
        if (cellType === "s" && rawVal) {
          const idx = Number.parseInt(rawVal, 10);
          text =
            Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length
              ? sharedStrings[idx] ?? ""
              : rawVal;
        } else {
          text = rawVal;
        }
      }
      if (text) {
        cells.push(text);
      }
    }

    if (cells.length > 0) {
      lines.push(cells.join(" | "));
    }
  }
  return lines;
}

function cleanDxfFormatting(raw: string): string {
  return raw
    .replace(/\\U\+([0-9a-fA-F]{4})/g, (_m, hex: string) => {
      const code = Number.parseInt(hex, 16);
      return Number.isFinite(code) && code > 0 ? String.fromCodePoint(code) : "";
    })
    .replace(/%%c/gi, "Ø")
    .replace(/%%d/gi, "°")
    .replace(/%%p/gi, "±")
    .replace(/%%[uo]/gi, "")
    .replace(/%%%/g, "%")
    .replace(/\\P/g, "\n")
    .replace(/\\p[^;]*;/g, "\n")
    .replace(/\\~/g, " ")
    .replace(/\\S([^;^#\/]+)[#^\/]([^;]*);/g, "$1/$2")
    .replace(/\\[fF][^;]*;/g, "")
    .replace(/\\[ACHQTWachqtw][^;]*;/g, "")
    .replace(/\\[LlOoKk]/g, "")
    .replace(/[{}]/g, "")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n[ \t]+/g, "\n")
    .replace(/[ \t]{2,}/g, " ")
    .trim();
}

function isPureNumericOrCoord(text: string): boolean {
  const trimmed = text.trim();
  if (!trimmed) return true;
  if (/^[^\p{L}\p{N}]+$/u.test(trimmed)) return true;
  if (
    /^[+\-]?\d+(?:[.,]\d+)?(?:\s*(?:m|cm|mm|%|°|m2|m²|ha))?$/i.test(trimmed)
  ) {
    return true;
  }
  if (
    /^[+\-]?\d+(?:[.,]\d+)?(?:[\s,;]+[+\-]?\d+(?:[.,]\d+)?){1,2}$/.test(
      trimmed
    )
  ) {
    return true;
  }
  return false;
}

const DXF_TEXT_ENTITIES = new Set(["TEXT", "MTEXT", "ATTRIB", "ATTDEF"]);
const DXF_HEADER_VARS = new Set([
  "$PROJECTNAME",
  "$TITLE",
  "$SUBJECT",
  "$AUTHOR",
  "$COMMENTS",
  "$LASTSAVEDBY",
]);

/**
 * Izlušči besedilo iz .docx, .xlsx, .txt, .csv, .eml, .dxf (ali označi .dwg / binarni .dxf za ročni vnos)
 * neposredno v brskalniku (varno tudi v Node.js testih), do `maxChars` znakov.
 */
export async function extractClientOfficeOrCadText(
  bytes: Uint8Array,
  fileName: string,
  maxChars = MAX_CLIENT_EXTRACTED_TEXT_CHARS
): Promise<ClientOfficeExtractResult> {
  const ext = extractSafeFileExtension(fileName);

  if (ext === ".dwg") {
    return {
      text: "",
      preview: "",
      manualOnly: true,
      warning:
        "Tehnična datoteka (DWG) – AI branje ni mogoče, vnesite naslovnika in kratek opis.",
    };
  }

  if (ext === ".dxf") {
    if (isBinaryDxfBuffer(bytes)) {
      return {
        text: "",
        preview: "",
        manualOnly: true,
        warning:
          "Binarni DXF načrt – AI branje ni mogoče, vnesite naslovnika in kratek opis.",
      };
    }

    const slice =
      bytes.byteLength > 2 * 1024 * 1024
        ? bytes.subarray(0, 2 * 1024 * 1024)
        : bytes;
    const decoded = decodeBytesWithSlovenianFallback(slice)
      .replace(/\uFEFF/g, "")
      .replace(/\r\n/g, "\n")
      .replace(/\r/g, "\n");
    const lines = decoded.split("\n");
    const layers: string[] = [];
    const layerSeen = new Set<string>();
    const texts: string[] = [];
    const textSeen = new Set<string>();
    const headerEntries: string[] = [];
    const headerSeen = new Set<string>();

    const addLayer = (rawLayer: string) => {
      const cleaned = cleanDxfFormatting(rawLayer);
      if (!cleaned) return;
      const key = cleaned.toUpperCase();
      if (key === "0" || key === "DEFPOINTS" || layerSeen.has(key)) return;
      layerSeen.add(key);
      layers.push(cleaned);
    };

    const addTextEntry = (rawValue: string) => {
      const cleaned = cleanDxfFormatting(rawValue);
      if (!cleaned) return;
      for (const part of cleaned.split("\n")) {
        const piece = part.replace(/\s+/g, " ").trim();
        if (!piece || isPureNumericOrCoord(piece)) continue;
        const key = piece.toUpperCase();
        if (textSeen.has(key)) continue;
        textSeen.add(key);
        texts.push(piece);
      }
    };

    let currentSection = "";
    let expectSectionName = false;
    let currentEntity = "";
    let activeHeaderVar = "";
    let pendingParts: string[] = [];
    const flushPending = () => {
      if (pendingParts.length === 0) return;
      addTextEntry(pendingParts.join(""));
      pendingParts = [];
    };

    for (let i = 0; i + 1 < lines.length; i += 2) {
      const code = lines[i]!.trim();
      const rawVal = lines[i + 1]!;
      const value = rawVal.trim();

      if (code === "999") {
        const comment = cleanDxfFormatting(value);
        if (comment && !isPureNumericOrCoord(comment)) {
          const key = comment.toUpperCase();
          if (!headerSeen.has(key)) {
            headerSeen.add(key);
            headerEntries.push(`Komentar: ${comment}`);
          }
        }
        continue;
      }
      if (code === "0") {
        flushPending();
        activeHeaderVar = "";
        if (value === "SECTION") {
          expectSectionName = true;
          currentEntity = "";
        } else if (value === "ENDSEC") {
          currentSection = "";
          currentEntity = "";
          expectSectionName = false;
        } else {
          expectSectionName = false;
          currentEntity = value;
        }
        continue;
      }
      if (expectSectionName && code === "2") {
        currentSection = value.toUpperCase();
        expectSectionName = false;
        continue;
      }
      if (currentSection === "HEADER") {
        if (code === "9") {
          const upperVar = value.toUpperCase();
          activeHeaderVar = DXF_HEADER_VARS.has(upperVar) ? upperVar : "";
        } else if (activeHeaderVar && (code === "1" || code === "300")) {
          const cleanedVal = cleanDxfFormatting(value);
          if (cleanedVal && !isPureNumericOrCoord(cleanedVal)) {
            const entry = `${activeHeaderVar.slice(1)}: ${cleanedVal}`;
            const key = entry.toUpperCase();
            if (!headerSeen.has(key)) {
              headerSeen.add(key);
              headerEntries.push(entry);
            }
          }
          activeHeaderVar = "";
        }
        continue;
      }
      if (currentSection === "TABLES" && currentEntity === "LAYER" && code === "2") {
        addLayer(value);
        continue;
      }
      if (code === "8" && value) {
        addLayer(value);
      }
      if (DXF_TEXT_ENTITIES.has(currentEntity) && (code === "3" || code === "1")) {
        pendingParts.push(rawVal);
      }
    }
    flushPending();

    if (headerEntries.length === 0 && layers.length === 0 && texts.length === 0) {
      return {
        text: "",
        preview: "",
        manualOnly: true,
        warning:
          "DXF načrt ne vsebuje zaznanih slojev ali berljivih besedil – vnesite podatke ročno.",
      };
    }

    const sections: string[] = ["Format: ASCII DXF (CAD načrt)"];
    if (headerEntries.length > 0) {
      sections.push(
        `Metapodatki glave (HEADER):\n${headerEntries.slice(0, 15).join("\n")}`
      );
    }
    if (layers.length > 0) {
      sections.push(
        `Sloji (${layers.length}): ${layers.slice(0, 80).join(", ")}`
      );
    }
    if (texts.length > 0) {
      sections.push(
        `Besedila v načrtu (${texts.length}):\n${texts
          .slice(0, 200)
          .map((t) => `- ${t}`)
          .join("\n")}`
      );
    }
    return finalizeTextResult(sections.join("\n\n"), maxChars);
  }

  if (ext === ".txt" || ext === ".csv") {
    const slice =
      bytes.byteLength > MAX_CLIENT_TEXT_SCAN_BYTES
        ? bytes.subarray(0, MAX_CLIENT_TEXT_SCAN_BYTES)
        : bytes;
    const decoded = decodeBytesWithSlovenianFallback(slice);
    return finalizeTextResult(
      decoded,
      maxChars,
      "Besedilna datoteka ne vsebuje berljivega besedila."
    );
  }

  if (ext === ".eml") {
    const slice =
      bytes.byteLength > 2 * 1024 * 1024
        ? bytes.subarray(0, 2 * 1024 * 1024)
        : bytes;
    const raw = decodeBytesWithSlovenianFallback(slice)
      .replace(/\uFEFF/g, "")
      .replace(/\r\n/g, "\n")
      .replace(/\r/g, "\n");
    const sepIdx = raw.indexOf("\n\n");
    const headerBlock = sepIdx >= 0 ? raw.slice(0, sepIdx) : raw;
    const bodyBlock = sepIdx >= 0 ? raw.slice(sepIdx + 2) : "";
    const unfoldedHeaders = headerBlock.replace(/\n[ \t]+/g, " ");
    const interestingHeaders: string[] = [];
    for (const line of unfoldedHeaders.split("\n")) {
      const m = /^(Subject|From|To|Date):\s*(.+)$/i.exec(line.trim());
      if (m?.[1] && m[2]) {
        interestingHeaders.push(`${m[1]}: ${decodeRfc2047Header(m[2].trim())}`);
      }
    }
    const bodyParts = collectEmlBodyParts(headerBlock, bodyBlock);
    return finalizeTextResult(
      [...interestingHeaders, "", bodyParts.join("\n\n")].join("\n"),
      maxChars,
      "E-poštno sporočilo (.eml) ne vsebuje berljivega besedila."
    );
  }

  if (ext === ".docx") {
    try {
      const zip = await inspectZipArchiveLimits(bytes);
      const sections: string[] = [];
      for (const partName of [
        "word/header1.xml",
        "word/document.xml",
        "word/footer1.xml",
      ]) {
        const entry = zip.file(partName);
        if (!entry) continue;
        const partBytes = await readZipEntryBytesSafe(entry);
        const xml = decodeBytesWithSlovenianFallback(partBytes);
        const text = stripWordXmlToText(xml).trim();
        if (text) sections.push(text);
      }
      return finalizeTextResult(
        sections.join("\n\n"),
        maxChars,
        "Word dokument (.docx) ne vsebuje berljivega besedila (npr. vsebuje le slike)."
      );
    } catch (err) {
      return {
        text: "",
        preview: "",
        manualOnly: true,
        warning:
          err instanceof ZipLimitError
            ? err.message
            : "Branje Word dokumenta (.docx) v brskalniku ni uspelo.",
      };
    }
  }

  if (ext === ".xlsx") {
    try {
      const zip = await inspectZipArchiveLimits(bytes);
      let sharedStrings: string[] = [];
      const ssEntry = zip.file("xl/sharedStrings.xml");
      if (ssEntry) {
        const ssBytes = await readZipEntryBytesSafe(ssEntry);
        sharedStrings = parseSharedStringsXml(
          decodeBytesWithSlovenianFallback(ssBytes)
        );
      }

      const sheetEntries = Object.values(zip.files)
        .filter(
          (entry) =>
            !entry.dir && /^xl\/worksheets\/sheet\d+\.xml$/i.test(entry.name)
        )
        .sort((a, b) => a.name.localeCompare(b.name))
        .slice(0, 10);

      const blocks: string[] = [];
      let totalLen = 0;
      for (const entry of sheetEntries) {
        if (totalLen >= maxChars) break;
        const sheetBytes = await readZipEntryBytesSafe(entry);
        const xml = decodeBytesWithSlovenianFallback(sheetBytes);
        const rows = parseWorksheetXml(xml, sharedStrings);
        if (rows.length > 0) {
          const sheetName = entry.name.replace(/^xl\/worksheets\/|\.xml$/gi, "");
          const block = `--- List: ${sheetName} ---\n${rows.join("\n")}`;
          blocks.push(block);
          totalLen += block.length;
        }
      }
      return finalizeTextResult(
        blocks.join("\n\n"),
        maxChars,
        "Excel preglednica (.xlsx) ne vsebuje berljivega besedila."
      );
    } catch (err) {
      return {
        text: "",
        preview: "",
        manualOnly: true,
        warning:
          err instanceof ZipLimitError
            ? err.message
            : "Branje Excel datoteke (.xlsx) v brskalniku ni uspelo.",
      };
    }
  }

  return {
    text: "",
    preview: "",
    manualOnly: true,
    warning: `Format ${ext || "datoteke"} ne podpira odjemalskega izvleka besedila.`,
  };
}

function canvasToJpegBytes(
  canvas: HTMLCanvasElement,
  quality: number
): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (!blob) {
          reject(new Error("JPEG pretvorba ni uspela."));
          return;
        }
        void blob.arrayBuffer().then(
          (buf) => resolve(new Uint8Array(buf)),
          (err) => reject(err)
        );
      },
      "image/jpeg",
      quality
    );
  });
}

/**
 * V brskalniku z `pdfjs-dist` izlušči besedilo prvih `maxPages` strani PDF-ja (do `maxChars` znakov).
 */
export async function extractClientPdfText(
  pdfBytes: Uint8Array,
  maxPages = MAX_CLIENT_PDF_TEXT_PAGES,
  maxChars = MAX_CLIENT_EXTRACTED_TEXT_CHARS
): Promise<string> {
  if (typeof window === "undefined" || pdfBytes.byteLength === 0) {
    return "";
  }
  try {
    const pdfjsLib = await import("pdfjs-dist");
    pdfjsLib.GlobalWorkerOptions.workerSrc = "/pdf.worker.min.mjs";
    const loadingTask = pdfjsLib.getDocument({ data: pdfBytes.slice() });
    const pdf = await loadingTask.promise;
    try {
      const pageCount = Math.min(pdf.numPages, maxPages);
      const chunks: string[] = [];
      let totalLen = 0;

      for (let pageNumber = 1; pageNumber <= pageCount; pageNumber++) {
        if (totalLen >= maxChars) break;
        const page = await pdf.getPage(pageNumber);
        const textContent = await page.getTextContent();
        const pageText = textContent.items
          .map((item) => ("str" in item && typeof item.str === "string" ? item.str : ""))
          .join(" ")
          .replace(/\s+/g, " ")
          .trim();
        if (pageText) {
          chunks.push(pageText);
          totalLen += pageText.length + 1;
        }
      }

      return normalizeWhitespace(chunks.join("\n\n")).slice(0, maxChars);
    } finally {
      await pdf.destroy();
    }
  } catch {
    return "";
  }
}

/**
 * V brskalniku izriše prve strani skeniranega PDF-ja v optimizirane JPEG slike
 * (največ `1600 px` po daljši stranici, kakovost `0.80`, skupaj strogo pod `3,2 MB`).
 */
export async function renderClientPdfVisionJpegs(
  pdfBytes: Uint8Array,
  options?: {
    maxPages?: number;
    maxDimensionPx?: number;
    quality?: number;
    maxTotalBytes?: number;
  }
): Promise<ClientVisionImage[]> {
  if (typeof document === "undefined" || pdfBytes.byteLength === 0) {
    return [];
  }

  const maxPages = options?.maxPages ?? 3;
  const maxDimensionPx =
    options?.maxDimensionPx ?? MAX_CLIENT_VISION_DIMENSION_PX;
  const baseQuality = options?.quality ?? CLIENT_VISION_JPEG_QUALITY;
  const maxTotalBytes =
    options?.maxTotalBytes ?? MAX_CLIENT_VISION_TOTAL_BYTES;

  try {
    const pdfjsLib = await import("pdfjs-dist");
    pdfjsLib.GlobalWorkerOptions.workerSrc = "/pdf.worker.min.mjs";
    const loadingTask = pdfjsLib.getDocument({ data: pdfBytes.slice() });
    const pdf = await loadingTask.promise;

    try {
      const availablePages = Math.min(pdf.numPages, maxPages);
      if (availablePages < 1) return [];

      const renderPages = async (
        count: number,
        dimLimit: number,
        quality: number
      ): Promise<ClientVisionImage[]> => {
        const result: ClientVisionImage[] = [];
        for (let pageNumber = 1; pageNumber <= count; pageNumber++) {
          const page = await pdf.getPage(pageNumber);
          const baseViewport = page.getViewport({ scale: 1 });
          const longestSide = Math.max(baseViewport.width, baseViewport.height, 1);
          const scale = Math.min(2, dimLimit / longestSide);
          const viewport = page.getViewport({ scale });
          const canvas = document.createElement("canvas");
          canvas.width = Math.max(1, Math.floor(viewport.width));
          canvas.height = Math.max(1, Math.floor(viewport.height));
          const ctx = canvas.getContext("2d");
          if (!ctx) {
            throw new Error("Canvas 2D ni na voljo.");
          }
          ctx.fillStyle = "#FFFFFF";
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          await page.render({ canvasContext: ctx, viewport }).promise;
          const bytes = await canvasToJpegBytes(canvas, quality);
          result.push({
            mimeType: "image/jpeg",
            bytes,
            fileName: `stran-${pageNumber}.jpg`,
          });
          canvas.width = 0;
          canvas.height = 0;
        }
        return result;
      };

      const totalSize = (imgs: ClientVisionImage[]) =>
        imgs.reduce((sum, img) => sum + img.bytes.byteLength, 0);

      let pages = await renderPages(availablePages, maxDimensionPx, baseQuality);
      if (totalSize(pages) <= maxTotalBytes) return pages;

      pages = await renderPages(availablePages, maxDimensionPx, 0.68);
      if (totalSize(pages) <= maxTotalBytes) return pages;

      pages = await renderPages(
        availablePages,
        Math.min(maxDimensionPx, 1280),
        0.65
      );
      if (totalSize(pages) <= maxTotalBytes) return pages;

      for (let count = availablePages - 1; count >= 1; count--) {
        pages = await renderPages(count, Math.min(maxDimensionPx, 1280), 0.65);
        if (totalSize(pages) <= maxTotalBytes) return pages;
      }

      pages = await renderPages(1, 1024, 0.6);
      return totalSize(pages) <= maxTotalBytes ? pages : [];
    } finally {
      await pdf.destroy();
    }
  } catch {
    return [];
  }
}

async function loadImageSource(
  blob: Blob
): Promise<{
  width: number;
  height: number;
  draw: (ctx: CanvasRenderingContext2D, w: number, h: number) => void;
  cleanup: () => void;
}> {
  if (typeof createImageBitmap === "function") {
    try {
      const bitmap = await createImageBitmap(blob);
      return {
        width: bitmap.width,
        height: bitmap.height,
        draw: (ctx, w, h) => ctx.drawImage(bitmap, 0, 0, w, h),
        cleanup: () => bitmap.close(),
      };
    } catch {
      // Nadaljuj z rezervo HTMLImageElement
    }
  }

  const url = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error("Nalaganje slike ni uspelo."));
      el.src = url;
    });
    return {
      width: img.naturalWidth || img.width,
      height: img.naturalHeight || img.height,
      draw: (ctx, w, h) => ctx.drawImage(img, 0, 0, w, h),
      cleanup: () => URL.revokeObjectURL(url),
    };
  } catch (err) {
    URL.revokeObjectURL(url);
    throw err;
  }
}

/**
 * V brskalniku pomanjša veliko sliko (> 3,5 MB) na največ `1600 px` po daljši stranici
 * v optimiziran JPEG (kakovost `0.80`, strogo pod `3,2 MB`).
 */
export async function downscaleClientImageForVision(
  imageBytes: Uint8Array,
  mimeType: string,
  fileName: string,
  options?: {
    maxDimensionPx?: number;
    quality?: number;
    maxTotalBytes?: number;
  }
): Promise<ClientVisionImage> {
  const maxDimensionPx =
    options?.maxDimensionPx ?? MAX_CLIENT_VISION_DIMENSION_PX;
  const baseQuality = options?.quality ?? CLIENT_VISION_JPEG_QUALITY;
  const maxTotalBytes =
    options?.maxTotalBytes ?? MAX_CLIENT_VISION_TOTAL_BYTES;

  const blob = new Blob([imageBytes.slice()], {
    type: mimeType || "image/jpeg",
  });
  const source = await loadImageSource(blob);

  try {
    const renderScaled = async (dimLimit: number, quality: number) => {
      const longest = Math.max(source.width, source.height, 1);
      const ratio = longest > dimLimit ? dimLimit / longest : 1;
      const targetW = Math.max(1, Math.round(source.width * ratio));
      const targetH = Math.max(1, Math.round(source.height * ratio));
      const canvas = document.createElement("canvas");
      canvas.width = targetW;
      canvas.height = targetH;
      const ctx = canvas.getContext("2d");
      if (!ctx) throw new Error("Canvas 2D ni na voljo.");
      ctx.fillStyle = "#FFFFFF";
      ctx.fillRect(0, 0, targetW, targetH);
      source.draw(ctx, targetW, targetH);
      const bytes = await canvasToJpegBytes(canvas, quality);
      canvas.width = 0;
      canvas.height = 0;
      return bytes;
    };

    const safeBaseName =
      fileName.replace(/\.[^.]+$/, "").slice(0, 80) || "slika";
    const outName = `${safeBaseName}-optimizirano.jpg`;

    const attempts: Array<[number, number]> = [
      [maxDimensionPx, baseQuality],
      [maxDimensionPx, 0.68],
      [Math.min(maxDimensionPx, 1280), 0.65],
      [1024, 0.6],
      [800, 0.55],
    ];

    for (const [dim, qual] of attempts) {
      const bytes = await renderScaled(dim, qual);
      if (bytes.byteLength <= maxTotalBytes) {
        return { mimeType: "image/jpeg", bytes, fileName: outName };
      }
    }

    throw new Error(
      "Slike ni bilo mogoče dovolj stisniti za spletno AI analizo (meja 3,5 MB)."
    );
  } finally {
    source.cleanup();
  }
}

/**
 * Za velike datoteke (> 3,5 MB) v `browser`/Vercel načinu pripravi lahek payload,
 * da `/api/extract` nikoli ne zadene ob Vercelovo 4,5 MB HTTP mejo.
 */
export async function buildClientLightweightExtractPayload(params: {
  bytes: Uint8Array;
  fileName: string;
  mimeType: string;
  forceVision?: boolean;
  handwritingMode?: boolean;
}): Promise<ClientLightweightExtractPayload> {
  const { bytes, fileName, mimeType, forceVision, handwritingMode } = params;
  const requireVision = Boolean(forceVision || handwritingMode);

  if (isPdfFileName(fileName)) {
    const extractedText = await extractClientPdfText(bytes);
    const hasRichText = !isSparseExtractedText(extractedText);

    if (hasRichText && !requireVision) {
      return {
        mode: "client-text",
        clientExtractedText: extractedText,
        preview: extractedText.slice(0, MAX_CLIENT_PREVIEW_CHARS),
      };
    }

    const visionImages = await renderClientPdfVisionJpegs(bytes, {
      maxPages: handwritingMode ? 3 : 3,
    });
    if (visionImages.length > 0) {
      return {
        mode: "client-vision",
        clientExtractedText: extractedText || undefined,
        preview: extractedText
          ? extractedText.slice(0, MAX_CLIENT_PREVIEW_CHARS)
          : undefined,
        visionImages,
      };
    }

    if (extractedText.trim().length > 0) {
      return {
        mode: "client-text",
        clientExtractedText: extractedText,
        preview: extractedText.slice(0, MAX_CLIENT_PREVIEW_CHARS),
        warning:
          "PDF presega 3,5 MB in izris strani ni uspel; AI je analiziral izluščeno besedilo prvih strani.",
      };
    }

    return {
      mode: "client-manual",
      manualWarning:
        "Velik skeniran PDF (> 3,5 MB) – v brskalniku ni bilo mogoče pripraviti optimizirane slike za AI branje. Originalna datoteka je varno shranjena; vnesite podatke ročno.",
    };
  }

  if (isImageFileName(fileName)) {
    const jpeg = await downscaleClientImageForVision(bytes, mimeType, fileName);
    return {
      mode: "client-vision",
      visionImages: [jpeg],
    };
  }

  const office = await extractClientOfficeOrCadText(bytes, fileName);
  if (office.manualOnly || !office.text.trim()) {
    return {
      mode: "client-manual",
      manualWarning:
        office.warning ||
        "Iz velike datoteke ni bilo mogoče izluščiti besedila za AI analizo. Originalna datoteka je ohranjena; vnesite podatke ročno.",
    };
  }

  return {
    mode: "client-text",
    clientExtractedText: office.text,
    preview: office.preview,
    warning: office.warning,
  };
}
