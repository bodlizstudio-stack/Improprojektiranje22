import ExcelJS from "exceljs";
import { extractSafeFileExtension, isBinaryDxfBuffer } from "./pdf-validator";
import {
  inspectZipArchiveLimits,
  readZipEntryBytesSafe,
  ZipLimitError,
} from "./zip-guard";

export const MAX_EXTRACTED_TEXT_CHARS = 16_000;
export const MAX_DXF_EXTRACTED_CHARS = 6_000;
export const MAX_PREVIEW_CHARS = 2_500;

export interface TextExtractionOutput {
  text: string;
  preview: string;
  warning?: string;
}

function normalizeTextWhitespace(raw: string): string {
  return raw
    .replace(/\uFEFF/g, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function finalizeOutput(
  rawText: string,
  emptyWarning?: string,
  minMeaningfulChars = 1
): TextExtractionOutput {
  const normalized = normalizeTextWhitespace(rawText);
  if (!normalized || normalized.length < minMeaningfulChars) {
    return {
      text: "",
      preview: "",
      warning:
        emptyWarning ?? "Iz datoteke ni bilo mogoče izvleči berljivega besedila.",
    };
  }

  const text =
    normalized.length > MAX_EXTRACTED_TEXT_CHARS
      ? normalized.slice(0, MAX_EXTRACTED_TEXT_CHARS)
      : normalized;

  const preview =
    normalized.length > MAX_PREVIEW_CHARS
      ? `${normalized.slice(0, MAX_PREVIEW_CHARS).trimEnd()}…`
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
    .replace(/&#(\d+);/g, (_match, dec) => {
      const code = Number(dec);
      return Number.isFinite(code) && code > 0 ? String.fromCodePoint(code) : "";
    })
    .replace(/&#x([0-9a-fA-F]+);/g, (_match, hex) => {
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
  const withoutTags = withBreaks.replace(/<[^>]+>/g, "");
  return decodeXmlEntities(withoutTags);
}

async function extractDocxText(buffer: Buffer): Promise<TextExtractionOutput> {
  try {
    const zip = await inspectZipArchiveLimits(buffer);
    const candidateParts = [
      "word/header1.xml",
      "word/document.xml",
      "word/footer1.xml",
    ];
    const sections: string[] = [];

    for (const partName of candidateParts) {
      const entry = zip.file(partName);
      if (!entry) continue;
      const bytes = await readZipEntryBytesSafe(entry);
      const xml = Buffer.from(bytes).toString("utf8");
      const text = stripWordXmlToText(xml).trim();
      if (text) {
        sections.push(text);
      }
    }

    if (sections.length === 0) {
      return finalizeOutput(
        "",
        "Word dokument (.docx) ne vsebuje berljivega besedila (npr. vsebuje le slike)."
      );
    }

    return finalizeOutput(sections.join("\n\n"));
  } catch (err) {
    return {
      text: "",
      preview: "",
      warning:
        err instanceof ZipLimitError
          ? err.message
          : "Branje Word dokumenta (.docx) ni uspelo.",
    };
  }
}

function formatExcelDate(date: Date): string {
  const d = String(date.getUTCDate()).padStart(2, "0");
  const m = String(date.getUTCMonth() + 1).padStart(2, "0");
  const y = date.getUTCFullYear();
  return `${d}.${m}.${y}`;
}

function extractExcelCellText(value: ExcelJS.CellValue): string {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? "" : formatExcelDate(value);
  }
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
    return String(value).trim();
  }
  if (typeof value === "object") {
    if ("richText" in value && Array.isArray(value.richText)) {
      return value.richText.map((part) => part.text ?? "").join("").trim();
    }
    if ("result" in value && value.result !== undefined && value.result !== null) {
      return extractExcelCellText(value.result as ExcelJS.CellValue);
    }
    if ("text" in value && typeof value.text === "string") {
      return value.text.trim();
    }
  }
  return "";
}

async function extractXlsxText(buffer: Buffer): Promise<TextExtractionOutput> {
  try {
    const zip = await inspectZipArchiveLimits(buffer);
    for (const entry of Object.values(zip.files)) {
      if (entry.dir) continue;
      if (
        entry.name.startsWith("xl/worksheets/") ||
        entry.name === "xl/sharedStrings.xml"
      ) {
        await readZipEntryBytesSafe(entry);
      }
    }

    const wb = new ExcelJS.Workbook();
    const arrayBuffer = new Uint8Array(buffer).slice().buffer;
    await wb.xlsx.load(arrayBuffer);

    const sheetBlocks: string[] = [];
    const maxSheets = Math.min(wb.worksheets.length, 10);

    for (let sIdx = 0; sIdx < maxSheets; sIdx++) {
      const sheet = wb.worksheets[sIdx];
      if (!sheet) continue;
      const lines: string[] = [];
      const maxRow = Math.min(sheet.rowCount || sheet.actualRowCount || 0, 300);

      for (let r = 1; r <= maxRow; r++) {
        const row = sheet.getRow(r);
        const cells: string[] = [];
        const maxCol = Math.min(row.cellCount || 25, 25);
        for (let c = 1; c <= maxCol; c++) {
          const text = extractExcelCellText(row.getCell(c).value);
          if (text) {
            cells.push(text);
          }
        }
        if (cells.length > 0) {
          lines.push(cells.join(" | "));
        }
      }

      if (lines.length > 0) {
        sheetBlocks.push(`--- List: ${sheet.name} ---\n${lines.join("\n")}`);
      }
    }

    if (sheetBlocks.length === 0) {
      return finalizeOutput(
        "",
        "Excel preglednica (.xlsx) ne vsebuje berljivega besedila."
      );
    }

    return finalizeOutput(sheetBlocks.join("\n\n"));
  } catch (err) {
    return {
      text: "",
      preview: "",
      warning:
        err instanceof ZipLimitError
          ? err.message
          : "Branje Excel datoteke (.xlsx) ni uspelo.",
    };
  }
}

function decodeRfc2047Header(raw: string): string {
  return raw.replace(
    /=\?([^?]+)\?([BQ])\?([^?]*)\?=/gi,
    (_match, charset: string, encoding: string, payload: string) => {
      try {
        const enc = encoding.toUpperCase();
        if (enc === "B") {
          const buf = Buffer.from(payload, "base64");
          return buf.toString(
            charset.toLowerCase().includes("utf-8") ? "utf8" : "latin1"
          );
        }
        const cleaned = payload.replace(/_/g, " ");
        const bytes: number[] = [];
        for (let i = 0; i < cleaned.length; i++) {
          if (cleaned[i] === "=" && /^[0-9a-fA-F]{2}$/.test(cleaned.slice(i + 1, i + 3))) {
            bytes.push(Number.parseInt(cleaned.slice(i + 1, i + 3), 16));
            i += 2;
          } else {
            bytes.push(cleaned.charCodeAt(i));
          }
        }
        return Buffer.from(bytes).toString(
          charset.toLowerCase().includes("utf-8") ? "utf8" : "latin1"
        );
      } catch {
        return _match;
      }
    }
  );
}

function decodeQuotedPrintableUtf8(input: string): string {
  const unfolded = input.replace(/=\r?\n/g, "");
  const bytes: number[] = [];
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
        const encoded = Buffer.from(unfolded[i]!, "utf8");
        for (const b of encoded) bytes.push(b);
      }
    }
  }
  return Buffer.from(bytes).toString("utf8");
}

function decodeBase64PartToText(payload: string): string {
  const compact = payload.replace(/\s+/g, "");
  if (!compact || !/^[A-Za-z0-9+/=]+$/.test(compact)) return "";
  try {
    return Buffer.from(compact, "base64").toString("utf8");
  } catch {
    return "";
  }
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
  if (contentType && !contentType.includes("text/plain") && !contentType.includes("text/html")) {
    return { kind: "skip", text: "" };
  }

  const isHtml = contentType.includes("text/html");
  let decoded = partBodyRaw;
  if (transferEncoding.includes("base64")) {
    decoded = decodeBase64PartToText(partBodyRaw);
  } else if (transferEncoding.includes("quoted-printable")) {
    decoded = decodeQuotedPrintableUtf8(partBodyRaw);
  } else {
    // Za enostavna sporočila brez MIME glave izpusti surove dolge base64 vrstice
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
  const boundaryMatch = /boundary\s*=\s*(?:"([^"]+)"|([^\s;]+))/i.exec(unfolded);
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

  if (plainParts.length > 0) return plainParts;
  return htmlParts;
}

function extractEmlText(buffer: Buffer): TextExtractionOutput {
  const raw = buffer
    .toString("utf8")
    .replace(/\uFEFF/g, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n");
  const separatorIdx = raw.indexOf("\n\n");
  const headerBlock = separatorIdx >= 0 ? raw.slice(0, separatorIdx) : raw;
  const bodyBlock = separatorIdx >= 0 ? raw.slice(separatorIdx + 2) : "";

  // Združi zlomljene vrstice glave (header folding)
  const unfoldedHeaders = headerBlock.replace(/\n[ \t]+/g, " ");
  const interestingHeaders: string[] = [];
  for (const line of unfoldedHeaders.split("\n")) {
    const m = /^(Subject|From|To|Date):\s*(.+)$/i.exec(line.trim());
    if (m && m[1] && m[2]) {
      interestingHeaders.push(`${m[1]}: ${decodeRfc2047Header(m[2].trim())}`);
    }
  }

  const bodyParts = collectEmlBodyParts(headerBlock, bodyBlock);
  const combined = [...interestingHeaders, "", bodyParts.join("\n\n")].join("\n");
  return finalizeOutput(
    combined,
    "E-poštno sporočilo (.eml) ne vsebuje berljivega besedila.",
    1
  );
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

function decodeTextWithSlovenianFallback(buffer: Buffer): string {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buffer);
  } catch {
    try {
      return new TextDecoder("windows-1250").decode(buffer);
    } catch {
      let out = "";
      for (let i = 0; i < buffer.length; i++) {
        const byte = buffer[i]!;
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

function cleanDxfFormatting(raw: string): string {
  return raw
    .replace(/\\U\+([0-9a-fA-F]{4})/g, (_match, hex: string) => {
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

function isPureNumericOrCoordinateText(text: string): boolean {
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

function extractDxfText(buffer: Buffer): TextExtractionOutput {
  if (isBinaryDxfBuffer(buffer)) {
    return {
      text: "",
      preview: "",
      warning:
        "Binarni DXF načrt – samodejno AI branje ni mogoče, vnesite podatke ročno.",
    };
  }

  const decoded = decodeTextWithSlovenianFallback(buffer)
    .replace(/\uFEFF/g, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n");

  const lines = decoded.split("\n");
  const layers: string[] = [];
  const layerSeen = new Set<string>();
  const fallbackSystemLayers = new Set<string>();
  const texts: string[] = [];
  const textSeen = new Set<string>();
  const headerEntries: string[] = [];
  const headerSeen = new Set<string>();

  const addLayer = (rawLayer: string) => {
    const cleaned = cleanDxfFormatting(rawLayer);
    if (!cleaned) return;
    const key = cleaned.toUpperCase();
    if (key === "0" || key === "DEFPOINTS") {
      fallbackSystemLayers.add(cleaned);
      return;
    }
    if (layerSeen.has(key)) return;
    layerSeen.add(key);
    layers.push(cleaned);
  };

  const addTextEntry = (rawValue: string) => {
    const cleaned = cleanDxfFormatting(rawValue);
    if (!cleaned) return;
    for (const part of cleaned.split("\n")) {
      const piece = part.replace(/\s+/g, " ").trim();
      if (!piece || isPureNumericOrCoordinateText(piece)) continue;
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
  let pendingTextParts: string[] = [];

  const flushPendingText = () => {
    if (pendingTextParts.length === 0) return;
    addTextEntry(pendingTextParts.join(""));
    pendingTextParts = [];
  };

  for (let i = 0; i + 1 < lines.length; i += 2) {
    const code = lines[i]!.trim();
    const rawValue = lines[i + 1]!;
    const value = rawValue.trim();

    if (code === "999") {
      const comment = cleanDxfFormatting(value);
      if (comment && !isPureNumericOrCoordinateText(comment)) {
        const key = comment.toUpperCase();
        if (!headerSeen.has(key)) {
          headerSeen.add(key);
          headerEntries.push(`Komentar: ${comment}`);
        }
      }
      continue;
    }

    if (code === "0") {
      flushPendingText();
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
        if (cleanedVal && !isPureNumericOrCoordinateText(cleanedVal)) {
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
      pendingTextParts.push(rawValue);
    }
  }

  flushPendingText();

  const resolvedLayers =
    layers.length > 0 ? layers : Array.from(fallbackSystemLayers);

  if (
    resolvedLayers.length === 0 &&
    texts.length === 0 &&
    headerEntries.length === 0
  ) {
    return {
      text: "",
      preview: "",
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
  if (resolvedLayers.length > 0) {
    sections.push(
      `Sloji (${resolvedLayers.length}): ${resolvedLayers.slice(0, 80).join(", ")}`
    );
  }
  if (texts.length > 0) {
    sections.push(
      `Besedila v načrtu (${texts.length}):\n${texts
        .slice(0, 180)
        .map((t) => `- ${t}`)
        .join("\n")}`
    );
  }

  const normalized = normalizeTextWhitespace(sections.join("\n\n"));
  const text =
    normalized.length > MAX_DXF_EXTRACTED_CHARS
      ? normalized.slice(0, MAX_DXF_EXTRACTED_CHARS)
      : normalized;
  const preview =
    normalized.length > MAX_PREVIEW_CHARS
      ? `${normalized.slice(0, MAX_PREVIEW_CHARS).trimEnd()}…`
      : normalized;

  return { text, preview };
}

/**
 * Izvleče berljivo besedilo iz Office/besedilnih datotek (.docx, .xlsx, .txt, .eml, .dxf)
 * na strežniku za AI obdelavo in predogled izvlečka v brskalniku.
 */
export async function extractTextFromOfficeOrTextBuffer(
  buffer: Buffer,
  fileName: string
): Promise<TextExtractionOutput> {
  const ext = extractSafeFileExtension(fileName);
  switch (ext) {
    case ".docx":
      return extractDocxText(buffer);
    case ".xlsx":
      return extractXlsxText(buffer);
    case ".eml":
      return extractEmlText(buffer);
    case ".dxf":
      return extractDxfText(buffer);
    case ".txt":
    case ".csv":
      return finalizeOutput(
        buffer.toString("utf8"),
        "Besedilna datoteka (.txt) je prazna."
      );
    default:
      return {
        text: "",
        preview: "",
        warning: `Format ${ext || "datoteke"} ne podpira izvleka besedila.`,
      };
  }
}
