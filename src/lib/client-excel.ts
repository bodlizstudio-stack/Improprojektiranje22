import ExcelJS from "exceljs";
import JSZip from "jszip";
import {
  buildDocumentRowValues,
  buildExcelWorkbook,
  detectHeaderRowInSheet,
  DOCUMENT_DATE_COLUMN_HEADER,
  DOCUMENT_DATE_COLUMN_NUMBER,
  DOCUMENT_DATE_COLUMN_WIDTH,
  DOCUMENT_DATE_NUM_FMT,
  ensureExcelColumnWidths,
  ensureIssueDateColumnInSheet,
  EXCEL_COLUMNS,
  EXCEL_EUR_NUM_FMT,
  EXCEL_USD_NUM_FMT,
  excelColumnNumberToLetter,
  findLastDataRowNumber,
  findLastHeaderColumnNumber,
  inspectIssueDateColumn,
  isIssueDateHeader,
  isZalozenaHeader,
  styleDataRow,
  writeDocumentRowToSheet,
  type ExcelDocumentInput,
} from "@/lib/excel-export";
import type { FilenameRenderOptions } from "@/lib/schemas/document";
import {
  OOXML_ZIP_GUARD_OPTIONS,
  PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE,
  validateXlsxBuffer,
} from "@/lib/security/xlsx-validator";
import { inspectZipArchiveLimits, ZipLimitError } from "@/lib/security/zip-guard";

const DEFAULT_START_ID = 70001;
const LARGE_SHEET_NO_SHIFT_ROW_THRESHOLD = 2500;
const EXCEL_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;

export interface ExistingExcelMetaResult {
  fileName: string;
  fileSizeBytes: number;
  sheetName: string;
  sheetNames: string[];
  existingRows: number;
  maxId: number | null;
  nextId: number;
  headerCount: number;
  headers: string[];
  hasIssueDateColumn: boolean;
  issueDateColumnHeader: string;
  issueDateColumnNumber: number;
  issueDateColumnLetter: string;
  willAddIssueDateColumn: boolean;
  parser: "jszip-xml" | "exceljs";
}

export interface AppendExistingExcelParams {
  existingBytes: Uint8Array;
  existingFileName: string;
  documents: ExcelDocumentInput[];
  filenameOptions?: FilenameRenderOptions;
  preferredSheetName?: string;
}

export type AppendExcelMethod = "exceljs" | "jszip-xml" | "standalone-fallback";

export interface AppendExistingExcelResult {
  bytes: Uint8Array;
  outputFileName: string;
  method: AppendExcelMethod;
  addedCount: number;
  sheetName: string;
  issueDateColumnLetter: string;
  addedIssueDateColumn: boolean;
  warning?: string;
}

export function formatExcelSizeMb(byteLength: number): string {
  const mb = Math.max(0, byteLength) / (1024 * 1024);
  return `${mb.toFixed(1).replace(".", ",")} MB`;
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

function buildAsciiAttachmentStem(fileName: string): string {
  const withoutExt = fileName.replace(/\.xlsx$/i, "");
  const ascii = withoutExt
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-zA-Z0-9_-]+/g, "_")
    .replace(/^_+|_+$/g, "");
  return ascii || "INPRO_GROUP_evidenca";
}

function normalizeHeaderLabel(value: unknown): string {
  if (value === null || value === undefined) return "";
  return String(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function decodeXmlEntities(text: string): string {
  if (!text.includes("&") && !text.includes("_x")) return text;
  const decoded = text.replace(
    /&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g,
    (match, entity: string) => {
      switch (entity) {
        case "amp":
          return "&";
        case "lt":
          return "<";
        case "gt":
          return ">";
        case "quot":
          return '"';
        case "apos":
          return "'";
        default: {
          if (entity.startsWith("#x")) {
            const code = parseInt(entity.slice(2), 16);
            return Number.isFinite(code) ? String.fromCodePoint(code) : match;
          }
          if (entity.startsWith("#")) {
            const code = parseInt(entity.slice(1), 10);
            return Number.isFinite(code) ? String.fromCodePoint(code) : match;
          }
          return match;
        }
      }
    }
  );
  return decoded.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16))
  );
}

function escapeXmlText(value: string): string {
  return value
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function parsePositiveIntId(raw: string): number | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  if (/^\d+$/.test(trimmed)) {
    const parsed = Number(trimmed);
    return Number.isSafeInteger(parsed) && parsed > 0 ? parsed : null;
  }
  if (/^\d+\.0+$/.test(trimmed)) {
    const parsed = Number(trimmed);
    return Number.isSafeInteger(parsed) && parsed > 0 ? parsed : null;
  }
  return null;
}

function cellRefToColNumber(ref: string): number {
  let num = 0;
  for (let i = 0; i < ref.length; i += 1) {
    const code = ref.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      num = num * 26 + (code - 64);
    } else if (code >= 97 && code <= 122) {
      num = num * 26 + (code - 96);
    } else {
      break;
    }
  }
  return num;
}

function extractXmlAttr(tag: string, attrName: string): string | null {
  const doubleToken = `${attrName}="`;
  let idx = tag.indexOf(doubleToken);
  if (idx !== -1) {
    // Zagotovi, da ne ujame daljšega atributa (npr. id="..." znotraj r:id="...")
    const prev = idx > 0 ? tag.charAt(idx - 1) : " ";
    if (prev === " " || prev === "\t" || prev === "\n" || prev === "\r") {
      const start = idx + doubleToken.length;
      const end = tag.indexOf('"', start);
      if (end !== -1) return tag.slice(start, end);
    } else {
      // Poišči naslednjo pojavitev z belino pred imenom atributa
      let searchPos = idx + 1;
      while (searchPos < tag.length) {
        idx = tag.indexOf(doubleToken, searchPos);
        if (idx === -1) break;
        const ch = tag.charAt(idx - 1);
        if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
          const start = idx + doubleToken.length;
          const end = tag.indexOf('"', start);
          if (end !== -1) return tag.slice(start, end);
        }
        searchPos = idx + 1;
      }
    }
  }

  const singleToken = `${attrName}='`;
  let sIdx = tag.indexOf(singleToken);
  while (sIdx !== -1) {
    const ch = sIdx > 0 ? tag.charAt(sIdx - 1) : " ";
    if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
      const start = sIdx + singleToken.length;
      const end = tag.indexOf("'", start);
      if (end !== -1) return tag.slice(start, end);
    }
    sIdx = tag.indexOf(singleToken, sIdx + 1);
  }

  return null;
}

function getZipEntryCaseInsensitive(
  zip: JSZip,
  targetPath: string
): JSZip.JSZipObject | null {
  const exact = zip.file(targetPath);
  if (exact) return exact;
  const normalizedTarget = targetPath.replace(/^\/+/, "").toLowerCase();
  const keys = Object.keys(zip.files);
  for (const key of keys) {
    if (key.replace(/^\/+/, "").toLowerCase() === normalizedTarget) {
      return zip.files[key] ?? null;
    }
  }
  return null;
}

function hasEncryptionEntryInZip(zip: JSZip): boolean {
  const keys = Object.keys(zip.files);
  for (const key of keys) {
    const lower = key.toLowerCase();
    if (
      lower === "encryptioninfo" ||
      lower === "encryptedpackage" ||
      lower.endsWith("/encryptioninfo") ||
      lower.endsWith("/encryptedpackage")
    ) {
      return true;
    }
  }
  return false;
}

function resolveWorkbookTargetPath(rawTarget: string): string {
  const cleaned = rawTarget.replace(/\\/g, "/").trim();
  if (cleaned.startsWith("/")) {
    return cleaned.replace(/^\/+/, "");
  }
  if (cleaned.toLowerCase().startsWith("xl/")) {
    return cleaned;
  }
  return `xl/${cleaned.replace(/^\.\//, "")}`;
}

interface SheetDescriptor {
  name: string;
  rId: string;
  targetPath: string;
  state: string;
}

async function resolveWorkbookSheets(zip: JSZip): Promise<SheetDescriptor[]> {
  const workbookEntry = getZipEntryCaseInsensitive(zip, "xl/workbook.xml");
  if (!workbookEntry) return [];

  const workbookXml = await workbookEntry.async("string");
  const relsEntry = getZipEntryCaseInsensitive(
    zip,
    "xl/_rels/workbook.xml.rels"
  );
  const relsMap = new Map<string, string>();
  if (relsEntry) {
    const relsXml = await relsEntry.async("string");
    let pos = 0;
    while (pos < relsXml.length) {
      const start = relsXml.indexOf("<Relationship", pos);
      if (start === -1) break;
      const end = relsXml.indexOf(">", start);
      if (end === -1) break;
      const tag = relsXml.slice(start, end + 1);
      const id = extractXmlAttr(tag, "Id");
      const target = extractXmlAttr(tag, "Target");
      if (id && target) {
        relsMap.set(id, resolveWorkbookTargetPath(target));
      }
      pos = end + 1;
    }
  }

  const sheets: SheetDescriptor[] = [];
  let pos = 0;
  while (pos < workbookXml.length) {
    const start = workbookXml.indexOf("<sheet", pos);
    if (start === -1) break;
    const afterChar = workbookXml.charAt(start + 6);
    if (afterChar !== " " && afterChar !== "\t" && afterChar !== "\n" && afterChar !== "\r") {
      pos = start + 6;
      continue;
    }
    const end = workbookXml.indexOf(">", start);
    if (end === -1) break;
    const tag = workbookXml.slice(start, end + 1);
    const name = decodeXmlEntities(extractXmlAttr(tag, "name") || "List1");
    const rId = extractXmlAttr(tag, "r:id") || "";
    const state = extractXmlAttr(tag, "state") || "visible";
    const resolved = relsMap.get(rId);
    if (resolved) {
      sheets.push({ name, rId, targetPath: resolved, state });
    }
    pos = end + 1;
  }

  return sheets;
}

function chooseTargetSheetDescriptor(
  sheets: SheetDescriptor[],
  preferredSheetName?: string
): SheetDescriptor | null {
  if (sheets.length === 0) return null;
  if (preferredSheetName) {
    const match = sheets.find((s) => s.name === preferredSheetName);
    if (match) return match;
  }
  const evidenca = sheets.find(
    (s) => normalizeHeaderLabel(s.name) === "evidenca dokumentov"
  );
  if (evidenca) return evidenca;
  const list1 = sheets.find((s) => normalizeHeaderLabel(s.name) === "list1");
  if (list1) return list1;
  const firstVisible = sheets.find(
    (s) => s.state !== "hidden" && s.state !== "veryHidden"
  );
  return firstVisible ?? sheets[0] ?? null;
}

function extractInlineOrSharedText(fragment: string): string {
  // Odstrani fonetične opombe (<rPh>...</rPh>), če obstajajo
  let cleaned = fragment;
  if (cleaned.includes("<rPh")) {
    let out = "";
    let cursor = 0;
    while (cursor < cleaned.length) {
      const rphStart = cleaned.indexOf("<rPh", cursor);
      if (rphStart === -1) {
        out += cleaned.slice(cursor);
        break;
      }
      out += cleaned.slice(cursor, rphStart);
      const rphEnd = cleaned.indexOf("</rPh>", rphStart);
      if (rphEnd === -1) break;
      cursor = rphEnd + 6;
    }
    cleaned = out;
  }

  if (!cleaned.includes("<t")) return "";

  let result = "";
  let pos = 0;
  while (pos < cleaned.length) {
    const tStart = cleaned.indexOf("<t", pos);
    if (tStart === -1) break;
    const nextCh = cleaned.charAt(tStart + 2);
    if (nextCh !== ">" && nextCh !== " " && nextCh !== "\t" && nextCh !== "\n" && nextCh !== "\r" && nextCh !== "/") {
      pos = tStart + 2;
      continue;
    }
    const openEnd = cleaned.indexOf(">", tStart);
    if (openEnd === -1) break;
    if (cleaned.charAt(openEnd - 1) === "/") {
      pos = openEnd + 1;
      continue;
    }
    const closeStart = cleaned.indexOf("</t>", openEnd + 1);
    if (closeStart === -1) break;
    result += cleaned.slice(openEnd + 1, closeStart);
    pos = closeStart + 4;
  }
  return decodeXmlEntities(result);
}

/**
 * Hiter indeksni bralnik za `xl/sharedStrings.xml` (brez počasnega DOM ali regex backtrackinga).
 */
async function readSharedStringsArray(zip: JSZip): Promise<string[]> {
  const entry = getZipEntryCaseInsensitive(zip, "xl/sharedStrings.xml");
  if (!entry) return [];
  const xml = await entry.async("string");
  const strings: string[] = [];

  let pos = 0;
  while (pos < xml.length) {
    const siStart = xml.indexOf("<si", pos);
    if (siStart === -1) break;
    const nextCh = xml.charAt(siStart + 3);
    if (nextCh !== ">" && nextCh !== " " && nextCh !== "/") {
      pos = siStart + 3;
      continue;
    }
    const openEnd = xml.indexOf(">", siStart);
    if (openEnd === -1) break;
    if (xml.charAt(openEnd - 1) === "/") {
      strings.push("");
      pos = openEnd + 1;
      continue;
    }
    const siEnd = xml.indexOf("</si>", openEnd + 1);
    if (siEnd === -1) break;
    strings.push(extractInlineOrSharedText(xml.slice(openEnd + 1, siEnd)));
    pos = siEnd + 5;
  }

  return strings;
}

function extractTagText(fragment: string, tagName: string): string | null {
  const token = `<${tagName}`;
  const closeToken = `</${tagName}>`;
  let pos = 0;
  while (pos < fragment.length) {
    const start = fragment.indexOf(token, pos);
    if (start === -1) return null;
    const ch = fragment.charAt(start + token.length);
    if (ch !== ">" && ch !== " " && ch !== "/") {
      pos = start + token.length;
      continue;
    }
    const openEnd = fragment.indexOf(">", start);
    if (openEnd === -1) return null;
    if (fragment.charAt(openEnd - 1) === "/") return "";
    const close = fragment.indexOf(closeToken, openEnd + 1);
    if (close === -1) return null;
    return fragment.slice(openEnd + 1, close);
  }
  return null;
}

interface ParsedCell {
  colNumber: number;
  text: string;
}

function parseRowCells(
  rowContent: string,
  sharedStrings: string[],
  fallbackColCounter = 0
): ParsedCell[] {
  const cells: ParsedCell[] = [];
  let pos = 0;
  let lastCol = fallbackColCounter;

  while (pos < rowContent.length) {
    const cStart = rowContent.indexOf("<c", pos);
    if (cStart === -1) break;
    const nextCh = rowContent.charAt(cStart + 2);
    if (nextCh !== ">" && nextCh !== " " && nextCh !== "\t" && nextCh !== "\n" && nextCh !== "\r" && nextCh !== "/") {
      pos = cStart + 2;
      continue;
    }
    const openEnd = rowContent.indexOf(">", cStart);
    if (openEnd === -1) break;
    const openTag = rowContent.slice(cStart, openEnd + 1);
    const selfClosing = rowContent.charAt(openEnd - 1) === "/";

    let inner = "";
    let nextPos = openEnd + 1;
    if (!selfClosing) {
      const cEnd = rowContent.indexOf("</c>", openEnd + 1);
      if (cEnd === -1) break;
      inner = rowContent.slice(openEnd + 1, cEnd);
      nextPos = cEnd + 4;
    }

    const ref = extractXmlAttr(openTag, "r");
    const colNumber = ref ? cellRefToColNumber(ref) : lastCol + 1;
    lastCol = colNumber;

    if (!selfClosing && inner) {
      const cellType = extractXmlAttr(openTag, "t") || "";
      let text = "";
      if (cellType === "s") {
        const vRaw = extractTagText(inner, "v");
        if (vRaw !== null) {
          const idx = parseInt(vRaw.trim(), 10);
          if (Number.isInteger(idx) && idx >= 0 && idx < sharedStrings.length) {
            text = sharedStrings[idx] ?? "";
          }
        }
      } else if (cellType === "inlineStr") {
        text = extractInlineOrSharedText(inner);
      } else if (cellType === "str" || cellType === "b" || cellType === "") {
        const vRaw = extractTagText(inner, "v");
        if (vRaw !== null) {
          text = decodeXmlEntities(vRaw);
        }
      } else {
        const vRaw = extractTagText(inner, "v");
        if (vRaw !== null) {
          text = decodeXmlEntities(vRaw);
        }
      }
      if (text !== "") {
        cells.push({ colNumber, text });
      }
    }

    pos = nextPos;
  }

  return cells;
}

function getHeaderInfoFromMap(
  headerMap: Map<number, string>,
  hasHeaderRow: boolean
): {
  headerCount: number;
  headers: string[];
  idColNumber: number;
  hasIssueDateColumn: boolean;
  issueDateColumnHeader: string;
  issueDateColumnNumber: number;
  issueDateColumnLetter: string;
  willAddIssueDateColumn: boolean;
} {
  if (!hasHeaderRow) {
    return {
      headerCount: 0,
      headers: [],
      idColNumber: 1,
      hasIssueDateColumn: false,
      issueDateColumnHeader: DOCUMENT_DATE_COLUMN_HEADER,
      issueDateColumnNumber: DOCUMENT_DATE_COLUMN_NUMBER,
      issueDateColumnLetter: excelColumnNumberToLetter(DOCUMENT_DATE_COLUMN_NUMBER),
      willAddIssueDateColumn: true,
    };
  }

  let headerCount = 0;
  let idColNumber = 1;
  let foundId = false;
  let foundIssueCol: number | null = null;
  let foundIssueHeader: string | null = null;
  let zalozenaCol: number | null = null;

  const sortedCols = Array.from(headerMap.keys()).sort((a, b) => a - b);
  for (const colNum of sortedCols) {
    const val = (headerMap.get(colNum) || "").trim();
    if (!val) continue;
    if (colNum > headerCount) headerCount = colNum;
    if (!foundId && normalizeHeaderLabel(val) === "id") {
      idColNumber = colNum;
      foundId = true;
    }
    if (foundIssueCol === null && isIssueDateHeader(val)) {
      foundIssueCol = colNum;
      foundIssueHeader = val;
    }
    if (zalozenaCol === null && isZalozenaHeader(val)) {
      zalozenaCol = colNum;
    }
  }

  const headers: string[] = [];
  for (let c = 1; c <= headerCount; c += 1) {
    headers.push((headerMap.get(c) || "").trim());
  }

  if (foundIssueCol !== null) {
    return {
      headerCount,
      headers,
      idColNumber,
      hasIssueDateColumn: true,
      issueDateColumnHeader: foundIssueHeader || DOCUMENT_DATE_COLUMN_HEADER,
      issueDateColumnNumber: foundIssueCol,
      issueDateColumnLetter: excelColumnNumberToLetter(foundIssueCol),
      willAddIssueDateColumn: false,
    };
  }

  const targetCol = Math.max(headerCount, EXCEL_COLUMNS.length - 1) + 1;
  return {
    headerCount,
    headers,
    idColNumber,
    hasIssueDateColumn: false,
    issueDateColumnHeader: DOCUMENT_DATE_COLUMN_HEADER,
    issueDateColumnNumber: zalozenaCol !== null ? Math.max(headerCount + 1, targetCol) : targetCol,
    issueDateColumnLetter: excelColumnNumberToLetter(
      zalozenaCol !== null ? Math.max(headerCount + 1, targetCol) : targetCol
    ),
    willAddIssueDateColumn: true,
  };
}

interface ScannedWorksheetSummary {
  sheetName: string;
  sheetPath: string;
  sheetNames: string[];
  headerMap: Map<number, string>;
  hasHeaderRow: boolean;
  existingRows: number;
  maxId: number | null;
  lastRowNumber: number;
  headerInfo: ReturnType<typeof getHeaderInfoFromMap>;
}

async function scanWorksheetViaJsZipXml(
  zip: JSZip,
  preferredSheetName?: string
): Promise<ScannedWorksheetSummary | null> {
  const sheets = await resolveWorkbookSheets(zip);
  const chosen = chooseTargetSheetDescriptor(sheets, preferredSheetName);
  if (!chosen) return null;

  const sheetEntry = getZipEntryCaseInsensitive(zip, chosen.targetPath);
  if (!sheetEntry) return null;

  const [sharedStrings, sheetXml] = await Promise.all([
    readSharedStringsArray(zip),
    sheetEntry.async("string"),
  ]);

  const dataStart = sheetXml.indexOf("<sheetData");
  if (dataStart === -1) return null;
  const dataOpenEnd = sheetXml.indexOf(">", dataStart);
  if (dataOpenEnd === -1) return null;

  const headerMap = new Map<number, string>();
  if (sheetXml.charAt(dataOpenEnd - 1) === "/") {
    const emptyHeaderInfo = getHeaderInfoFromMap(headerMap, false);
    return {
      sheetName: chosen.name,
      sheetPath: chosen.targetPath,
      sheetNames: sheets.map((s) => s.name),
      headerMap,
      hasHeaderRow: false,
      existingRows: 0,
      maxId: null,
      lastRowNumber: 0,
      headerInfo: emptyHeaderInfo,
    };
  }

  const dataEnd = sheetXml.indexOf("</sheetData>", dataOpenEnd + 1);
  if (dataEnd === -1) return null;

  let pos = dataOpenEnd + 1;
  let seqRow = 0;
  let hasHeaderRow = false;
  let idColNumber = 1;
  let existingRows = 0;
  let maxId: number | null = null;
  let lastRowNumber = 0;
  let row1Processed = false;

  while (pos < dataEnd) {
    const rowStart = sheetXml.indexOf("<row", pos);
    if (rowStart === -1 || rowStart >= dataEnd) break;
    const ch = sheetXml.charAt(rowStart + 4);
    if (ch !== ">" && ch !== " " && ch !== "\t" && ch !== "\n" && ch !== "\r" && ch !== "/") {
      pos = rowStart + 4;
      continue;
    }
    const openEnd = sheetXml.indexOf(">", rowStart);
    if (openEnd === -1 || openEnd >= dataEnd) break;
    const openTag = sheetXml.slice(rowStart, openEnd + 1);
    const selfClosing = sheetXml.charAt(openEnd - 1) === "/";
    const rAttr = extractXmlAttr(openTag, "r");
    const rowNumber = rAttr ? parseInt(rAttr, 10) || seqRow + 1 : seqRow + 1;
    seqRow = rowNumber;

    if (selfClosing) {
      pos = openEnd + 1;
      continue;
    }

    const rowEnd = sheetXml.indexOf("</row>", openEnd + 1);
    if (rowEnd === -1 || rowEnd > dataEnd) break;
    const rowContent = sheetXml.slice(openEnd + 1, rowEnd);
    pos = rowEnd + 6;

    const cells = parseRowCells(rowContent, sharedStrings);
    const nonEmptyCells = cells.filter((c) => c.text.trim() !== "");
    if (nonEmptyCells.length === 0) continue;

    if (rowNumber > lastRowNumber) {
      lastRowNumber = rowNumber;
    }

    if (rowNumber === 1 && !row1Processed) {
      row1Processed = true;
      for (const cell of nonEmptyCells) {
        headerMap.set(cell.colNumber, cell.text.trim());
      }
      const col1Val = headerMap.get(1) ?? "";
      hasHeaderRow = parsePositiveIntId(col1Val) === null;
      if (hasHeaderRow) {
        const tempInfo = getHeaderInfoFromMap(headerMap, true);
        idColNumber = tempInfo.idColNumber;
        continue;
      }
    }

    existingRows += 1;
    const idCell = nonEmptyCells.find((c) => c.colNumber === idColNumber);
    if (idCell) {
      const candidateId = parsePositiveIntId(idCell.text);
      if (candidateId !== null && (maxId === null || candidateId > maxId)) {
        maxId = candidateId;
      }
    }
  }

  const headerInfo = getHeaderInfoFromMap(headerMap, hasHeaderRow);
  return {
    sheetName: chosen.name,
    sheetPath: chosen.targetPath,
    sheetNames: sheets.map((s) => s.name),
    headerMap,
    hasHeaderRow,
    existingRows,
    maxId,
    lastRowNumber,
    headerInfo,
  };
}

async function readMetaViaExcelJsFallback(
  bytes: Uint8Array,
  fileName: string,
  preferredSheetName?: string
): Promise<ExistingExcelMetaResult> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(toArrayBuffer(bytes));
  const sheet =
    (preferredSheetName
      ? workbook.worksheets.find((ws) => ws.name === preferredSheetName)
      : undefined) ??
    workbook.worksheets.find(
      (ws) => normalizeHeaderLabel(ws.name) === "evidenca dokumentov"
    ) ??
    workbook.worksheets.find((ws) => normalizeHeaderLabel(ws.name) === "list1") ??
    workbook.worksheets[0];

  if (!sheet) {
    throw new Error("Naložena Excel datoteka ne vsebuje nobenega delovnega lista.");
  }

  const hasHeaderRow = detectHeaderRowInSheet(sheet);
  const issueInfo = inspectIssueDateColumn(sheet, hasHeaderRow);
  const headers: string[] = [];
  if (hasHeaderRow) {
    const row1 = sheet.getRow(1);
    const maxCol = findLastHeaderColumnNumber(row1);
    for (let c = 1; c <= maxCol; c += 1) {
      const raw = row1.getCell(c).value;
      headers.push(raw === null || raw === undefined ? "" : String(raw).trim());
    }
  }

  let idColNumber = 1;
  if (hasHeaderRow) {
    const idx = headers.findIndex((h) => normalizeHeaderLabel(h) === "id");
    if (idx !== -1) idColNumber = idx + 1;
  }

  let existingRows = 0;
  let maxId: number | null = null;
  sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    let hasValue = false;
    row.eachCell({ includeEmpty: false }, (cell) => {
      const v = cell.value;
      if (v !== null && v !== undefined && String(v).trim() !== "") {
        hasValue = true;
      }
    });
    if (!hasValue) return;
    if (rowNumber === 1 && hasHeaderRow) return;

    existingRows += 1;
    const rawId = row.getCell(idColNumber).value;
    const candidateId = parsePositiveIntId(
      rawId === null || rawId === undefined ? "" : String(rawId)
    );
    if (candidateId !== null && (maxId === null || candidateId > maxId)) {
      maxId = candidateId;
    }
  });

  const nextId = maxId !== null ? maxId + 1 : DEFAULT_START_ID;
  return {
    fileName,
    fileSizeBytes: bytes.byteLength,
    sheetName: sheet.name,
    sheetNames: workbook.worksheets.map((ws) => ws.name),
    existingRows,
    maxId,
    nextId,
    headerCount: issueInfo.headerCount,
    headers,
    hasIssueDateColumn: !issueInfo.willAddColumn,
    issueDateColumnHeader: issueInfo.header ?? DOCUMENT_DATE_COLUMN_HEADER,
    issueDateColumnNumber: issueInfo.targetColumnNumber,
    issueDateColumnLetter: issueInfo.targetColumnLetter,
    willAddIssueDateColumn: issueInfo.willAddColumn,
    parser: "exceljs",
  };
}

function classifyExcelError(err: unknown, fallback: string): Error {
  if (err instanceof ZipLimitError) {
    return new Error(err.message);
  }
  if (err instanceof Error) {
    const msg = err.message || "";
    if (
      /encrypted|password|cipher/i.test(msg) ||
      msg === PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE
    ) {
      return new Error(PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE);
    }
    if (/corrupted zip|end of central directory|can't find end of central/i.test(msg)) {
      return new Error(
        "Datoteka .xlsx je poškodovana ali nepopolna (neveljaven ZIP/XML arhiv). Poskusite jo v Excelu ponovno shraniti kot .xlsx."
      );
    }
    if (
      msg.includes(".xls") ||
      msg.includes("prazna") ||
      msg.includes("geslom") ||
      msg.includes("delovnega lista") ||
      msg.includes("presega največjo")
    ) {
      return err;
    }
    return new Error(`${fallback} (${msg})`);
  }
  return new Error(fallback);
}

/**
 * Hitro in varno prebere metapodatke iz obstoječe `.xlsx` datoteke (do 50 MB)
 * neposredno v brskalniku prek `jszip` XML bralnika (brez Vercel 4,5 MB omejitve).
 */
export async function readExistingExcelMetaInBrowser(
  input: File | Uint8Array,
  explicitFileName?: string,
  preferredSheetName?: string
): Promise<ExistingExcelMetaResult> {
  const bytes: Uint8Array =
    typeof File !== "undefined" && input instanceof File
      ? new Uint8Array(await input.arrayBuffer())
      : (input as Uint8Array);
  const fileName =
    explicitFileName ||
    (typeof File !== "undefined" && input instanceof File
      ? input.name
      : "evidenca.xlsx");

  const validation = validateXlsxBuffer(bytes, fileName);
  if (!validation.valid) {
    throw new Error(validation.error || "Neveljavna Excel datoteka.");
  }

  let zip: JSZip;
  try {
    zip = await inspectZipArchiveLimits(bytes, OOXML_ZIP_GUARD_OPTIONS);
  } catch (err) {
    console.error("[client-excel] Napaka pri preverjanju XLSX ZIP arhiva:", err);
    throw classifyExcelError(
      err,
      "Obstoječe Excel datoteke ni bilo mogoče odpreti kot veljavnega .xlsx arhiva."
    );
  }

  if (hasEncryptionEntryInZip(zip)) {
    throw new Error(PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE);
  }

  try {
    const summary = await scanWorksheetViaJsZipXml(zip, preferredSheetName);
    if (summary) {
      const nextId =
        summary.maxId !== null ? summary.maxId + 1 : DEFAULT_START_ID;
      return {
        fileName,
        fileSizeBytes: bytes.byteLength,
        sheetName: summary.sheetName,
        sheetNames: summary.sheetNames,
        existingRows: summary.existingRows,
        maxId: summary.maxId,
        nextId,
        headerCount: summary.headerInfo.headerCount,
        headers: summary.headerInfo.headers,
        hasIssueDateColumn: summary.headerInfo.hasIssueDateColumn,
        issueDateColumnHeader: summary.headerInfo.issueDateColumnHeader,
        issueDateColumnNumber: summary.headerInfo.issueDateColumnNumber,
        issueDateColumnLetter: summary.headerInfo.issueDateColumnLetter,
        willAddIssueDateColumn: summary.headerInfo.willAddIssueDateColumn,
        parser: "jszip-xml",
      };
    }
  } catch (err) {
    console.warn(
      "[client-excel] Hitri jszip XML bralnik ni uspel, poskušam rezervo z ExcelJS:",
      err
    );
  }

  try {
    return await readMetaViaExcelJsFallback(bytes, fileName, preferredSheetName);
  } catch (err) {
    console.error("[client-excel] Napaka pri branju Excela (ExcelJS fallback):", err);
    throw classifyExcelError(
      err,
      "Excel datoteke ni bilo mogoče prebrati. Preverite, ali je veljavna in odklenjena datoteka .xlsx."
    );
  }
}

interface EnsureStylesResult {
  dateARefStyle: number | null;
  issueDateStyle: number | null;
  eurStyle: number | null;
  usdStyle: number | null;
}

function ensureXmlStylesForAppend(stylesXml: string): {
  updatedXml: string;
  styles: EnsureStylesResult;
} {
  try {
    const numFmtsMatch = /<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/.exec(stylesXml);
    let maxFmtId = 164;
    const existingFmts = new Map<string, number>();

    if (numFmtsMatch) {
      const inner = numFmtsMatch[1] ?? "";
      let p = 0;
      while (p < inner.length) {
        const s = inner.indexOf("<numFmt", p);
        if (s === -1) break;
        const e = inner.indexOf(">", s);
        if (e === -1) break;
        const tag = inner.slice(s, e + 1);
        const idRaw = extractXmlAttr(tag, "numFmtId");
        const codeRaw = extractXmlAttr(tag, "formatCode");
        if (idRaw && codeRaw) {
          const id = parseInt(idRaw, 10);
          if (Number.isInteger(id)) {
            if (id > maxFmtId) maxFmtId = id;
            existingFmts.set(decodeXmlEntities(codeRaw), id);
          }
        }
        p = e + 1;
      }
    }

    const newNumFmtEntries: string[] = [];
    const getOrAddNumFmt = (formatCode: string): number => {
      const existing = existingFmts.get(formatCode);
      if (existing !== undefined) return existing;
      maxFmtId += 1;
      existingFmts.set(formatCode, maxFmtId);
      newNumFmtEntries.push(
        `<numFmt numFmtId="${maxFmtId}" formatCode="${escapeXmlText(formatCode)}"/>`
      );
      return maxFmtId;
    };

    const dateAFmtId = getOrAddNumFmt("yyyy-mm-dd");
    const issueDateFmtId = getOrAddNumFmt(DOCUMENT_DATE_NUM_FMT);
    const eurFmtId = getOrAddNumFmt(EXCEL_EUR_NUM_FMT);
    const usdFmtId = getOrAddNumFmt(EXCEL_USD_NUM_FMT);

    let updated = stylesXml;
    if (newNumFmtEntries.length > 0) {
      if (numFmtsMatch) {
        const countMatch = /count="(\d+)"/.exec(numFmtsMatch[0]);
        const currentCount = countMatch?.[1] ? parseInt(countMatch[1], 10) : 0;
        const nextCount = currentCount + newNumFmtEntries.length;
        const replacedOpen = numFmtsMatch[0].replace(
          /<numFmts\b[^>]*>/,
          `<numFmts count="${nextCount}">`
        );
        const injected = replacedOpen.replace(
          "</numFmts>",
          `${newNumFmtEntries.join("")}</numFmts>`
        );
        updated = updated.replace(numFmtsMatch[0], injected);
      } else {
        const newBlock = `<numFmts count="${newNumFmtEntries.length}">${newNumFmtEntries.join("")}</numFmts>`;
        const styleSheetOpen = /<styleSheet\b[^>]*>/.exec(updated);
        if (!styleSheetOpen) {
          return {
            updatedXml: stylesXml,
            styles: {
              dateARefStyle: null,
              issueDateStyle: null,
              eurStyle: null,
              usdStyle: null,
            },
          };
        }
        updated =
          updated.slice(0, styleSheetOpen.index + styleSheetOpen[0].length) +
          newBlock +
          updated.slice(styleSheetOpen.index + styleSheetOpen[0].length);
      }
    }

    const cellXfsMatch = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(updated);
    if (!cellXfsMatch) {
      return {
        updatedXml: stylesXml,
        styles: {
          dateARefStyle: null,
          issueDateStyle: null,
          eurStyle: null,
          usdStyle: null,
        },
      };
    }

    const xfInner = cellXfsMatch[1] ?? "";
    const xfCount = (() => {
      let c = 0;
      let p = 0;
      while (p < xfInner.length) {
        const s = xfInner.indexOf("<xf", p);
        if (s === -1) break;
        const next = xfInner.charAt(s + 3);
        if (next === " " || next === ">" || next === "/") {
          c += 1;
        }
        p = s + 3;
      }
      return c;
    })();

    const appendedXfs: string[] = [];
    const addXf = (numFmtId: number, align: "center" | "right"): number => {
      const idx = xfCount + appendedXfs.length;
      appendedXfs.push(
        `<xf numFmtId="${numFmtId}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="${align}" vertical="center"/></xf>`
      );
      return idx;
    };

    const dateARefStyle = addXf(dateAFmtId, "center");
    const issueDateStyle = addXf(issueDateFmtId, "center");
    const eurStyle = addXf(eurFmtId, "right");
    const usdStyle = addXf(usdFmtId, "right");

    const updatedCellXfs = cellXfsMatch[0]
      .replace(/<cellXfs\b[^>]*>/, `<cellXfs count="${xfCount + appendedXfs.length}">`)
      .replace("</cellXfs>", `${appendedXfs.join("")}</cellXfs>`);
    updated = updated.replace(cellXfsMatch[0], updatedCellXfs);

    return {
      updatedXml: updated,
      styles: { dateARefStyle, issueDateStyle, eurStyle, usdStyle },
    };
  } catch {
    return {
      updatedXml: stylesXml,
      styles: {
        dateARefStyle: null,
        issueDateStyle: null,
        eurStyle: null,
        usdStyle: null,
      },
    };
  }
}

function dateToExcelSerial(date: Date): number {
  const utcDayMs = Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth(),
    date.getUTCDate()
  );
  return Math.round((utcDayMs - EXCEL_EPOCH_UTC_MS) / MS_PER_DAY);
}

function buildColumnMapForXmlAppend(
  headerMap: Map<number, string>,
  hasHeaderRow: boolean,
  issueDateColNumber: number
): Map<string, number> {
  const colByKey = new Map<string, number>();

  EXCEL_COLUMNS.forEach((col, idx) => {
    if (col.key === "datumDokumenta") {
      colByKey.set(col.key, issueDateColNumber);
      return;
    }
    if (!hasHeaderRow) {
      colByKey.set(col.key, idx + 1);
      return;
    }

    let matchedCol: number | null = null;
    for (const [colNum, headerText] of headerMap.entries()) {
      const norm = normalizeHeaderLabel(headerText);
      if (col.key === "zalozena" && isZalozenaHeader(headerText)) {
        matchedCol = colNum;
        break;
      }
      if (
        col.key === "sifra" &&
        (norm === "sifra" || norm === "sifra podjetja" || norm === "sifra pod" || norm === "sif podjetja")
      ) {
        matchedCol = colNum;
        break;
      }
      if (
        col.key === "podjetje" &&
        (norm === "podjetje" || norm === "naziv podjetja" || norm === "ime podjetja")
      ) {
        matchedCol = colNum;
        break;
      }
      if (norm === normalizeHeaderLabel(col.header)) {
        matchedCol = colNum;
        break;
      }
    }
    colByKey.set(col.key, matchedCol ?? idx + 1);
  });

  return colByKey;
}

/**
 * Rezervni XML-append način prek `jszip`: neposredno pripne nove `<row>` vrstice
 * na konec ciljnega delovnega lista (`xl/worksheets/sheetX.xml`), brez prepisovanja
 * obstoječih 50.000 vrstic, formul, grafov ali slogov.
 */
export async function appendRowsToExcelViaJsZipXml(
  params: AppendExistingExcelParams
): Promise<AppendExistingExcelResult> {
  const { existingBytes, existingFileName, documents, filenameOptions, preferredSheetName } =
    params;

  const zip = await inspectZipArchiveLimits(existingBytes, OOXML_ZIP_GUARD_OPTIONS);
  if (hasEncryptionEntryInZip(zip)) {
    throw new Error(PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE);
  }

  const summary = await scanWorksheetViaJsZipXml(zip, preferredSheetName);
  if (!summary) {
    throw new Error("V .xlsx datoteki ni bilo mogoče najti delovnega lista.");
  }

  const sheetEntry = getZipEntryCaseInsensitive(zip, summary.sheetPath);
  if (!sheetEntry) {
    throw new Error("Ciljni delovni list v .xlsx arhivu ni najden.");
  }

  let sheetXml = await sheetEntry.async("string");
  let styles: EnsureStylesResult = {
    dateARefStyle: null,
    issueDateStyle: null,
    eurStyle: null,
    usdStyle: null,
  };

  const stylesEntry = getZipEntryCaseInsensitive(zip, "xl/styles.xml");
  if (stylesEntry) {
    const stylesXml = await stylesEntry.async("string");
    const ensured = ensureXmlStylesForAppend(stylesXml);
    if (ensured.updatedXml !== stylesXml) {
      zip.file(stylesEntry.name, ensured.updatedXml);
    }
    styles = ensured.styles;
  }

  const addedIssueDateColumn = summary.hasHeaderRow && summary.headerInfo.willAddIssueDateColumn;
  const issueDateColNumber = addedIssueDateColumn
    ? Math.max(summary.headerInfo.headerCount, EXCEL_COLUMNS.length - 1) + 1
    : summary.headerInfo.issueDateColumnNumber;
  const issueDateColLetter = excelColumnNumberToLetter(issueDateColNumber);

  // Če v 1. vrstici manjka glava DATUM DOKUMENTA, jo varno pripni kot zadnji stolpec (ničesar ne zamakne!)
  if (addedIssueDateColumn) {
    const headerCellXml = `<c r="${issueDateColLetter}1" t="inlineStr"><is><t>${escapeXmlText(DOCUMENT_DATE_COLUMN_HEADER)}</t></is></c>`;
    const row1Match = /(<row\b[^>]*\br="1"[^>]*>)([\s\S]*?)(<\/row>)/.exec(sheetXml);
    if (row1Match) {
      sheetXml = sheetXml.replace(
        row1Match[0],
        `${row1Match[1]}${row1Match[2]}${headerCellXml}${row1Match[3]}`
      );
    }
  }

  const colByKey = buildColumnMapForXmlAppend(
    summary.headerMap,
    summary.hasHeaderRow,
    issueDateColNumber
  );

  let maxColNumber = Math.max(
    summary.headerInfo.headerCount,
    issueDateColNumber,
    EXCEL_COLUMNS.length
  );
  for (const colNum of colByKey.values()) {
    if (colNum > maxColNumber) maxColNumber = colNum;
  }

  const startRow = Math.max(summary.lastRowNumber, summary.hasHeaderRow ? 1 : 0) + 1;
  const rowXmlParts: string[] = [];

  documents.forEach((doc, index) => {
    const rowNumber = startRow + index;
    const values = buildDocumentRowValues(doc, filenameOptions);
    const cellEntries: Array<{ colNumber: number; xml: string }> = [];

    EXCEL_COLUMNS.forEach((col, idx) => {
      const colNumber = colByKey.get(col.key) ?? idx + 1;
      const cellRef = `${excelColumnNumberToLetter(colNumber)}${rowNumber}`;
      const val = values[idx];
      if (val === null || val === undefined || val === "") {
        return;
      }

      if (val instanceof Date) {
        const serial = dateToExcelSerial(val);
        const styleIdx =
          col.key === "datumA" ? styles.dateARefStyle : styles.issueDateStyle;
        const sAttr = styleIdx !== null ? ` s="${styleIdx}"` : "";
        cellEntries.push({
          colNumber,
          xml: `<c r="${cellRef}"${sAttr}><v>${serial}</v></c>`,
        });
        return;
      }

      if (typeof val === "number" && Number.isFinite(val)) {
        const isAmount =
          col.key === "neto" || col.key === "ddv" || col.key === "bruto";
        const styleIdx = isAmount
          ? doc.valuta === "USD"
            ? styles.usdStyle
            : styles.eurStyle
          : null;
        const sAttr = styleIdx !== null ? ` s="${styleIdx}"` : "";
        cellEntries.push({
          colNumber,
          xml: `<c r="${cellRef}"${sAttr}><v>${val}</v></c>`,
        });
        return;
      }

      const textVal = String(val);
      cellEntries.push({
        colNumber,
        xml: `<c r="${cellRef}" t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(textVal)}</t></is></c>`,
      });
    });

    // OOXML zahteva celice v vrstici urejene po naraščajočem stolpcu
    cellEntries.sort((a, b) => a.colNumber - b.colNumber);
    rowXmlParts.push(
      `<row r="${rowNumber}">${cellEntries.map((c) => c.xml).join("")}</row>`
    );
  });

  const rowsPayload = rowXmlParts.join("");
  if (sheetXml.includes("</sheetData>")) {
    const closeIdx = sheetXml.lastIndexOf("</sheetData>");
    sheetXml =
      sheetXml.slice(0, closeIdx) + rowsPayload + sheetXml.slice(closeIdx);
  } else if (/<sheetData\s*\/>/.test(sheetXml)) {
    sheetXml = sheetXml.replace(
      /<sheetData\s*\/>/,
      `<sheetData>${rowsPayload}</sheetData>`
    );
  } else {
    throw new Error("Ciljni delovni list nima veljavnega elementa <sheetData>.");
  }

  const newLastRow = Math.max(1, startRow + documents.length - 1);
  const maxColLetter = excelColumnNumberToLetter(maxColNumber);
  const newDimensionRef = `A1:${maxColLetter}${newLastRow}`;

  if (/<dimension\b[^>]*\/>/.test(sheetXml)) {
    sheetXml = sheetXml.replace(
      /<dimension\b[^>]*\/>/,
      `<dimension ref="${newDimensionRef}"/>`
    );
  }
  if (/<autoFilter\b[^>]*\bref="[^"]*"[^>]*\/>/.test(sheetXml)) {
    sheetXml = sheetXml.replace(
      /<autoFilter\b([^>]*?)\bref="[^"]*"([^>]*?)\/>/,
      `<autoFilter$1ref="${newDimensionRef}"$2/>`
    );
  }

  zip.file(sheetEntry.name, sheetXml);

  const outBytes = await zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  const today = new Date().toISOString().slice(0, 10);
  const stem = buildAsciiAttachmentStem(existingFileName);
  return {
    bytes: outBytes,
    outputFileName: `${stem}_posodobljeno_${today}.xlsx`,
    method: "jszip-xml",
    addedCount: documents.length,
    sheetName: summary.sheetName,
    issueDateColumnLetter: issueDateColLetter,
    addedIssueDateColumn,
  };
}

/**
 * Dopiše nove vrstice v obstoječi `.xlsx` neposredno v brskalniku (brez Vercel 4,5 MB omejitve).
 * 1. Primarni način: `exceljs` v brskalniku.
 * 2. Rezerva 1: čisti XML-append prek `jszip` (ne razbije velikih/kompleksnih datotek z grafi ali formulami).
 * 3. Rezerva 2: ločena `.xlsx` datoteka samo z novimi vrsticami in pravilnimi nadaljevalnimi ID-ji.
 */
export async function appendRowsToExistingExcelInBrowser(
  params: AppendExistingExcelParams
): Promise<AppendExistingExcelResult> {
  const { existingBytes, existingFileName, documents, filenameOptions, preferredSheetName } =
    params;

  const today = new Date().toISOString().slice(0, 10);
  const stem = buildAsciiAttachmentStem(existingFileName);
  const outputFileName = `${stem}_posodobljeno_${today}.xlsx`;

  const validation = validateXlsxBuffer(existingBytes, existingFileName);
  if (!validation.valid) {
    throw new Error(validation.error || "Neveljavna obstoječa Excel datoteka.");
  }

  // Najprej preveri varnostne omejitve ZIP arhiva (z velikodušno OOXML mejo za do 50 MB datoteke)
  await inspectZipArchiveLimits(existingBytes, OOXML_ZIP_GUARD_OPTIONS);

  // 1. Primarni način: ExcelJS
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(toArrayBuffer(existingBytes));
    const sheet =
      (preferredSheetName
        ? workbook.worksheets.find((ws) => ws.name === preferredSheetName)
        : undefined) ??
      workbook.worksheets.find(
        (ws) => normalizeHeaderLabel(ws.name) === "evidenca dokumentov"
      ) ??
      workbook.worksheets.find((ws) => normalizeHeaderLabel(ws.name) === "list1") ??
      workbook.worksheets[0];

    if (!sheet) {
      throw new Error("Obstoječa Excel datoteka ne vsebuje delovnega lista.");
    }

    const hasHeaderRow = detectHeaderRowInSheet(sheet);
    const lastRowNumber = findLastDataRowNumber(sheet);
    const issueInfo = inspectIssueDateColumn(sheet, hasHeaderRow);

    let issueDateColNumber = issueInfo.targetColumnNumber;
    let addedIssueDateColumn = false;
    let maxColNumber = Math.max(issueInfo.headerCount, EXCEL_COLUMNS.length);

    if (hasHeaderRow && issueInfo.willAddColumn && lastRowNumber > LARGE_SHEET_NO_SHIFT_ROW_THRESHOLD) {
      // Na zelo velikih listih (> 2.500 vrstic) dodaj DATUM DOKUMENTA kot zadnji stolpec brez premikanja celic
      issueDateColNumber = Math.max(issueInfo.headerCount, EXCEL_COLUMNS.length - 1) + 1;
      const headerRow = sheet.getRow(1);
      const newHeaderCell = headerRow.getCell(issueDateColNumber);
      newHeaderCell.value = DOCUMENT_DATE_COLUMN_HEADER;
      newHeaderCell.font = {
        name: "Calibri",
        size: 11,
        bold: true,
        color: { argb: "FFFFFFFF" },
      };
      newHeaderCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF0F766E" },
      };
      newHeaderCell.alignment = { vertical: "middle", horizontal: "center" };
      const col = sheet.getColumn(issueDateColNumber);
      if (!col.width || col.width < DOCUMENT_DATE_COLUMN_WIDTH) {
        col.width = DOCUMENT_DATE_COLUMN_WIDTH;
      }
      headerRow.commit();
      addedIssueDateColumn = true;
      maxColNumber = Math.max(maxColNumber, issueDateColNumber);
    } else {
      const ensured = ensureIssueDateColumnInSheet(sheet, hasHeaderRow);
      issueDateColNumber = ensured.columnNumber;
      addedIssueDateColumn = ensured.added;
      maxColNumber = ensured.maxColNumber;
    }

    const templateRow = lastRowNumber > 1 ? sheet.getRow(lastRowNumber) : null;
    const issueDateTemplateCell = templateRow
      ? templateRow.getCell(issueDateColNumber)
      : null;

    documents.forEach((doc, index) => {
      const targetRow = sheet.getRow(lastRowNumber + 1 + index);
      const headerCount = hasHeaderRow
        ? findLastHeaderColumnNumber(sheet.getRow(1))
        : EXCEL_COLUMNS.length;
      styleDataRow(
        targetRow,
        index % 2 === 1,
        false,
        templateRow,
        doc.valuta,
        issueDateColNumber,
        Math.max(headerCount, maxColNumber)
      );
      writeDocumentRowToSheet(
        sheet,
        targetRow,
        doc,
        filenameOptions,
        hasHeaderRow,
        issueDateColNumber,
        issueDateTemplateCell
      );
      targetRow.commit();
    });

    ensureExcelColumnWidths(sheet);
    const updatedLastRow = Math.max(1, findLastDataRowNumber(sheet));
    sheet.autoFilter = `A1:${excelColumnNumberToLetter(maxColNumber)}${updatedLastRow}`;

    const outBuffer = await workbook.xlsx.writeBuffer();
    return {
      bytes: new Uint8Array(outBuffer),
      outputFileName,
      method: "exceljs",
      addedCount: documents.length,
      sheetName: sheet.name,
      issueDateColumnLetter: excelColumnNumberToLetter(issueDateColNumber),
      addedIssueDateColumn,
    };
  } catch (excelJsErr) {
    console.warn(
      "[client-excel] ExcelJS dopisovanje ni uspelo, preklapljam na jszip XML-append:",
      excelJsErr
    );
  }

  // 2. Rezervni način 1: čisti XML-append prek jszip
  try {
    return await appendRowsToExcelViaJsZipXml(params);
  } catch (xmlErr) {
    console.error("[client-excel] jszip XML-append ni uspel:", xmlErr);
  }

  // 3. Rezervni način 2: samostojen Excel samo z novimi vrsticami (da delo ni nikoli izgubljeno)
  const fallbackWb = buildExcelWorkbook(documents, filenameOptions);
  const fallbackBuffer = await fallbackWb.xlsx.writeBuffer();
  return {
    bytes: new Uint8Array(fallbackBuffer),
    outputFileName: `${stem}_nove_vrstice_${today}.xlsx`,
    method: "standalone-fallback",
    addedCount: documents.length,
    sheetName: "Evidenca dokumentov",
    issueDateColumnLetter: excelColumnNumberToLetter(DOCUMENT_DATE_COLUMN_NUMBER),
    addedIssueDateColumn: false,
    warning:
      "V obstoječo Excel datoteko zaradi njene kompleksne strukture ni bilo mogoče neposredno dopisati vrstic. Prenesli smo ločeno datoteko samo z novimi vrsticami in pravilnimi nadaljevalnimi ID-ji.",
  };
}
