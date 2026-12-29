import ExcelJS from "exceljs";
import JSZip from "jszip";
import {
  excelColumnNumberToLetter,
  sanitizeExcelCellText,
  unwrapExcelCellPrimitive,
} from "@/lib/excel-export";
import {
  buildTerminskiPlanDuplicateKey,
  normalizeIgorDate,
  normalizeIgorOpis,
  normalizeIgorTime,
  normalizeTerminskiPlanStatus,
  normalizeTerminskiPlanTip,
  sortTerminskiPlanItems,
  TERMINSKI_PLAN_DATE_NUM_FMT,
  TERMINSKI_PLAN_SHEET_NAME,
  TERMINSKI_PLAN_TIME_NUM_FMT,
  type TerminskiPlanExportLayout,
  type TerminskiPlanItem,
} from "@/lib/excel-terminski-plan";
import {
  cleanPovzetekNaloge,
  slovenianDateToUtcDate,
} from "@/lib/schemas/document";
import {
  OOXML_ZIP_GUARD_OPTIONS,
  PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE,
  validateXlsxBuffer,
} from "@/lib/security/xlsx-validator";
import { inspectZipArchiveLimits, ZipLimitError } from "@/lib/security/zip-guard";

const EXCEL_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86_400_000;
const MIN_VALID_SERIAL_2000 = 36_526; // 2000-01-01
const MAX_VALID_SERIAL_2099 = 73_050; // 2099-12-31

export interface ExistingTerminskiPlanRowEntry {
  rowNumber: number;
  opis: string;
  datum: string;
  ura: string;
  duplicateKey: string;
}

export interface ExistingTerminskiPlanMeta {
  fileName: string;
  fileSizeBytes: number;
  sheetName: string;
  sheetNames: string[];
  frozenRowCount: number;
  protectedTopRows: number;
  dataStartRow: number;
  lastDataRow: number;
  existingRowCount: number;
  lastDate: string;
  existingEntries: ExistingTerminskiPlanRowEntry[];
  duplicateKeys: string[];
}

export interface AppendExistingTerminskiPlanParams {
  existingBytes: Uint8Array;
  existingFileName: string;
  items: readonly TerminskiPlanItem[];
  layout?: TerminskiPlanExportLayout;
  sortUnderHeader?: boolean;
  skipDuplicates?: boolean;
  preferredSheetName?: string;
}

export interface AppendExistingTerminskiPlanResult {
  bytes: Uint8Array;
  outputFileName: string;
  method: "exceljs" | "jszip-xml";
  addedCount: number;
  skippedDuplicatesCount: number;
  sheetName: string;
  protectedTopRows: number;
  dataStartRow: number;
  newLastRow: number;
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

function buildUpdatedTerminskiPlanFileName(fileName: string): string {
  const withoutExt = fileName.replace(/\.xlsx$/i, "").trim();
  const safeStem = withoutExt
    .replace(/[\/\\:*?"<>|]+/g, "_")
    .replace(/\s+/g, "_")
    .replace(/^_+|_+$/g, "");
  const today = new Date().toISOString().slice(0, 10);
  return `${safeStem || "Terminski_plan"}_posodobljen_${today}.xlsx`;
}

function normalizeHeaderToken(value: unknown): string {
  if (value === null || value === undefined) return "";
  return String(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

const KNOWN_OPIS_HEADERS = new Set([
  "opis",
  "opis zadeva",
  "zadeva",
  "naloga",
  "3 besede naloga",
]);

function isHeaderRowCandidate(colAText: string, colBText: string): boolean {
  const normA = normalizeHeaderToken(colAText);
  const normB = normalizeHeaderToken(colBText);
  if (KNOWN_OPIS_HEADERS.has(normA)) return true;
  if (normB === "datum" || normB === "rok" || normB === "rok termin") {
    return true;
  }
  return false;
}

function excelSerialToIgorDate(serial: number): string {
  if (!Number.isFinite(serial)) return "";
  const wholeDays = Math.floor(serial + 1e-6);
  if (wholeDays < MIN_VALID_SERIAL_2000 || wholeDays > MAX_VALID_SERIAL_2099) {
    return "";
  }
  const utc = new Date(EXCEL_EPOCH_UTC_MS + wholeDays * MS_PER_DAY);
  const dd = String(utc.getUTCDate()).padStart(2, "0");
  const mm = String(utc.getUTCMonth() + 1).padStart(2, "0");
  const yyyy = utc.getUTCFullYear();
  return normalizeIgorDate(`${dd}.${mm}.${yyyy}`);
}

function dateToExcelSerial(date: Date): number {
  const utcDayMs = Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth(),
    date.getUTCDate()
  );
  return Math.round((utcDayMs - EXCEL_EPOCH_UTC_MS) / MS_PER_DAY);
}

function parseCellDateValue(cell: ExcelJS.Cell): string {
  const raw = unwrapExcelCellPrimitive(cell.value);
  if (raw === null || raw === undefined) return "";
  if (raw instanceof Date) {
    if (Number.isNaN(raw.getTime())) return "";
    const dd = String(raw.getUTCDate()).padStart(2, "0");
    const mm = String(raw.getUTCMonth() + 1).padStart(2, "0");
    const yyyy = raw.getUTCFullYear();
    return normalizeIgorDate(`${dd}.${mm}.${yyyy}`);
  }
  if (typeof raw === "number") {
    return excelSerialToIgorDate(raw);
  }
  if (typeof raw === "string") {
    const trimmed = raw.trim();
    if (!trimmed) return "";
    const byStr = normalizeIgorDate(trimmed);
    if (byStr) return byStr;
    if (/^\d{5}(?:\.\d+)?$/.test(trimmed)) {
      return excelSerialToIgorDate(Number(trimmed));
    }
  }
  return "";
}

function parseCellTimeValue(cell: ExcelJS.Cell): string {
  const raw = unwrapExcelCellPrimitive(cell.value);
  if (raw === null || raw === undefined) return "";
  if (typeof raw === "string") {
    return normalizeIgorTime(raw);
  }
  if (raw instanceof Date) {
    if (Number.isNaN(raw.getTime())) return "";
    const hh = String(raw.getUTCHours()).padStart(2, "0");
    const mm = String(raw.getUTCMinutes()).padStart(2, "0");
    return normalizeIgorTime(`${hh}.${mm}`);
  }
  if (typeof raw === "number" && Number.isFinite(raw)) {
    const fmt = typeof cell.numFmt === "string" ? cell.numFmt : "";
    if (raw >= 0 && raw < 1 && /[hms]/i.test(fmt)) {
      const totalMinutes = Math.round(raw * 24 * 60);
      const hh = Math.floor(totalMinutes / 60) % 24;
      const mm = totalMinutes % 60;
      return normalizeIgorTime(`${hh}.${String(mm).padStart(2, "0")}`);
    }
    if (raw >= 0 && raw < 24) {
      return normalizeIgorTime(raw.toFixed(2));
    }
  }
  return "";
}

function parseCellTextValue(cell: ExcelJS.Cell): string {
  const raw = unwrapExcelCellPrimitive(cell.value);
  if (raw === null || raw === undefined) return "";
  if (raw instanceof Date) return parseCellDateValue(cell);
  return String(raw).trim();
}

function getWorksheetFrozenRowCount(sheet: ExcelJS.Worksheet): number {
  if (!Array.isArray(sheet.views)) return 0;
  let maxFrozen = 0;
  for (const view of sheet.views) {
    if (
      view.state === "frozen" &&
      typeof view.ySplit === "number" &&
      Number.isInteger(view.ySplit) &&
      view.ySplit > maxFrozen
    ) {
      maxFrozen = view.ySplit;
    }
  }
  return maxFrozen;
}

function hasEncryptionEntryInZip(zip: JSZip): boolean {
  for (const key of Object.keys(zip.files)) {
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

function selectTargetWorksheet(
  workbook: ExcelJS.Workbook,
  preferredSheetName?: string
): ExcelJS.Worksheet {
  if (preferredSheetName) {
    const exact = workbook.worksheets.find(
      (ws) => ws.name === preferredSheetName
    );
    if (exact) return exact;
  }
  const byTerminski = workbook.worksheets.find(
    (ws) => normalizeHeaderToken(ws.name) === normalizeHeaderToken(TERMINSKI_PLAN_SHEET_NAME)
  );
  if (byTerminski) return byTerminski;
  const firstVisible = workbook.worksheets.find(
    (ws) => ws.state !== "hidden" && ws.state !== "veryHidden"
  );
  const chosen = firstVisible ?? workbook.worksheets[0];
  if (!chosen) {
    throw new Error(
      "Naložena Excel datoteka ne vsebuje nobenega delovnega lista."
    );
  }
  return chosen;
}

function analyzeWorksheetStructure(sheet: ExcelJS.Worksheet): {
  frozenRowCount: number;
  protectedTopRows: number;
  dataStartRow: number;
  lastDataRow: number;
  existingEntries: ExistingTerminskiPlanRowEntry[];
  lastDate: string;
} {
  const frozenRowCount = getWorksheetFrozenRowCount(sheet);
  const minCandidateRow = Math.max(1, frozenRowCount + 1);
  const maxRow = Math.max(sheet.rowCount, frozenRowCount);

  let detectedStartRow: number | null = null;
  let lastDataRow = 0;
  const entries: ExistingTerminskiPlanRowEntry[] = [];
  let maxDateMs = -Infinity;
  let lastDate = "";

  for (let r = minCandidateRow; r <= maxRow; r += 1) {
    const row = sheet.getRow(r);
    const colAText = parseCellTextValue(row.getCell(1));
    const colBRawText = parseCellTextValue(row.getCell(2));
    const colBDate = parseCellDateValue(row.getCell(2));
    const colCTime = parseCellTimeValue(row.getCell(3));

    if (!colAText && !colBDate && !colCTime) {
      continue;
    }

    if (detectedStartRow === null && isHeaderRowCandidate(colAText, colBRawText)) {
      continue;
    }

    if (detectedStartRow === null) {
      // Prvi blok pod zamrznjeno glavo: vrstica z opisom v A in veljavnim datumom v B
      // (ali kakršnakoli podatkovna vrstica pod zamrznjeno glavo, če datuma še ni)
      if (colAText && (colBDate || frozenRowCount > 0)) {
        detectedStartRow = r;
      } else {
        continue;
      }
    }

    lastDataRow = r;
    const cleanOpis = normalizeIgorOpis(colAText);
    const duplicateKey = buildTerminskiPlanDuplicateKey({
      opis: cleanOpis,
      datum: colBDate,
      ura: colCTime,
    });
    entries.push({
      rowNumber: r,
      opis: cleanOpis,
      datum: colBDate,
      ura: colCTime,
      duplicateKey,
    });

    if (colBDate) {
      const utc = slovenianDateToUtcDate(colBDate);
      if (utc && utc.getTime() >= maxDateMs) {
        maxDateMs = utc.getTime();
        lastDate = colBDate;
      }
    }
  }

  if (detectedStartRow === null) {
    // Če pod zamrznjeno glavo (ali naslovno vrstico 1) še ni nobene vrstice
    let fallbackStart = Math.max(1, frozenRowCount + 1);
    if (maxRow >= fallbackStart) {
      const rowAtFallback = sheet.getRow(fallbackStart);
      const aText = parseCellTextValue(rowAtFallback.getCell(1));
      const bText = parseCellTextValue(rowAtFallback.getCell(2));
      if (isHeaderRowCandidate(aText, bText)) {
        fallbackStart += 1;
      } else if (aText || bText) {
        fallbackStart = maxRow + 1;
      }
    }
    return {
      frozenRowCount,
      protectedTopRows: fallbackStart - 1,
      dataStartRow: fallbackStart,
      lastDataRow: fallbackStart - 1,
      existingEntries: [],
      lastDate: "",
    };
  }

  return {
    frozenRowCount,
    protectedTopRows: detectedStartRow - 1,
    dataStartRow: detectedStartRow,
    lastDataRow: Math.max(lastDataRow, detectedStartRow - 1),
    existingEntries: entries,
    lastDate,
  };
}

function classifyTerminskiExcelError(err: unknown, fallback: string): Error {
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
 * Preveri in analizira Igorjev obstoječi Terminski plan `.xlsx` (do 50 MB) neposredno v brskalniku.
 * Zazna zamrznjene zgornje fiksne vrstice (npr. vrstice 1–7: Elektro / Petrol - plin / Odpadki / Kanalizacija),
 * obstoječe vrstice terminskega plana, zadnji datum ter ključe za zaznavo dvojnikov.
 */
export async function inspectExistingTerminskiPlanExcel(
  input: File | Uint8Array,
  explicitFileName?: string,
  preferredSheetName?: string
): Promise<ExistingTerminskiPlanMeta> {
  const bytes: Uint8Array =
    typeof File !== "undefined" && input instanceof File
      ? new Uint8Array(await input.arrayBuffer())
      : (input as Uint8Array);
  const fileName =
    explicitFileName ||
    (typeof File !== "undefined" && input instanceof File
      ? input.name
      : "Terminski_plan.xlsx");

  const validation = validateXlsxBuffer(bytes, fileName);
  if (!validation.valid) {
    throw new Error(validation.error || "Neveljavna Excel datoteka.");
  }

  let zip: JSZip;
  try {
    zip = await inspectZipArchiveLimits(bytes, OOXML_ZIP_GUARD_OPTIONS);
  } catch (err) {
    throw classifyTerminskiExcelError(
      err,
      "Excel datoteke ni bilo mogoče odpreti kot veljavnega .xlsx arhiva."
    );
  }

  if (hasEncryptionEntryInZip(zip)) {
    throw new Error(PASSWORD_PROTECTED_XLSX_ERROR_MESSAGE);
  }

  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(toArrayBuffer(bytes));
    const sheet = selectTargetWorksheet(workbook, preferredSheetName);
    const analyzed = analyzeWorksheetStructure(sheet);
    const duplicateKeySet = new Set(
      analyzed.existingEntries.map((e) => e.duplicateKey)
    );

    return {
      fileName,
      fileSizeBytes: bytes.byteLength,
      sheetName: sheet.name,
      sheetNames: workbook.worksheets.map((ws) => ws.name),
      frozenRowCount: analyzed.frozenRowCount,
      protectedTopRows: analyzed.protectedTopRows,
      dataStartRow: analyzed.dataStartRow,
      lastDataRow: analyzed.lastDataRow,
      existingRowCount: analyzed.existingEntries.length,
      lastDate: analyzed.lastDate,
      existingEntries: analyzed.existingEntries,
      duplicateKeys: Array.from(duplicateKeySet),
    };
  } catch (err) {
    throw classifyTerminskiExcelError(
      err,
      "Obstoječega Terminskega plana (.xlsx) ni bilo mogoče prebrati."
    );
  }
}

interface CapturedRowStyle {
  height?: number;
  cells: Map<
    number,
    {
      font?: Partial<ExcelJS.Font>;
      border?: Partial<ExcelJS.Borders>;
      fill?: ExcelJS.Fill;
      alignment?: Partial<ExcelJS.Alignment>;
      numFmt?: string;
    }
  >;
}

function captureTemplateRowStyle(
  row: ExcelJS.Row | null,
  maxCols: number
): CapturedRowStyle {
  const cells = new Map<
    number,
    {
      font?: Partial<ExcelJS.Font>;
      border?: Partial<ExcelJS.Borders>;
      fill?: ExcelJS.Fill;
      alignment?: Partial<ExcelJS.Alignment>;
      numFmt?: string;
    }
  >();
  if (!row) return { cells };

  for (let c = 1; c <= maxCols; c += 1) {
    const cell = row.getCell(c);
    cells.set(c, {
      font: cell.font ? { ...cell.font } : undefined,
      border: cell.border ? { ...cell.border } : undefined,
      fill: cell.fill ? { ...cell.fill } : undefined,
      alignment: cell.alignment ? { ...cell.alignment } : undefined,
      numFmt: typeof cell.numFmt === "string" ? cell.numFmt : undefined,
    });
  }
  return { height: row.height, cells };
}

function writeTerminskiRowCells(
  row: ExcelJS.Row,
  item: {
    opis: string;
    datum: string;
    ura: string;
    povzetek?: string;
    tip?: string;
    podjetje?: string;
    status?: string;
    sourceDocId?: number;
    sourceFilename?: string;
  },
  templateStyle: CapturedRowStyle,
  layout: TerminskiPlanExportLayout
): void {
  const isExtended = layout === "extended";
  const maxCols = isExtended ? 9 : 3;

  const cleanOpis = normalizeIgorOpis(item.opis);
  const cleanDatum = normalizeIgorDate(item.datum);
  const cleanUra = normalizeIgorTime(item.ura);
  const utcDate = cleanDatum ? slovenianDateToUtcDate(cleanDatum) : null;
  const safeUra = cleanUra ? sanitizeExcelCellText(cleanUra) : "";

  if (templateStyle.height) {
    row.height = templateStyle.height;
  }

  for (let col = 1; col <= maxCols; col += 1) {
    const cell = row.getCell(col);
    const tpl = templateStyle.cells.get(col) ?? templateStyle.cells.get(1);

    if (tpl?.font) {
      cell.font = { ...tpl.font };
    } else {
      cell.font = { name: "Calibri", size: 11 };
    }
    if (tpl?.border) {
      cell.border = { ...tpl.border };
    }

    if (col === 1) {
      cell.value = sanitizeExcelCellText(cleanOpis);
      cell.alignment = tpl?.alignment
        ? { ...tpl.alignment, horizontal: "left" }
        : { vertical: "middle", horizontal: "left" };
    } else if (col === 2) {
      cell.value = utcDate ?? "";
      const tplFmt = tpl?.numFmt ?? "";
      cell.numFmt =
        tplFmt && /[dmy]/i.test(tplFmt) && tplFmt !== "@"
          ? tplFmt
          : TERMINSKI_PLAN_DATE_NUM_FMT;
      cell.alignment = tpl?.alignment
        ? { ...tpl.alignment, horizontal: "right" }
        : { vertical: "middle", horizontal: "right" };
    } else if (col === 3) {
      // KRITIČNO: ura vedno kot ekspliciten tekst '@'
      cell.value = safeUra;
      cell.numFmt = TERMINSKI_PLAN_TIME_NUM_FMT;
      cell.alignment = tpl?.alignment
        ? { ...tpl.alignment, horizontal: "left" }
        : { vertical: "middle", horizontal: "left" };
    } else if (isExtended) {
      if (col === 4) {
        cell.value = sanitizeExcelCellText(
          cleanPovzetekNaloge(item.povzetek || "", 240)
        );
        cell.alignment = {
          vertical: "middle",
          horizontal: "left",
          wrapText: true,
        };
      } else if (col === 5) {
        cell.value = sanitizeExcelCellText(
          normalizeTerminskiPlanTip(item.tip)
        );
      } else if (col === 6) {
        cell.value = sanitizeExcelCellText(item.podjetje || "");
      } else if (col === 7) {
        cell.value = sanitizeExcelCellText(
          normalizeTerminskiPlanStatus(item.status)
        );
      } else if (col === 8) {
        cell.value =
          item.sourceDocId && item.sourceDocId > 0 ? item.sourceDocId : "";
      } else if (col === 9) {
        cell.value = sanitizeExcelCellText(item.sourceFilename || "");
      }
    }
  }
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

function ensureXmlDateAndTextStyles(stylesXml: string): {
  updatedXml: string;
  dateStyleIndex: number | null;
  textStyleIndex: number | null;
} {
  try {
    const numFmtsMatch = /<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/.exec(stylesXml);
    let maxFmtId = 164;
    let dateFmtId: number | null = null;

    if (numFmtsMatch) {
      const inner = numFmtsMatch[1] ?? "";
      const regex = /<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g;
      let m: RegExpExecArray | null;
      while ((m = regex.exec(inner)) !== null) {
        const id = parseInt(m[1]!, 10);
        const code = m[2]!;
        if (id > maxFmtId) maxFmtId = id;
        if (code.toLowerCase() === TERMINSKI_PLAN_DATE_NUM_FMT) {
          dateFmtId = id;
        }
      }
    }

    let updated = stylesXml;
    if (dateFmtId === null) {
      dateFmtId = maxFmtId + 1;
      const entryXml = `<numFmt numFmtId="${dateFmtId}" formatCode="${TERMINSKI_PLAN_DATE_NUM_FMT}"/>`;
      if (numFmtsMatch) {
        const countMatch = /count="(\d+)"/.exec(numFmtsMatch[0]);
        const nextCount = (countMatch?.[1] ? parseInt(countMatch[1], 10) : 0) + 1;
        const injected = numFmtsMatch[0]
          .replace(/<numFmts\b[^>]*>/, `<numFmts count="${nextCount}">`)
          .replace("</numFmts>", `${entryXml}</numFmts>`);
        updated = updated.replace(numFmtsMatch[0], injected);
      } else {
        const styleOpen = /<styleSheet\b[^>]*>/.exec(updated);
        if (styleOpen) {
          updated =
            updated.slice(0, styleOpen.index + styleOpen[0].length) +
            `<numFmts count="1">${entryXml}</numFmts>` +
            updated.slice(styleOpen.index + styleOpen[0].length);
        }
      }
    }

    const cellXfsMatch = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(updated);
    if (!cellXfsMatch) {
      return { updatedXml: stylesXml, dateStyleIndex: null, textStyleIndex: null };
    }
    const xfInner = cellXfsMatch[1] ?? "";
    const xfCount = (xfInner.match(/<xf\b/g) ?? []).length;

    // numFmtId="49" je vgrajeni OOXML format '@' (Text)
    const dateXf = `<xf numFmtId="${dateFmtId}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>`;
    const textXf = `<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>`;

    const newCellXfs = cellXfsMatch[0]
      .replace(/<cellXfs\b[^>]*>/, `<cellXfs count="${xfCount + 2}">`)
      .replace("</cellXfs>", `${dateXf}${textXf}</cellXfs>`);
    updated = updated.replace(cellXfsMatch[0], newCellXfs);

    return {
      updatedXml: updated,
      dateStyleIndex: xfCount,
      textStyleIndex: xfCount + 1,
    };
  } catch {
    return { updatedXml: stylesXml, dateStyleIndex: null, textStyleIndex: null };
  }
}

async function appendTerminskiPlanViaJsZipXml(params: {
  existingBytes: Uint8Array;
  outputFileName: string;
  itemsToAppend: TerminskiPlanItem[];
  skippedDuplicatesCount: number;
  meta: ExistingTerminskiPlanMeta;
  layout: TerminskiPlanExportLayout;
}): Promise<AppendExistingTerminskiPlanResult> {
  const {
    existingBytes,
    outputFileName,
    itemsToAppend,
    skippedDuplicatesCount,
    meta,
    layout,
  } = params;

  const zip = await inspectZipArchiveLimits(existingBytes, OOXML_ZIP_GUARD_OPTIONS);
  const sheetEntry = zip.file("xl/worksheets/sheet1.xml") ??
    Object.values(zip.files).find(
      (f) => !f.dir && /^xl\/worksheets\/sheet\d+\.xml$/i.test(f.name)
    );
  if (!sheetEntry) {
    throw new Error("Ciljni delovni list v .xlsx arhivu ni najden.");
  }

  let dateStyleIndex: number | null = null;
  let textStyleIndex: number | null = null;
  const stylesEntry = zip.file("xl/styles.xml");
  if (stylesEntry) {
    const stylesXml = await stylesEntry.async("string");
    const ensured = ensureXmlDateAndTextStyles(stylesXml);
    if (ensured.updatedXml !== stylesXml) {
      zip.file(stylesEntry.name, ensured.updatedXml);
    }
    dateStyleIndex = ensured.dateStyleIndex;
    textStyleIndex = ensured.textStyleIndex;
  }

  let sheetXml = await sheetEntry.async("string");
  const startRow = Math.max(meta.lastDataRow + 1, meta.dataStartRow);
  const isExtended = layout === "extended";
  const rowXmlList: string[] = [];

  itemsToAppend.forEach((item, idx) => {
    const r = startRow + idx;
    const cleanOpis = sanitizeExcelCellText(normalizeIgorOpis(item.opis));
    const cleanDatum = normalizeIgorDate(item.datum);
    const utcDate = cleanDatum ? slovenianDateToUtcDate(cleanDatum) : null;
    const cleanUra = normalizeIgorTime(item.ura);
    const safeUra = cleanUra ? sanitizeExcelCellText(cleanUra) : "";

    const cells: string[] = [];
    if (cleanOpis) {
      cells.push(
        `<c r="A${r}" t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(cleanOpis)}</t></is></c>`
      );
    }
    if (utcDate) {
      const serial = dateToExcelSerial(utcDate);
      const sAttr = dateStyleIndex !== null ? ` s="${dateStyleIndex}"` : "";
      cells.push(`<c r="B${r}"${sAttr}><v>${serial}</v></c>`);
    }
    if (safeUra) {
      const sAttr = textStyleIndex !== null ? ` s="${textStyleIndex}"` : "";
      cells.push(
        `<c r="C${r}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(safeUra)}</t></is></c>`
      );
    }
    if (isExtended) {
      const pov = sanitizeExcelCellText(
        cleanPovzetekNaloge(item.povzetek || "", 240)
      );
      if (pov) {
        cells.push(
          `<c r="D${r}" t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(pov)}</t></is></c>`
        );
      }
      const tip = sanitizeExcelCellText(normalizeTerminskiPlanTip(item.tip));
      cells.push(
        `<c r="E${r}" t="inlineStr"><is><t>${escapeXmlText(tip)}</t></is></c>`
      );
      if (item.podjetje) {
        cells.push(
          `<c r="F${r}" t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(sanitizeExcelCellText(item.podjetje))}</t></is></c>`
        );
      }
      const st = sanitizeExcelCellText(
        normalizeTerminskiPlanStatus(item.status)
      );
      cells.push(
        `<c r="G${r}" t="inlineStr"><is><t>${escapeXmlText(st)}</t></is></c>`
      );
      if (item.sourceDocId > 0) {
        cells.push(`<c r="H${r}"><v>${item.sourceDocId}</v></c>`);
      }
      if (item.sourceFilename) {
        cells.push(
          `<c r="I${r}" t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(sanitizeExcelCellText(item.sourceFilename))}</t></is></c>`
        );
      }
    }

    rowXmlList.push(`<row r="${r}">${cells.join("")}</row>`);
  });

  const payload = rowXmlList.join("");
  if (sheetXml.includes("</sheetData>")) {
    const closeIdx = sheetXml.lastIndexOf("</sheetData>");
    sheetXml =
      sheetXml.slice(0, closeIdx) + payload + sheetXml.slice(closeIdx);
  } else if (/<sheetData\s*\/>/.test(sheetXml)) {
    sheetXml = sheetXml.replace(
      /<sheetData\s*\/>/,
      `<sheetData>${payload}</sheetData>`
    );
  }

  const newLastRow =
    itemsToAppend.length > 0 ? startRow + itemsToAppend.length - 1 : meta.lastDataRow;
  zip.file(sheetEntry.name, sheetXml);

  const outBytes = await zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  return {
    bytes: outBytes,
    outputFileName,
    method: "jszip-xml",
    addedCount: itemsToAppend.length,
    skippedDuplicatesCount,
    sheetName: meta.sheetName,
    protectedTopRows: meta.protectedTopRows,
    dataStartRow: meta.dataStartRow,
    newLastRow,
  };
}

/**
 * Varno dopiše nove vrstice v Igorjev obstoječi Terminski plan `.xlsx` v brskalniku:
 * - Zgornje fiksne vrstice (`1..dataStartRow - 1`, vključno z zamrznjeno glavo `ySplit`) ostanejo 100 % nedotaknjene!
 * - Zazna in preskoči dvojnike po ključu `(normalizedAlphanumeric(opis), datum, ura)` (če je `skipDuplicates !== false`).
 * - Kopira pisavo, velikost in obrobo zadnje vrstice, zapiše pravi UTC Excel datum v `B` in tekstovno uro (`@`) v `C`.
 * - V kompaktnem načinu (`layout: "compact"`, privzeto pri dopisovanju) NE piše ničesar v stolpce `D+`!
 * - Če je `sortUnderHeader: true`, kronološko razvrsti IZKLJUČNO podatkovni blok od `dataStartRow` navzdol.
 */
export async function appendItemsToExistingTerminskiPlanExcel(
  params: AppendExistingTerminskiPlanParams
): Promise<AppendExistingTerminskiPlanResult> {
  const {
    existingBytes,
    existingFileName,
    items,
    layout = "compact",
    sortUnderHeader = false,
    skipDuplicates = true,
    preferredSheetName,
  } = params;

  const meta = await inspectExistingTerminskiPlanExcel(
    existingBytes,
    existingFileName,
    preferredSheetName
  );
  const outputFileName = buildUpdatedTerminskiPlanFileName(existingFileName);

  const existingKeys = new Set(meta.duplicateKeys);
  const itemsToAppend: TerminskiPlanItem[] = [];
  let skippedDuplicatesCount = 0;

  for (const item of items) {
    const key = buildTerminskiPlanDuplicateKey(item);
    if (skipDuplicates && existingKeys.has(key)) {
      skippedDuplicatesCount += 1;
      continue;
    }
    existingKeys.add(key);
    itemsToAppend.push(item);
  }

  // 1. Primarni način: ExcelJS
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(toArrayBuffer(existingBytes));
    const sheet = selectTargetWorksheet(workbook, preferredSheetName);
    const maxCols = layout === "extended" ? 9 : 3;

    const templateRow =
      meta.lastDataRow >= meta.dataStartRow
        ? sheet.getRow(meta.lastDataRow)
        : null;
    const templateStyle = captureTemplateRowStyle(templateRow, maxCols);

    if (!sortUnderHeader) {
      const startRow = Math.max(meta.lastDataRow + 1, meta.dataStartRow);
      itemsToAppend.forEach((item, index) => {
        const targetRow = sheet.getRow(startRow + index);
        writeTerminskiRowCells(targetRow, item, templateStyle, layout);
        targetRow.commit();
      });

      const newLastRow =
        itemsToAppend.length > 0
          ? startRow + itemsToAppend.length - 1
          : meta.lastDataRow;
      const outBuffer = await workbook.xlsx.writeBuffer();
      return {
        bytes: new Uint8Array(outBuffer),
        outputFileName,
        method: "exceljs",
        addedCount: itemsToAppend.length,
        skippedDuplicatesCount,
        sheetName: sheet.name,
        protectedTopRows: meta.protectedTopRows,
        dataStartRow: meta.dataStartRow,
        newLastRow,
      };
    }

    // Varno razvrščanje IZKLJUČNO podatkovnega bloka [dataStartRow..end], vrstice 1..protectedTopRows so 100 % nedotaknjene!
    interface SortableBlockRow {
      opis: string;
      datum: string;
      ura: string;
      extraCells: Map<number, ExcelJS.CellValue>;
      isNew: boolean;
      newItem?: TerminskiPlanItem;
    }

    const maxExistingCol = Math.max(
      maxCols,
      sheet.columnCount || 3
    );
    const blockRows: SortableBlockRow[] = [];

    for (let r = meta.dataStartRow; r <= meta.lastDataRow; r += 1) {
      const row = sheet.getRow(r);
      const aText = parseCellTextValue(row.getCell(1));
      const bDate = parseCellDateValue(row.getCell(2));
      const cTime = parseCellTimeValue(row.getCell(3));
      if (!aText && !bDate && !cTime) continue;

      const extraCells = new Map<number, ExcelJS.CellValue>();
      for (let c = 4; c <= maxExistingCol; c += 1) {
        extraCells.set(c, row.getCell(c).value);
      }

      blockRows.push({
        opis: normalizeIgorOpis(aText) || aText,
        datum: bDate,
        ura: cTime,
        extraCells,
        isNew: false,
      });
    }

    for (const item of itemsToAppend) {
      blockRows.push({
        opis: normalizeIgorOpis(item.opis),
        datum: normalizeIgorDate(item.datum),
        ura: normalizeIgorTime(item.ura),
        extraCells: new Map(),
        isNew: true,
        newItem: item,
      });
    }

    const sortedBlock = sortTerminskiPlanItems(blockRows);
    const totalRowsToWrite = Math.max(
      sortedBlock.length,
      meta.lastDataRow - meta.dataStartRow + 1
    );

    for (let idx = 0; idx < totalRowsToWrite; idx += 1) {
      const rowNumber = meta.dataStartRow + idx;
      const targetRow = sheet.getRow(rowNumber);
      const entry = sortedBlock[idx];

      if (!entry) {
        for (let c = 1; c <= maxExistingCol; c += 1) {
          targetRow.getCell(c).value = null;
        }
        targetRow.commit();
        continue;
      }

      if (entry.isNew && entry.newItem) {
        for (let c = 4; c <= maxExistingCol; c += 1) {
          targetRow.getCell(c).value = null;
        }
        writeTerminskiRowCells(targetRow, entry.newItem, templateStyle, layout);
      } else {
        writeTerminskiRowCells(
          targetRow,
          { opis: entry.opis, datum: entry.datum, ura: entry.ura },
          templateStyle,
          "compact"
        );
        for (let c = 4; c <= maxExistingCol; c += 1) {
          targetRow.getCell(c).value = entry.extraCells.get(c) ?? null;
        }
      }
      targetRow.commit();
    }

    const newLastRow =
      sortedBlock.length > 0
        ? meta.dataStartRow + sortedBlock.length - 1
        : meta.lastDataRow;
    const outBuffer = await workbook.xlsx.writeBuffer();
    return {
      bytes: new Uint8Array(outBuffer),
      outputFileName,
      method: "exceljs",
      addedCount: itemsToAppend.length,
      skippedDuplicatesCount,
      sheetName: sheet.name,
      protectedTopRows: meta.protectedTopRows,
      dataStartRow: meta.dataStartRow,
      newLastRow,
    };
  } catch (excelErr) {
    console.warn(
      "[terminski-plan-excel] ExcelJS dopisovanje ni uspelo, preklapljam na jszip XML-append:",
      excelErr
    );
    return appendTerminskiPlanViaJsZipXml({
      existingBytes,
      outputFileName,
      itemsToAppend,
      skippedDuplicatesCount,
      meta,
      layout,
    });
  }
}
