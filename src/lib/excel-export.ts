import ExcelJS from "exceljs";
import {
  computeDatumA,
  computeMesecObracuna,
  generateDocumentFilename,
  normalizeCurrencyCode,
  slovenianDateToUtcDate,
  type DocumentMetadata,
  type FilenameRenderOptions,
  type ValutaDokumenta,
} from "@/lib/schemas/document";

export const EXCEL_EUR_NUM_FMT = "#,##0.00 €";
export const EXCEL_USD_NUM_FMT = "#,##0.00 $";
export const DOCUMENT_DATE_COLUMN_HEADER = "DATUM DOKUMENTA";
export const DOCUMENT_DATE_COLUMN_WIDTH = 17;
export const DOCUMENT_DATE_NUM_FMT = "dd.mm.yyyy";

export function excelColumnNumberToLetter(colNumber: number): string {
  let num = Math.max(1, Math.floor(colNumber));
  let result = "";
  while (num > 0) {
    const rem = (num - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    num = Math.floor((num - 1) / 26);
  }
  return result;
}

export function unwrapExcelCellPrimitive(value: ExcelJS.CellValue): unknown {
  if (value === null || value === undefined) return null;
  if (typeof value === "object") {
    if ("result" in value) {
      return (value as { result?: unknown }).result ?? null;
    }
    if (
      "richText" in value &&
      Array.isArray((value as { richText?: unknown[] }).richText)
    ) {
      return (value as { richText: Array<{ text?: string }> }).richText
        .map((part) => part.text ?? "")
        .join("");
    }
    if ("text" in value) {
      return (value as { text?: unknown }).text ?? null;
    }
  }
  return value;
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

const ISSUE_DATE_HEADER_PATTERNS = new Set([
  "datum izdaje",
  "datum izdaje dokumenta",
  "datum izdaje racuna",
  "datum izdaje fakture",
  "datum dokumenta",
  "datum dok",
  "datum izd",
  "datum izdanega dokumenta",
  "datum izdanega dok",
  "datum izdanega racuna",
  "datum racuna",
  "datum fakture",
  "issue date",
  "invoice date",
  "document date",
  "date of issue",
]);

export function isIssueDateHeader(headerValue: unknown): boolean {
  const normalized = normalizeHeaderLabel(headerValue);
  return Boolean(normalized) && ISSUE_DATE_HEADER_PATTERNS.has(normalized);
}

export function isExcelRowNonEmpty(row: ExcelJS.Row): boolean {
  let hasValue = false;
  row.eachCell({ includeEmpty: false }, (cell) => {
    const val = unwrapExcelCellPrimitive(cell.value);
    if (val !== null && val !== undefined && String(val).trim() !== "") {
      hasValue = true;
    }
  });
  return hasValue;
}

export function extractExcelNumericId(cellValue: ExcelJS.CellValue): number | null {
  const unwrapped = unwrapExcelCellPrimitive(cellValue);
  if (typeof unwrapped === "number") {
    return Number.isInteger(unwrapped) && unwrapped > 0 ? unwrapped : null;
  }
  if (typeof unwrapped === "string") {
    const trimmed = unwrapped.trim();
    if (/^\d+$/.test(trimmed)) {
      const parsed = Number(trimmed);
      return Number.isSafeInteger(parsed) && parsed > 0 ? parsed : null;
    }
  }
  return null;
}

export function detectHeaderRowInSheet(sheet: ExcelJS.Worksheet): boolean {
  const row1 = sheet.getRow(1);
  if (!isExcelRowNonEmpty(row1)) return false;
  return extractExcelNumericId(row1.getCell(1).value) === null;
}

export function findLastHeaderColumnNumber(row: ExcelJS.Row): number {
  let lastCol = 0;
  row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const val = unwrapExcelCellPrimitive(cell.value);
    if (val !== null && val !== undefined && String(val).trim() !== "") {
      if (colNumber > lastCol) lastCol = colNumber;
    }
  });
  return lastCol;
}

export function findIdColumnNumber(
  sheet: ExcelJS.Worksheet,
  hasHeaderRow: boolean
): number {
  if (!hasHeaderRow) return 1;
  const row1 = sheet.getRow(1);
  let found = 0;
  row1.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    if (found) return;
    const normalized = normalizeHeaderLabel(unwrapExcelCellPrimitive(cell.value));
    if (normalized === "id") {
      found = colNumber;
    }
  });
  return found || 1;
}

export interface IssueDateColumnInfo {
  columnNumber: number | null;
  header: string | null;
  headerCount: number;
  targetColumnNumber: number;
  targetColumnLetter: string;
  willAddColumn: boolean;
}

export function inspectIssueDateColumn(
  sheet: ExcelJS.Worksheet,
  hasHeaderRow: boolean
): IssueDateColumnInfo {
  const baseMinCols = EXCEL_COLUMNS.length - 1; // 17 (A..Q)
  if (!hasHeaderRow) {
    const targetColumnNumber = EXCEL_COLUMNS.length;
    return {
      columnNumber: null,
      header: null,
      headerCount: 0,
      targetColumnNumber,
      targetColumnLetter: excelColumnNumberToLetter(targetColumnNumber),
      willAddColumn: true,
    };
  }

  const row1 = sheet.getRow(1);
  const headerCount = findLastHeaderColumnNumber(row1);
  let foundCol: number | null = null;
  let foundHeader: string | null = null;

  row1.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    if (foundCol !== null) return;
    const val = unwrapExcelCellPrimitive(cell.value);
    if (isIssueDateHeader(val)) {
      foundCol = colNumber;
      foundHeader = String(val).trim();
    }
  });

  if (foundCol !== null) {
    return {
      columnNumber: foundCol,
      header: foundHeader,
      headerCount,
      targetColumnNumber: foundCol,
      targetColumnLetter: excelColumnNumberToLetter(foundCol),
      willAddColumn: false,
    };
  }

  const targetColumnNumber = Math.max(headerCount, baseMinCols) + 1;
  return {
    columnNumber: null,
    header: null,
    headerCount,
    targetColumnNumber,
    targetColumnLetter: excelColumnNumberToLetter(targetColumnNumber),
    willAddColumn: true,
  };
}

/**
 * Zagotovi, da obstoječi Excel list vsebuje stolpec DATUM DOKUMENTA.
 * Če stolpca še ni v glavi, ga doda na konec (brez zamikanja obstoječih stolpcev)
 * in kopira slog iz sosednje celice v glavi.
 */
export function ensureIssueDateColumnInSheet(
  sheet: ExcelJS.Worksheet,
  hasHeaderRow: boolean
): { columnNumber: number; added: boolean; maxColNumber: number } {
  const info = inspectIssueDateColumn(sheet, hasHeaderRow);
  const colNumber = info.targetColumnNumber;
  let added = false;

  if (hasHeaderRow && info.willAddColumn) {
    const headerRow = sheet.getRow(1);
    const refCol = info.headerCount > 0 ? info.headerCount : 1;
    const refCell = headerRow.getCell(refCol);
    const newCell = headerRow.getCell(colNumber);

    newCell.value = DOCUMENT_DATE_COLUMN_HEADER;
    if (refCell.font) {
      newCell.font = { ...refCell.font };
    } else {
      newCell.font = {
        name: "Calibri",
        size: 11,
        bold: true,
        color: { argb: "FFFFFFFF" },
      };
    }
    if (refCell.fill) {
      newCell.fill = { ...refCell.fill };
    } else {
      newCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF0F766E" },
      };
    }
    if (refCell.border) {
      newCell.border = { ...refCell.border };
    }
    newCell.alignment = refCell.alignment
      ? { ...refCell.alignment, horizontal: "center" }
      : { vertical: "middle", horizontal: "center" };
    headerRow.commit();
    added = true;
  }

  const issueCol = sheet.getColumn(colNumber);
  if (!issueCol.width || issueCol.width < DOCUMENT_DATE_COLUMN_WIDTH) {
    issueCol.width = DOCUMENT_DATE_COLUMN_WIDTH;
  }

  const maxColNumber = Math.max(info.headerCount, colNumber, EXCEL_COLUMNS.length);
  return { columnNumber: colNumber, added, maxColNumber };
}

function isDateExcelNumFmt(fmt: string): boolean {
  if (!fmt) return false;
  const trimmed = fmt.trim();
  if (trimmed === "@" || /^general$/i.test(trimmed)) return false;
  return /[ymd]/i.test(trimmed.replace(/\[[^\]]*\]/g, ""));
}

export function writeIssueDateToCell(
  cell: ExcelJS.Cell,
  datumDokumenta: string | undefined,
  templateCell?: ExcelJS.Cell | null
): void {
  const value = (datumDokumenta ?? "").trim();
  const tplFmt = typeof templateCell?.numFmt === "string" ? templateCell.numFmt : "";
  const utcDate = value ? slovenianDateToUtcDate(value) : null;

  // Vedno zapiši pravi Excel Date (UTC brez časovnega zamika), da delujeta sortiranje in filtriranje
  if (utcDate) {
    cell.value = utcDate;
  } else {
    cell.value = "";
  }

  if (templateCell?.font) {
    cell.font = { ...templateCell.font };
  }
  if (templateCell?.border) {
    cell.border = { ...templateCell.border };
  }
  cell.numFmt = isDateExcelNumFmt(tplFmt) ? tplFmt : DOCUMENT_DATE_NUM_FMT;
  cell.alignment = templateCell?.alignment
    ? { ...templateCell.alignment }
    : { vertical: "middle", horizontal: "center" };
}

function isEurExcelNumFmt(fmt: string): boolean {
  return /€|\bEUR\b/i.test(fmt);
}

function isUsdExcelNumFmt(fmt: string): boolean {
  if (isEurExcelNumFmt(fmt)) return false;
  // Izključi lokalne Excel predpone valute [$X-...], razen ameriškega dolarja [$$-...]
  const withoutNonUsdBrackets = fmt.replace(/\[\$(?!\$)[^\]]*\]/g, "");
  return /\$|\bUSD\b/i.test(withoutNonUsdBrackets);
}

/**
 * Določi Excel obliko zneska (EUR ali USD) za stolpce neto/ddv/bruto.
 * Pri dodajanju v obstoječo predlogo prepreči, da bi se dolarski znesek oblikoval v €
 * ali evrski znesek v $, kadar je zadnja vrstica predloge v drugi valuti.
 */
export function resolveAmountNumFmt(
  valuta?: ValutaDokumenta | string | null,
  templateNumFmt?: string | null
): string {
  const currency = normalizeCurrencyCode(valuta);
  const tpl = typeof templateNumFmt === "string" ? templateNumFmt.trim() : "";

  if (currency === "USD") {
    return tpl && isUsdExcelNumFmt(tpl) ? tpl : EXCEL_USD_NUM_FMT;
  }

  return tpl && !isUsdExcelNumFmt(tpl) ? tpl : EXCEL_EUR_NUM_FMT;
}

export const EXCEL_COLUMNS = [
  { header: "ID", key: "id", width: 10 },
  { header: "DATUM A.", key: "datumA", width: 14 },
  { header: "DATUM", key: "datum", width: 14 },
  { header: "VRSTA DOK.", key: "vrstaDok", width: 13 },
  { header: "ŠIFRA", key: "sifra", width: 9 },
  { header: "ŠT INTERNE FAKTURE", key: "stInterne", width: 22 },
  { header: "ŠT DOB. FAKTURE", key: "stDobaviteljeve", width: 22 },
  { header: "mesec obračuna", key: "mesecObracuna", width: 16 },
  { header: "naslovnik", key: "naslovnik", width: 32 },
  { header: "vrsta storitve", key: "vrstaStoritve", width: 46 },
  { header: "neto", key: "neto", width: 14 },
  { header: "ddv", key: "ddv", width: 14 },
  { header: "bruto", key: "bruto", width: 14 },
  { header: "plačano", key: "placano", width: 13 },
  { header: "založena s.", key: "zalozena", width: 18 },
  { header: "podjetje", key: "podjetje", width: 30 },
  { header: "IME DATOTEKE", key: "imeDatoteke", width: 64 },
  { header: DOCUMENT_DATE_COLUMN_HEADER, key: "datumDokumenta", width: DOCUMENT_DATE_COLUMN_WIDTH },
] as const;

export type RowCellTuple = [
  number,
  Date | string,
  string,
  string,
  number | string,
  string,
  string,
  string,
  string,
  string,
  number | null,
  number | null,
  number | null,
  string,
  string,
  string,
  string,
  Date | string,
];

export function sanitizeExcelCellText(value: string): string {
  if (!value) return "";
  if (/^\s*[=+\-@]|^[\t\r]/.test(value)) {
    return `'${value}`;
  }
  return value;
}

export function buildDocumentRowValues(
  doc: DocumentMetadata,
  filenameOptions?: FilenameRenderOptions
): RowCellTuple {
  const datumAUtil =
    slovenianDateToUtcDate(doc.datumPrejema) ?? computeDatumA(doc.datumPrejema);
  const mesecObracuna =
    computeMesecObracuna(doc.datumPrejema) || doc.mesecObracuna;

  return [
    doc.id,
    datumAUtil,
    sanitizeExcelCellText(doc.datumPrejema),
    sanitizeExcelCellText(doc.vrstaDokumenta),
    Number.isFinite(Number(doc.sifraPodjetja))
      ? Number(doc.sifraPodjetja)
      : sanitizeExcelCellText(doc.sifraPodjetja),
    sanitizeExcelCellText(doc.stInterneFakture || ""),
    sanitizeExcelCellText(doc.stDobaviteljeveFakture || ""),
    sanitizeExcelCellText(mesecObracuna),
    sanitizeExcelCellText(doc.naslovnik),
    sanitizeExcelCellText(doc.vrstaStoritve),
    doc.neto ?? null,
    doc.ddv ?? null,
    doc.bruto ?? null,
    sanitizeExcelCellText(doc.placano || ""),
    sanitizeExcelCellText(doc.zalozenaSredstva || ""),
    sanitizeExcelCellText(doc.podjetje),
    sanitizeExcelCellText(generateDocumentFilename(doc, filenameOptions)),
    slovenianDateToUtcDate(doc.datumDokumenta || "") ?? "",
  ];
}

export function styleDataRow(
  row: ExcelJS.Row,
  isEven: boolean,
  applyZebra: boolean,
  templateRow?: ExcelJS.Row | null,
  valuta?: ValutaDokumenta | string | null
): void {
  row.height = templateRow?.height || 22;

  for (let colNumber = 1; colNumber <= EXCEL_COLUMNS.length; colNumber++) {
    const cell = row.getCell(colNumber);
    const templateCell = templateRow?.getCell(colNumber);

    cell.font = templateCell?.font
      ? { ...templateCell.font }
      : {
          name: "Calibri",
          size: 10.5,
          color: { argb: "FF0F172A" },
        };

    if (applyZebra && isEven) {
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFF8FAFC" },
      };
    }

    cell.border = templateCell?.border
      ? { ...templateCell.border }
      : {
          bottom: { style: "thin", color: { argb: "FFE2E8F0" } },
          left: { style: "thin", color: { argb: "FFF1F5F9" } },
          right: { style: "thin", color: { argb: "FFF1F5F9" } },
        };

    if (colNumber === 2) {
      cell.numFmt =
        typeof templateCell?.numFmt === "string" && templateCell.numFmt
          ? templateCell.numFmt
          : "yyyy-mm-dd";
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "center" };
    } else if (colNumber === 3 || colNumber === 8) {
      cell.numFmt =
        typeof templateCell?.numFmt === "string" && templateCell.numFmt
          ? templateCell.numFmt
          : "@";
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "center" };
    } else if (colNumber === 18) {
      const tplFmt =
        typeof templateCell?.numFmt === "string" ? templateCell.numFmt : "";
      cell.numFmt = isDateExcelNumFmt(tplFmt) ? tplFmt : DOCUMENT_DATE_NUM_FMT;
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "center" };
    } else if (colNumber >= 11 && colNumber <= 13) {
      cell.numFmt = resolveAmountNumFmt(
        valuta,
        typeof templateCell?.numFmt === "string" ? templateCell.numFmt : null
      );
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "right" };
    } else if (colNumber === 1 || colNumber === 5) {
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "center" };
    } else {
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "left" };
    }
  }
}

export function findLastDataRowNumber(sheet: ExcelJS.Worksheet): number {
  let lastRow = 0;
  sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    let nonEmpty = false;
    row.eachCell({ includeEmpty: false }, (cell) => {
      const val = cell.value;
      if (val !== null && val !== undefined && String(val).trim() !== "") {
        nonEmpty = true;
      }
    });
    if (nonEmpty && rowNumber > lastRow) {
      lastRow = rowNumber;
    }
  });
  return lastRow;
}

/**
 * Poskrbi, da imajo ključni stolpci (zlasti G "ŠT DOB. FAKTURE") dovolj širine,
 * tudi ko dodajamo vrstice v že obstoječo Excel datoteko.
 */
export function ensureExcelColumnWidths(sheet: ExcelJS.Worksheet): void {
  const colF = sheet.getColumn(6);
  if (!colF.width || colF.width < 22) {
    colF.width = 22;
  }
  const colG = sheet.getColumn(7);
  if (!colG.width || colG.width < 22) {
    colG.width = 22;
  }
}

export function buildExcelWorkbook(
  documents: DocumentMetadata[],
  filenameOptions?: FilenameRenderOptions
): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "INPRO GROUP Dokumentni center";
  workbook.created = new Date();

  const sheet = workbook.addWorksheet("Evidenca dokumentov", {
    views: [{ state: "frozen", ySplit: 1 }],
  });

  sheet.columns = EXCEL_COLUMNS.map((col) => ({
    header: col.header,
    key: col.key,
    width: col.width,
  }));

  const headerRow = sheet.getRow(1);
  headerRow.height = 28;
  headerRow.eachCell((cell) => {
    cell.font = {
      name: "Calibri",
      size: 11,
      bold: true,
      color: { argb: "FFFFFFFF" },
    };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF0F766E" },
    };
    cell.alignment = { vertical: "middle", horizontal: "left" };
    cell.border = {
      top: { style: "thin", color: { argb: "FF0D5C56" } },
      bottom: { style: "medium", color: { argb: "FF0D5C56" } },
      left: { style: "thin", color: { argb: "FF0D5C56" } },
      right: { style: "thin", color: { argb: "FF0D5C56" } },
    };
  });

  documents.forEach((doc, index) => {
    const values = buildDocumentRowValues(doc, filenameOptions);
    const row = sheet.addRow(values);
    styleDataRow(row, index % 2 === 1, true, null, doc.valuta);
  });

  ensureExcelColumnWidths(sheet);
  const colDocDate = sheet.getColumn(18);
  if (!colDocDate.width || colDocDate.width < DOCUMENT_DATE_COLUMN_WIDTH) {
    colDocDate.width = DOCUMENT_DATE_COLUMN_WIDTH;
  }
  const lastRow = Math.max(1, sheet.rowCount);
  sheet.autoFilter = `A1:${excelColumnNumberToLetter(EXCEL_COLUMNS.length)}${lastRow}`;

  return workbook;
}
