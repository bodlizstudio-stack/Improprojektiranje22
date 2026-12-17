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
  const lastRow = Math.max(1, sheet.rowCount);
  sheet.autoFilter = `A1:Q${lastRow}`;

  return workbook;
}
