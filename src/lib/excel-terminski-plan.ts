import ExcelJS from "exceljs";
import { sanitizeExcelCellText } from "@/lib/excel-export";
import { slovenianDateToUtcDate } from "@/lib/schemas/document";

export const TERMINSKI_PLAN_SHEET_NAME = "Terminski plan";
export const TERMINSKI_PLAN_DATE_NUM_FMT = "dd.mm.yyyy";

export const TERMINSKI_PLAN_COLUMNS = [
  { header: "ROK / TERMIN", key: "rokTermin", width: 16 },
  { header: "3 BESEDE (NALOGA)", key: "triBesede", width: 28 },
  { header: "POVZETEK", key: "povzetek", width: 56 },
  { header: "KDO / ODGOVORNI", key: "odgovornaOseba", width: 22 },
  { header: "PROJEKT / STRANKA", key: "naslovnik", width: 28 },
  { header: "PODJETJE", key: "podjetje", width: 26 },
  { header: "VRSTA DOK.", key: "vrstaDok", width: 14 },
  { header: "ID DOK.", key: "id", width: 11 },
  { header: "IME DATOTEKE", key: "imeDatoteke", width: 60 },
] as const;

export interface TerminskiPlanRowItem {
  id: number;
  rokTermin: string;
  triBesede: string;
  povzetek: string;
  odgovornaOseba: string;
  naslovnik: string;
  podjetje: string;
  vrstaDokumenta: string;
  imeDatoteke: string;
}

/**
 * Kronološko razvrsti naloge terminskega plana:
 * - najbližji rok prvi,
 * - zapisi brez točnega datuma na dnu,
 * - pri enakem roku po ID naraščajoče.
 */
export function sortTerminskiPlanItems(
  items: TerminskiPlanRowItem[]
): TerminskiPlanRowItem[] {
  return [...items].sort((a, b) => {
    const da = slovenianDateToUtcDate(a.rokTermin || "");
    const db = slovenianDateToUtcDate(b.rokTermin || "");

    if (da && db) {
      const diff = da.getTime() - db.getTime();
      if (diff !== 0) return diff;
    } else if (da && !db) {
      return -1;
    } else if (!da && db) {
      return 1;
    }

    return a.id - b.id;
  });
}

/**
 * Zgradi ločen, pregleden Excel delovni zvezek za Terminski plan
 * (`INPRO_GROUP_terminski_plan_YYYY-MM-DD.xlsx`).
 */
export function buildTerminskiPlanWorkbook(
  items: TerminskiPlanRowItem[]
): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "INPRO GROUP Dokumentni center";
  workbook.created = new Date();

  const sheet = workbook.addWorksheet(TERMINSKI_PLAN_SHEET_NAME, {
    views: [{ state: "frozen", ySplit: 1 }],
  });

  sheet.columns = TERMINSKI_PLAN_COLUMNS.map((col) => ({
    header: col.header,
    key: col.key,
    width: col.width,
  }));

  const headerRow = sheet.getRow(1);
  headerRow.height = 28;
  headerRow.eachCell((cell, colNumber) => {
    cell.font = {
      name: "Calibri",
      size: 11,
      bold: true,
      color: { argb: "FFFFFFFF" },
    };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF0F4C5C" },
    };
    cell.alignment = {
      vertical: "middle",
      horizontal:
        colNumber === 1 || colNumber === 7 || colNumber === 8
          ? "center"
          : "left",
    };
    cell.border = {
      top: { style: "thin", color: { argb: "FF0B3945" } },
      bottom: { style: "medium", color: { argb: "FF0B3945" } },
      left: { style: "thin", color: { argb: "FF0B3945" } },
      right: { style: "thin", color: { argb: "FF0B3945" } },
    };
  });

  const sorted = sortTerminskiPlanItems(items);

  sorted.forEach((item, index) => {
    const utcDueDate = slovenianDateToUtcDate(item.rokTermin || "");
    const rawSummary = item.povzetek || "";
    const row = sheet.addRow([
      utcDueDate ?? "",
      sanitizeExcelCellText(item.triBesede || ""),
      sanitizeExcelCellText(rawSummary),
      sanitizeExcelCellText(item.odgovornaOseba || ""),
      sanitizeExcelCellText(item.naslovnik || ""),
      sanitizeExcelCellText(item.podjetje || ""),
      sanitizeExcelCellText(item.vrstaDokumenta || ""),
      item.id,
      sanitizeExcelCellText(item.imeDatoteke || ""),
    ]);

    const estLines = Math.max(
      1,
      rawSummary
        .split(/\r?\n/)
        .reduce((acc, line) => acc + Math.max(1, Math.ceil(line.length / 48)), 0)
    );
    row.height = Math.max(24, Math.min(120, estLines * 15 + 8));

    const isEven = index % 2 === 1;

    for (let colNumber = 1; colNumber <= TERMINSKI_PLAN_COLUMNS.length; colNumber++) {
      const cell = row.getCell(colNumber);

      cell.font = {
        name: "Calibri",
        size: 10.5,
        bold: colNumber === 2,
        color: { argb: colNumber === 2 ? "FF0F172A" : "FF1E293B" },
      };

      if (isEven) {
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FFF8FAFC" },
        };
      }

      cell.border = {
        bottom: { style: "thin", color: { argb: "FFE2E8F0" } },
        left: { style: "thin", color: { argb: "FFF1F5F9" } },
        right: { style: "thin", color: { argb: "FFF1F5F9" } },
      };

      if (colNumber === 1) {
        cell.numFmt = TERMINSKI_PLAN_DATE_NUM_FMT;
        cell.alignment = { vertical: "middle", horizontal: "center" };
      } else if (colNumber === 3) {
        cell.alignment = {
          vertical: "middle",
          horizontal: "left",
          wrapText: true,
        };
      } else if (colNumber === 7 || colNumber === 8) {
        cell.alignment = { vertical: "middle", horizontal: "center" };
      } else {
        cell.alignment = { vertical: "middle", horizontal: "left" };
      }
    }
  });

  const lastRow = Math.max(1, sheet.rowCount);
  sheet.autoFilter = `A1:I${lastRow}`;

  return workbook;
}
