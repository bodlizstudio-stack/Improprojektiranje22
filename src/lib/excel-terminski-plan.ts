import ExcelJS from "exceljs";
import { excelColumnNumberToLetter, sanitizeExcelCellText } from "@/lib/excel-export";
import {
  cleanPovzetekNaloge,
  cleanRecipientLegalForm,
  DESIGN_COMPANY_CODE,
  MAIN_COMPANY_CODE,
  normalizeCurrencyCode,
  slovenianDateToUtcDate,
} from "@/lib/schemas/document";

export const TERMINSKI_PLAN_SHEET_NAME = "Terminski plan";
export const TERMINSKI_PLAN_DATE_NUM_FMT = "dd.mm.yyyy";
export const TERMINSKI_PLAN_TIME_NUM_FMT = "@";

export const TERMINSKI_PLAN_TIPS = [
  "Plačilo",
  "Projekt / Vloga",
  "Sodišče / UE",
  "Termin / Sestanek",
  "Potek / Licenca",
  "Ostalo",
] as const;

export type TerminskiPlanTip = (typeof TERMINSKI_PLAN_TIPS)[number];

export const TERMINSKI_PLAN_STATUSES = [
  "Odprto",
  "V teku",
  "Čaka stranko",
  "Opravljeno",
] as const;

export type TerminskiPlanStatus = (typeof TERMINSKI_PLAN_STATUSES)[number];

export type TerminskiPlanExportLayout = "compact" | "extended";

export const TERMINSKI_PLAN_COMPACT_COLUMNS = [
  { header: "OPIS / ZADEVA", key: "opis", width: 64 },
  { header: "DATUM", key: "datum", width: 14 },
  { header: "URA", key: "ura", width: 9 },
] as const;

export const TERMINSKI_PLAN_EXTENDED_COLUMNS = [
  ...TERMINSKI_PLAN_COMPACT_COLUMNS,
  { header: "POVZETEK", key: "povzetek", width: 44 },
  { header: "TIP", key: "tip", width: 16 },
  { header: "PODJETJE", key: "podjetje", width: 22 },
  { header: "STATUS", key: "status", width: 16 },
  { header: "ID DOK.", key: "sourceDocId", width: 10 },
  { header: "IME DATOTEKE", key: "sourceFilename", width: 48 },
] as const;

export const TERMINSKI_PLAN_COLUMNS = TERMINSKI_PLAN_EXTENDED_COLUMNS;

export interface TerminskiPlanItem {
  sourceDocId: number;
  opis: string;
  datum: string;
  ura: string;
  povzetek: string;
  tip: TerminskiPlanTip;
  podjetje: string;
  status?: TerminskiPlanStatus;
  sourceFilename: string;
}

export type TerminskiPlanRowItem = TerminskiPlanItem;

const PROTECTED_OPIS_SUFFIX_REGEX =
  /(?:,\s*(?:PL\.?(?:\s+[^,]{1,28})?|\d+(?:,\d{1,2})?\s*(?:E|EUR|USD)|POTEK|INPRO\s*22(?:\s*DESIGN)?))+$/i;

/**
 * Normalizira opis v Igorjev kompaktni slog:
 * - podčrtaji `_`, tabulatorji in prelomi vrstic -> presledek,
 * - odstrani podvojene presledke in vejice,
 * - pretvori v VELIKE TISKANE ČRKE,
 * - očisti odvečne začetne/zaključne pike in vejice,
 * - omeji na največ `maxLength` znakov (privzeto 95), pri čemer NIKOLI ne odreže
 *   zaključnega zneska (`, <ZNESEK> E|USD`), `, PL`, `, POTEK` ali `, INPRO 22`.
 */
export function normalizeIgorOpis(
  raw?: string | null,
  maxLength = 95
): string {
  if (!raw) return "";
  let cleaned = String(raw)
    .replace(/[\r\n\t_]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();

  if (!cleaned) return "";

  cleaned = cleaned
    .replace(/\s+,/g, ",")
    .replace(/,(?:\s*,)+/g, ", ")
    .replace(/,(?!\d)\s*/g, ", ")
    .replace(/(?<!\d),\s*/g, ", ")
    .replace(/^[,.;:\s\-–—]+/, "")
    .replace(/[,.;:\s\-–—]+$/, "")
    .replace(/\s{2,}/g, " ")
    .trim();

  if (!cleaned) return "";
  if (cleaned.length <= maxLength) return cleaned;

  const suffixMatch = PROTECTED_OPIS_SUFFIX_REGEX.exec(cleaned);
  if (suffixMatch && suffixMatch.index > 0) {
    const suffix = suffixMatch[0].replace(/\s{2,}/g, " ");
    const budgetForPrefix = maxLength - suffix.length;
    if (budgetForPrefix >= 10) {
      const rawPrefix = cleaned.slice(0, suffixMatch.index);
      const truncatedPrefix = truncateAtBoundary(rawPrefix, budgetForPrefix);
      if (truncatedPrefix) {
        return `${truncatedPrefix}${suffix}`;
      }
    }
  }

  return truncateAtBoundary(cleaned, maxLength);
}

function truncateAtBoundary(text: string, maxLen: number): string {
  const trimmed = text.replace(/[,.;:\s]+$/, "").trim();
  if (trimmed.length <= maxLen) return trimmed;
  const sliced = trimmed.slice(0, maxLen);
  const lastComma = sliced.lastIndexOf(",");
  const lastSpace = sliced.lastIndexOf(" ");
  const cutAt = Math.max(lastComma, lastSpace);
  if (cutAt > Math.floor(maxLen * 0.45)) {
    return sliced
      .slice(0, cutAt)
      .replace(/[,.;:\s\-–—]+$/, "")
      .trim();
  }
  return sliced.replace(/[,.;:\s\-–—]+$/, "").trim();
}

/**
 * Deterministično normalizira datum v strogi zapis `DD.MM.LLLL` z vodilnimi ničlami.
 * Dovoljeni so le resnični koledarski datumi z letnico med 2000 in 2099; sicer vrne `""`.
 */
export function normalizeIgorDate(raw?: string | null): string {
  if (!raw) return "";
  const trimmed = String(raw).trim();
  if (!trimmed) return "";

  let day = 0;
  let month = 0;
  let year = 0;

  const isoMatch = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(trimmed);
  if (isoMatch) {
    year = Number(isoMatch[1]);
    month = Number(isoMatch[2]);
    day = Number(isoMatch[3]);
  } else {
    const dmyDot = /^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{2}|\d{4})\.?$/.exec(
      trimmed
    );
    if (dmyDot) {
      day = Number(dmyDot[1]);
      month = Number(dmyDot[2]);
      const rawYear = dmyDot[3]!;
      year = rawYear.length === 2 ? 2000 + Number(rawYear) : Number(rawYear);
    } else {
      const dmySlash = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2}|\d{4})$/.exec(
        trimmed
      );
      if (dmySlash) {
        day = Number(dmySlash[1]);
        month = Number(dmySlash[2]);
        const rawYear = dmySlash[3]!;
        year =
          rawYear.length === 2 ? 2000 + Number(rawYear) : Number(rawYear);
      } else {
        return "";
      }
    }
  }

  if (
    !Number.isInteger(day) ||
    !Number.isInteger(month) ||
    !Number.isInteger(year) ||
    year < 2000 ||
    year > 2099 ||
    month < 1 ||
    month > 12 ||
    day < 1 ||
    day > 31
  ) {
    return "";
  }

  const check = new Date(Date.UTC(year, month - 1, day));
  if (
    check.getUTCFullYear() !== year ||
    check.getUTCMonth() !== month - 1 ||
    check.getUTCDate() !== day
  ) {
    return "";
  }

  return `${String(day).padStart(2, "0")}.${String(month).padStart(2, "0")}.${year}`;
}

/**
 * Deterministično normalizira uro v Igorjev tekstovni zapis `HH.MM` (s PIKO in vodilno ničlo!):
 * npr. `7:00`, `7.00`, `13:0`, `13h00`, `13.00` -> `07.00`, `13.00`.
 * Ure 00–23, minute 00–59; ob neveljavni vrednosti vrne `""`.
 */
export function normalizeIgorTime(raw?: string | null): string {
  if (raw === null || raw === undefined) return "";
  const trimmed = String(raw).trim();
  if (!trimmed) return "";

  const cleaned = trimmed
    .replace(/^(?:ob|ura)\s+/i, "")
    .replace(/\s*(?:uri|ure)$/i, "")
    .trim();

  const match = /^(\d{1,2})\s*([:.hH])\s*(\d{1,2})\s*(?:h|H)?$/.exec(cleaned);
  if (!match) return "";

  const hour = Number(match[1]);
  const sep = match[2]!;
  const rawMin = match[3]!;

  let minuteStr: string;
  if (rawMin.length === 2) {
    minuteStr = rawMin;
  } else if (rawMin === "0") {
    minuteStr = "00";
  } else if (sep === ".") {
    // Pri decimalnem zapisu (npr. 10.3 iz števila 10.30) enomestna cifra pomeni desetice minut
    minuteStr = `${rawMin}0`;
  } else {
    minuteStr = rawMin.padStart(2, "0");
  }

  const minute = Number(minuteStr);
  if (
    !Number.isInteger(hour) ||
    !Number.isInteger(minute) ||
    hour < 0 ||
    hour > 23 ||
    minute < 0 ||
    minute > 59
  ) {
    return "";
  }

  return `${String(hour).padStart(2, "0")}.${String(minute).padStart(2, "0")}`;
}

export function normalizeTerminskiPlanTip(raw?: string | null): TerminskiPlanTip {
  if (!raw) return "Ostalo";
  const v = raw.trim().toLowerCase();
  if (v.includes("plač") || v.includes("plac") || v.includes("račun") || v.includes("racun") || v.includes("taks")) {
    return "Plačilo";
  }
  if (v.includes("sodiš") || v.includes("sodis") || v.includes("upravna") || /\bue\b/.test(v)) {
    return "Sodišče / UE";
  }
  if (v.includes("projekt") || v.includes("vlog") || v.includes("dopoln") || v.includes("pogoj")) {
    return "Projekt / Vloga";
  }
  if (v.includes("termin") || v.includes("sestan") || v.includes("narok") || v.includes("ogled")) {
    return "Termin / Sestanek";
  }
  if (v.includes("potek") || v.includes("licenc") || v.includes("gostov") || v.includes("domen")) {
    return "Potek / Licenca";
  }
  for (const allowed of TERMINSKI_PLAN_TIPS) {
    if (allowed.toLowerCase() === v) return allowed;
  }
  return "Ostalo";
}

export function normalizeTerminskiPlanStatus(
  raw?: string | null
): TerminskiPlanStatus {
  if (!raw) return "Odprto";
  const trimmed = raw.trim().toLowerCase();
  for (const status of TERMINSKI_PLAN_STATUSES) {
    if (status.toLowerCase() === trimmed) return status;
  }
  return "Odprto";
}

/**
 * Zapiše znesek po Igorjevem pravilu:
 * - EUR celo število -> `<znesek> E` (npr. `82 E`, `182 E`),
 * - EUR z decimalkami -> `<znesek z vejico in 2 decimalkama> E` (npr. `38,45 E`),
 * - USD -> `<znesek> USD` (npr. `250 USD` ali `1250,50 USD`),
 * - neznan / 0 -> `""`.
 */
export function formatIgorAmount(
  bruto: number | null | undefined,
  valuta?: string | null
): string {
  if (bruto === null || bruto === undefined || !Number.isFinite(bruto) || bruto <= 0) {
    return "";
  }
  const cents = Math.round(bruto * 100);
  if (cents <= 0) return "";
  const isWhole = cents % 100 === 0;
  const formattedNumber = isWhole
    ? String(Math.round(cents / 100))
    : (cents / 100).toFixed(2).replace(".", ",");
  const unit = normalizeCurrencyCode(valuta) === "USD" ? "USD" : "E";
  return `${formattedNumber} ${unit}`;
}

/**
 * Kratek naziv podjetja za konec `opis`, kadar gre za `INPRO 22 DESIGN` (šifra 1)
 * ali drugo manjše/uporabniško podjetje (pri glavnem `INPRO GROUP D.O.O.` vrne `""`).
 */
export function getShortCompanyTagForIgorOpis(
  podjetje?: string | null,
  sifraPodjetja?: string | null
): string {
  const code = (sifraPodjetja ?? "").trim();
  const nameUpper = (podjetje ?? "").trim().toUpperCase();

  if (!code && !nameUpper) return "";
  if (
    code === MAIN_COMPANY_CODE ||
    nameUpper === "INPRO GROUP D.O.O." ||
    nameUpper === "INPRO GROUP"
  ) {
    return "";
  }
  if (
    code === DESIGN_COMPANY_CODE ||
    nameUpper.includes("INPRO 22") ||
    nameUpper.includes("INNOVATIVE DESIGN")
  ) {
    return "INPRO 22";
  }
  return cleanRecipientLegalForm(nameUpper);
}

/**
 * Prišteje `days` koledarskih dni slovenskemu datumu `DD.MM.LLLL` v UTC.
 */
export function addDaysToSlovenianDate(
  baseSlovenianDate: string,
  days: number
): string {
  const normalizedBase = normalizeIgorDate(baseSlovenianDate);
  if (!normalizedBase || !Number.isInteger(days)) return "";
  const utc = slovenianDateToUtcDate(normalizedBase);
  if (!utc) return "";
  const target = new Date(utc.getTime() + days * 86_400_000);
  const dd = String(target.getUTCDate()).padStart(2, "0");
  const mm = String(target.getUTCMonth() + 1).padStart(2, "0");
  const yyyy = target.getUTCFullYear();
  return normalizeIgorDate(`${dd}.${mm}.${yyyy}`);
}

export interface RelativeDeadlineMatch {
  days: number;
  baseDate: string;
  computedDate: string;
  note: string;
}

/**
 * Zazna relativni rok v besedilu (npr. "v 15 dneh od prejema", "v roku 8 dni od izdaje",
 * "rok za dopolnitev je 15 dni") ter deterministično izračuna ciljni datum.
 */
export function detectRelativeDeadlineInText(
  text: string | null | undefined,
  datumDokumenta?: string | null,
  datumPrejema?: string | null
): RelativeDeadlineMatch | null {
  const source = (text ?? "").trim();
  if (!source) return null;

  const relRegex =
    /\b(?:v\s+(?:roku\s+)?(\d{1,3})\s*dn(?:eh|i)(?:\s+od\s+(prejema|vročitve|vrocitve|izdaje))?|rok(?:\s+za\s+[a-zčšž\s]{2,25}|\s+plačila|\s+placila)?\s*(?:je|:)\s*(\d{1,3})\s*dni(?:\s+od\s+(prejema|vročitve|vrocitve|izdaje))?)\b/i;

  const match = relRegex.exec(source);
  if (!match) return null;

  const rawDays = match[1] ?? match[3];
  const anchorKind = (match[2] ?? match[4] ?? "").toLowerCase();
  const days = Number(rawDays);
  if (!Number.isInteger(days) || days < 1 || days > 365) return null;

  const docDate = normalizeIgorDate(datumDokumenta);
  const recvDate = normalizeIgorDate(datumPrejema);

  const preferReceipt =
    anchorKind === "prejema" ||
    anchorKind === "vročitve" ||
    anchorKind === "vrocitve";

  const baseDate = preferReceipt ? recvDate || docDate : docDate || recvDate;
  if (!baseDate) return null;

  const computedDate = addDaysToSlovenianDate(baseDate, days);
  if (!computedDate) return null;

  return {
    days,
    baseDate,
    computedDate,
    note: `(izračunano: +${days} dni od ${baseDate})`,
  };
}

export function appendRelativeDeadlineNote(
  povzetek: string,
  note: string,
  maxLength = 240
): string {
  const cleanedSummary = cleanPovzetekNaloge(povzetek, maxLength);
  if (!note) return cleanedSummary;
  if (cleanedSummary.toLowerCase().includes("izračunano:")) {
    return cleanedSummary;
  }
  if (!cleanedSummary) return note;
  const budget = Math.max(30, maxLength - note.length - 1);
  const shortened = cleanPovzetekNaloge(cleanedSummary, budget);
  return `${shortened} ${note}`.trim();
}

export function normalizeAlphanumericKey(value?: string | null): string {
  return (value ?? "")
    .trim()
    .toUpperCase()
    .replace(/[^A-ZČŠŽĆĐ0-9]+/g, "");
}

export function buildTerminskiPlanDuplicateKey(item: {
  opis?: string | null;
  datum?: string | null;
  ura?: string | null;
}): string {
  return [
    normalizeAlphanumericKey(item.opis),
    normalizeIgorDate(item.datum),
    normalizeIgorTime(item.ura),
  ].join("|");
}

/**
 * Kronološko razvrsti vrstice Terminskega plana:
 * 1. `datum` naraščajoče (najbližji / zamujeni roki na vrhu, vrstice brez datuma na dnu),
 * 2. znotraj istega dne najprej celodnevni (`ura === ""`), nato po `ura` naraščajoče (`07.00` -> `10.00` -> `13.00`),
 * 3. stabilni tie-break abecedno po `opis` (in `sourceDocId`).
 */
export function sortTerminskiPlanItems<
  T extends {
    opis: string;
    datum?: string | null;
    ura?: string | null;
    sourceDocId?: number;
  },
>(items: readonly T[]): T[] {
  return [...items].sort((a, b) => {
    const normDateA = normalizeIgorDate(a.datum);
    const normDateB = normalizeIgorDate(b.datum);
    const da = normDateA ? slovenianDateToUtcDate(normDateA) : null;
    const db = normDateB ? slovenianDateToUtcDate(normDateB) : null;

    if (da && db) {
      const diff = da.getTime() - db.getTime();
      if (diff !== 0) return diff;
    } else if (da && !db) {
      return -1;
    } else if (!da && db) {
      return 1;
    }

    const ta = normalizeIgorTime(a.ura);
    const tb = normalizeIgorTime(b.ura);
    if (!ta && tb) return -1;
    if (ta && !tb) return 1;
    if (ta && tb && ta !== tb) {
      return ta.localeCompare(tb);
    }

    const opisCmp = (a.opis || "").localeCompare(b.opis || "", "sl");
    if (opisCmp !== 0) return opisCmp;

    return (a.sourceDocId ?? 0) - (b.sourceDocId ?? 0);
  });
}

function estimateWrappedLines(text: string, colChars: number): number {
  if (!text) return 1;
  return text
    .split(/\r?\n/)
    .reduce(
      (sum, line) => sum + Math.max(1, Math.ceil(line.length / colChars)),
      0
    );
}

/**
 * Zgradi nov, čist poslovni Excel delovni zvezek za Terminski plan po Igorjevem formatu:
 * - `layout: "compact"` -> samo 3 stolpci (`A: OPIS / ZADEVA`, `B: DATUM`, `C: URA`), pokončni A4
 * - `layout: "extended"` (privzeto) -> `A:C` 100 % enako Igorju + tanka ločilna črta + `D:I` podrobnosti, ležeči A4
 */
export function buildTerminskiPlanWorkbook(
  items: readonly TerminskiPlanItem[],
  options?: {
    layout?: TerminskiPlanExportLayout;
    preserveOrder?: boolean;
  }
): ExcelJS.Workbook {
  const layout: TerminskiPlanExportLayout = options?.layout ?? "extended";
  const isExtended = layout === "extended";
  const columns = isExtended
    ? TERMINSKI_PLAN_EXTENDED_COLUMNS
    : TERMINSKI_PLAN_COMPACT_COLUMNS;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "INPRO GROUP Dokumentni center";
  workbook.created = new Date();

  const sheet = workbook.addWorksheet(TERMINSKI_PLAN_SHEET_NAME, {
    views: [{ state: "frozen", ySplit: 1 }],
    pageSetup: {
      paperSize: 9, // A4
      orientation: isExtended ? "landscape" : "portrait",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      printTitlesRow: "1:1",
    },
  });

  sheet.columns = columns.map((col) => ({
    header: col.header,
    key: col.key,
    width: col.width,
  }));

  const headerRow = sheet.getRow(1);
  headerRow.height = 24;
  headerRow.eachCell((cell, colNumber) => {
    cell.font = {
      name: "Calibri",
      size: 10,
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
        colNumber === 2
          ? "right"
          : colNumber === 7 || colNumber === 8
          ? "center"
          : "left",
    };
    cell.border = {
      top: { style: "thin", color: { argb: "FF0B3945" } },
      bottom: { style: "medium", color: { argb: "FF0B3945" } },
      left:
        isExtended && colNumber === 4
          ? { style: "thin", color: { argb: "FF334155" } }
          : { style: "thin", color: { argb: "FF0B3945" } },
      right:
        isExtended && colNumber === 3
          ? { style: "thin", color: { argb: "FF334155" } }
          : { style: "thin", color: { argb: "FF0B3945" } },
    };
  });

  const rowsToWrite = options?.preserveOrder
    ? [...items]
    : sortTerminskiPlanItems(items);

  rowsToWrite.forEach((item, index) => {
    const cleanOpis = normalizeIgorOpis(item.opis);
    const cleanDatum = normalizeIgorDate(item.datum);
    const cleanUra = normalizeIgorTime(item.ura);
    const utcDate = cleanDatum ? slovenianDateToUtcDate(cleanDatum) : null;
    const cleanPovzetek = cleanPovzetekNaloge(item.povzetek || "", 240);
    const cleanTip = normalizeTerminskiPlanTip(item.tip);
    const cleanStatus = normalizeTerminskiPlanStatus(item.status);
    const safeUraCell = cleanUra ? sanitizeExcelCellText(cleanUra) : "";

    const rowValues = isExtended
      ? [
          sanitizeExcelCellText(cleanOpis),
          utcDate ?? "",
          safeUraCell,
          sanitizeExcelCellText(cleanPovzetek),
          sanitizeExcelCellText(cleanTip),
          sanitizeExcelCellText(item.podjetje || ""),
          sanitizeExcelCellText(cleanStatus),
          item.sourceDocId > 0 ? item.sourceDocId : "",
          sanitizeExcelCellText(item.sourceFilename || ""),
        ]
      : [
          sanitizeExcelCellText(cleanOpis),
          utcDate ?? "",
          safeUraCell,
        ];

    const row = sheet.addRow(rowValues);

    const linesA = estimateWrappedLines(cleanOpis, 58);
    const linesD = isExtended ? estimateWrappedLines(cleanPovzetek, 40) : 1;
    const maxLines = Math.max(linesA, linesD, 1);
    row.height = Math.max(20, Math.min(110, maxLines * 14 + 6));

    const isEven = index % 2 === 1;

    for (let colNumber = 1; colNumber <= columns.length; colNumber += 1) {
      const cell = row.getCell(colNumber);

      if (colNumber === 9) {
        cell.font = {
          name: "Calibri",
          size: 9,
          color: { argb: "FF64748B" },
        };
      } else {
        cell.font = {
          name: "Calibri",
          size: 10.5,
          bold: false,
          color: { argb: "FF0F172A" },
        };
      }

      if (isEven) {
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FFF8FAFC" },
        };
      }

      cell.border = {
        top: { style: "thin", color: { argb: "FFCBD5E1" } },
        bottom: { style: "thin", color: { argb: "FFCBD5E1" } },
        left:
          isExtended && colNumber === 4
            ? { style: "thin", color: { argb: "FF475569" } }
            : { style: "thin", color: { argb: "FFE2E8F0" } },
        right:
          isExtended && colNumber === 3
            ? { style: "thin", color: { argb: "FF475569" } }
            : { style: "thin", color: { argb: "FFE2E8F0" } },
      };

      if (colNumber === 1) {
        cell.alignment = {
          vertical: "middle",
          horizontal: "left",
          wrapText: true,
        };
      } else if (colNumber === 2) {
        cell.numFmt = TERMINSKI_PLAN_DATE_NUM_FMT;
        cell.alignment = {
          vertical: "middle",
          horizontal: "right",
        };
      } else if (colNumber === 3) {
        // KRITIČNO: ura mora ostati eksplicitno besedilo ('@'), nikoli število!
        cell.value = safeUraCell;
        cell.numFmt = TERMINSKI_PLAN_TIME_NUM_FMT;
        cell.alignment = {
          vertical: "middle",
          horizontal: "left",
        };
      } else if (colNumber === 4) {
        cell.alignment = {
          vertical: "middle",
          horizontal: "left",
          wrapText: true,
        };
      } else if (colNumber === 7) {
        cell.alignment = {
          vertical: "middle",
          horizontal: "center",
        };
        cell.dataValidation = {
          type: "list",
          allowBlank: true,
          formulae: ['"Odprto,V teku,Čaka stranko,Opravljeno"'],
        };
      } else if (colNumber === 8) {
        cell.alignment = {
          vertical: "middle",
          horizontal: "center",
        };
      } else {
        cell.alignment = {
          vertical: "middle",
          horizontal: "left",
        };
      }
    }
  });

  const lastRow = Math.max(1, sheet.rowCount);
  const lastColLetter = excelColumnNumberToLetter(columns.length);
  sheet.autoFilter = `A1:${lastColLetter}${lastRow}`;

  if (sheet.rowCount >= 2) {
    const overdueFormula = isExtended
      ? 'AND(ISNUMBER(B2),B2<TODAY(),$G2<>"Opravljeno")'
      : "AND(ISNUMBER(B2),B2<TODAY())";
    const upcomingFormula = isExtended
      ? 'AND(ISNUMBER(B2),B2>=TODAY(),B2<=TODAY()+7,$G2<>"Opravljeno")'
      : "AND(ISNUMBER(B2),B2>=TODAY(),B2<=TODAY()+7)";

    sheet.addConditionalFormatting({
      ref: `B2:B${lastRow}`,
      rules: [
        {
          type: "expression",
          priority: 1,
          formulae: [overdueFormula],
          style: {
            fill: {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFFEE2E2" },
              bgColor: { argb: "FFFEE2E2" },
            },
            font: {
              color: { argb: "FF991B1B" },
              bold: true,
            },
          },
        },
        {
          type: "expression",
          priority: 2,
          formulae: [upcomingFormula],
          style: {
            fill: {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFFEF3C7" },
              bgColor: { argb: "FFFEF3C7" },
            },
            font: {
              color: { argb: "FF92400E" },
              bold: true,
            },
          },
        },
      ],
    });

    if (isExtended) {
      sheet.addConditionalFormatting({
        ref: `A2:I${lastRow}`,
        rules: [
          {
            type: "expression",
            priority: 3,
            formulae: ['$G2="Opravljeno"'],
            style: {
              fill: {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: "FFEBF5F0" },
                bgColor: { argb: "FFEBF5F0" },
              },
              font: {
                color: { argb: "FF64748B" },
                strike: true,
              },
            },
          },
        ],
      });
    }
  }

  return workbook;
}
