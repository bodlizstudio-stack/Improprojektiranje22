import ExcelJS from "exceljs";
import { NextRequest, NextResponse } from "next/server";
import {
  computeDatumA,
  computeMesecObracuna,
  ExportExcelRequestSchema,
  FILENAME_CASE_STYLES,
  generateDocumentFilename,
  slovenianDateToUtcDate,
  type DocumentMetadata,
  type FilenameCaseStyle,
  type FilenameRenderOptions,
} from "@/lib/schemas/document";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import { validateXlsxBuffer } from "@/lib/security/xlsx-validator";

export const runtime = "nodejs";
export const maxDuration = 60;

const EXCEL_COLUMNS = [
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

type RowCellTuple = [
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

function buildDocumentRowValues(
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
    doc.datumPrejema,
    doc.vrstaDokumenta,
    Number.isFinite(Number(doc.sifraPodjetja))
      ? Number(doc.sifraPodjetja)
      : doc.sifraPodjetja,
    doc.stInterneFakture || "",
    doc.stDobaviteljeveFakture || "",
    mesecObracuna,
    doc.naslovnik,
    doc.vrstaStoritve,
    doc.neto ?? null,
    doc.ddv ?? null,
    doc.bruto ?? null,
    doc.placano || "",
    doc.zalozenaSredstva || "",
    doc.podjetje,
    generateDocumentFilename(doc, filenameOptions),
  ];
}

function styleDataRow(
  row: ExcelJS.Row,
  isEven: boolean,
  applyZebra: boolean,
  templateRow?: ExcelJS.Row | null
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
      // DATUM A.: pravi Excel datum z formatom yyyy-mm-dd
      cell.numFmt =
        typeof templateCell?.numFmt === "string" && templateCell.numFmt
          ? templateCell.numFmt
          : "yyyy-mm-dd";
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "center" };
    } else if (colNumber === 3 || colNumber === 8) {
      // DATUM (DD.MM.LLLL) in mesec obračuna (1.MM.LLLL)
      cell.numFmt =
        typeof templateCell?.numFmt === "string" && templateCell.numFmt
          ? templateCell.numFmt
          : "@";
      cell.alignment = templateCell?.alignment
        ? { ...templateCell.alignment }
        : { vertical: "middle", horizontal: "center" };
    } else if (colNumber >= 11 && colNumber <= 13) {
      // Stolpci neto (11), ddv (12), bruto (13)
      cell.numFmt =
        typeof templateCell?.numFmt === "string" && templateCell.numFmt
          ? templateCell.numFmt
          : "#,##0.00 €";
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

function findLastDataRowNumber(sheet: ExcelJS.Worksheet): number {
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

function buildAsciiAttachmentStem(fileName: string): string {
  const withoutExt = fileName.replace(/\.xlsx$/i, "");
  const ascii = withoutExt
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-zA-Z0-9_-]+/g, "_")
    .replace(/^_+|_+$/g, "");
  return ascii || "INPRO_GROUP_evidenca";
}

export async function POST(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  const contentType = (request.headers.get("content-type") || "").toLowerCase();
  const today = new Date().toISOString().slice(0, 10);

  if (contentType.includes("multipart/form-data")) {
    let formData: FormData;
    try {
      formData = await request.formData();
    } catch {
      return NextResponse.json(
        { error: "Neveljavni podatki obrazca (multipart/form-data)." },
        { status: 400 }
      );
    }

    const fileEntry = formData.get("file");
    if (!(fileEntry instanceof File)) {
      return NextResponse.json(
        { error: "Manjka obstoječa Excel (.xlsx) datoteka." },
        { status: 400 }
      );
    }

    const docsRaw = formData.get("documents");
    if (typeof docsRaw !== "string") {
      return NextResponse.json(
        { error: "Manjka seznam dokumentov za dodajanje v Excel." },
        { status: 400 }
      );
    }

    let docsJson: unknown;
    try {
      docsJson = JSON.parse(docsRaw);
    } catch {
      return NextResponse.json(
        { error: "Seznam dokumentov ni veljaven JSON." },
        { status: 400 }
      );
    }

    const parsedDocs = ExportExcelRequestSchema.safeParse({
      documents: docsJson,
    });
    if (!parsedDocs.success) {
      return NextResponse.json(
        {
          error:
            parsedDocs.error.issues[0]?.message ??
            "Podatki dokumentov za izvoz niso veljavni.",
        },
        { status: 400 }
      );
    }

    const arrayBuffer = await fileEntry.arrayBuffer();
    const validation = validateXlsxBuffer(
      Buffer.from(arrayBuffer),
      fileEntry.name
    );
    if (!validation.valid) {
      return NextResponse.json(
        { error: validation.error ?? "Neveljavna Excel datoteka." },
        { status: 400 }
      );
    }

    const workbook = new ExcelJS.Workbook();
    try {
      await workbook.xlsx.load(arrayBuffer);
    } catch {
      return NextResponse.json(
        { error: "Obstoječe Excel datoteke ni bilo mogoče prebrati." },
        { status: 400 }
      );
    }

    const sheet = workbook.worksheets[0];
    if (!sheet) {
      return NextResponse.json(
        { error: "Obstoječa Excel datoteka ne vsebuje nobenega delovnega lista." },
        { status: 400 }
      );
    }

    const templateRaw = formData.get("filenameTemplate");
    const caseStyleRaw = formData.get("filenameCaseStyle");
    const customTemplate =
      typeof templateRaw === "string" ? templateRaw.trim().slice(0, 240) : "";
    const caseStyle: FilenameCaseStyle =
      typeof caseStyleRaw === "string" &&
      (FILENAME_CASE_STYLES as readonly string[]).includes(caseStyleRaw)
        ? (caseStyleRaw as FilenameCaseStyle)
        : "as_is";
    const filenameOptions: FilenameRenderOptions | undefined = customTemplate
      ? { customTemplate, caseStyle }
      : undefined;

    const lastRowNumber = findLastDataRowNumber(sheet);
    const templateRow =
      lastRowNumber > 1 ? sheet.getRow(lastRowNumber) : null;

    parsedDocs.data.documents.forEach((doc, index) => {
      const targetRow = sheet.getRow(lastRowNumber + 1 + index);
      const values = buildDocumentRowValues(doc, filenameOptions);
      values.forEach((val, colIdx) => {
        targetRow.getCell(colIdx + 1).value = val;
      });
      styleDataRow(targetRow, index % 2 === 1, false, templateRow);
      targetRow.commit();
    });

    const outBuffer = await workbook.xlsx.writeBuffer();
    const stem = buildAsciiAttachmentStem(fileEntry.name);

    return new NextResponse(Buffer.from(outBuffer), {
      status: 200,
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": `attachment; filename="${stem}_posodobljeno_${today}.xlsx"`,
        "Cache-Control": "no-store",
      },
    });
  }

  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json(
      { error: "Neveljavna JSON zahteva." },
      { status: 400 }
    );
  }

  const parsed = ExportExcelRequestSchema.safeParse(body);
  if (!parsed.success) {
    return NextResponse.json(
      {
        error:
          parsed.error.issues[0]?.message ??
          "Podatki dokumentov za izvoz niso veljavni.",
      },
      { status: 400 }
    );
  }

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

  sheet.autoFilter = "A1:Q1";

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

  const jsonCustomTemplate = parsed.data.filenameTemplate?.trim() || "";
  const jsonFilenameOptions: FilenameRenderOptions | undefined =
    jsonCustomTemplate
      ? {
          customTemplate: jsonCustomTemplate,
          caseStyle: parsed.data.filenameCaseStyle ?? "as_is",
        }
      : undefined;

  parsed.data.documents.forEach((doc, index) => {
    const values = buildDocumentRowValues(doc, jsonFilenameOptions);
    const row = sheet.addRow(values);
    styleDataRow(row, index % 2 === 1, true);
  });

  const buffer = await workbook.xlsx.writeBuffer();

  return new NextResponse(Buffer.from(buffer), {
    status: 200,
    headers: {
      "Content-Type":
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="INPRO_GROUP_evidenca_${today}.xlsx"`,
      "Cache-Control": "no-store",
    },
  });
}
