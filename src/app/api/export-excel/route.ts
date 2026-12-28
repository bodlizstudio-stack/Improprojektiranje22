import ExcelJS from "exceljs";
import { NextRequest, NextResponse } from "next/server";
import {
  buildExcelWorkbook,
  detectHeaderRowInSheet,
  ensureExcelColumnWidths,
  ensureIssueDateColumnInSheet,
  excelColumnNumberToLetter,
  findLastDataRowNumber,
  findLastHeaderColumnNumber,
  styleDataRow,
  writeDocumentRowToSheet,
} from "@/lib/excel-export";
import {
  ExportExcelRequestSchema,
  FILENAME_CASE_STYLES,
  type FilenameCaseStyle,
  type FilenameRenderOptions,
} from "@/lib/schemas/document";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import {
  OOXML_ZIP_GUARD_OPTIONS,
  validateXlsxBuffer,
} from "@/lib/security/xlsx-validator";
import { inspectZipArchiveLimits, ZipLimitError } from "@/lib/security/zip-guard";

export const runtime = "nodejs";
export const maxDuration = 60;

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

  const clientIp = getClientIp(request);
  const limitResult = checkRateLimit(
    `export-excel:${clientIp}`,
    30,
    60 * 1000
  );
  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Presežena omejitev izvozov. Počakajte ${limitResult.retryAfterSeconds} sekund.`,
      },
      {
        status: 429,
        headers: { "Retry-After": String(limitResult.retryAfterSeconds) },
      }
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
    const xlsxBuffer = Buffer.from(arrayBuffer);
    const validation = validateXlsxBuffer(xlsxBuffer, fileEntry.name);
    if (!validation.valid) {
      return NextResponse.json(
        { error: validation.error ?? "Neveljavna Excel datoteka." },
        { status: 400 }
      );
    }

    try {
      await inspectZipArchiveLimits(xlsxBuffer, OOXML_ZIP_GUARD_OPTIONS);
    } catch (err) {
      return NextResponse.json(
        {
          error:
            err instanceof ZipLimitError
              ? err.message
              : "Excel datoteka presega varnostne omejitve arhiva.",
        },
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

    const hasHeaderRow = detectHeaderRowInSheet(sheet);
    const {
      columnNumber: issueDateColNumber,
      added: addedIssueDateColumn,
      maxColNumber,
    } = ensureIssueDateColumnInSheet(sheet, hasHeaderRow);

    const lastRowNumber = findLastDataRowNumber(sheet);
    const templateRow =
      lastRowNumber > 1 ? sheet.getRow(lastRowNumber) : null;
    const issueDateTemplateCell = templateRow
      ? templateRow.getCell(issueDateColNumber)
      : null;

    parsedDocs.data.documents.forEach((doc, index) => {
      const targetRow = sheet.getRow(lastRowNumber + 1 + index);
      const headerCount = hasHeaderRow
        ? findLastHeaderColumnNumber(sheet.getRow(1))
        : 18;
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
    const stem = buildAsciiAttachmentStem(fileEntry.name);

    return new NextResponse(Buffer.from(outBuffer), {
      status: 200,
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": `attachment; filename="${stem}_posodobljeno_${today}.xlsx"`,
        "X-Excel-Issue-Date-Column": excelColumnNumberToLetter(issueDateColNumber),
        "X-Excel-Issue-Date-Added": addedIssueDateColumn ? "1" : "0",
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

  const jsonCustomTemplate = parsed.data.filenameTemplate?.trim() || "";
  const jsonFilenameOptions: FilenameRenderOptions | undefined =
    jsonCustomTemplate
      ? {
          customTemplate: jsonCustomTemplate,
          caseStyle: parsed.data.filenameCaseStyle ?? "as_is",
        }
      : undefined;

  const workbook = buildExcelWorkbook(parsed.data.documents, jsonFilenameOptions);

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
