import ExcelJS from "exceljs";
import { NextRequest, NextResponse } from "next/server";
import {
  detectHeaderRowInSheet,
  extractExcelNumericId,
  findIdColumnNumber,
  inspectIssueDateColumn,
  isExcelRowNonEmpty,
  DOCUMENT_DATE_COLUMN_HEADER,
} from "@/lib/excel-export";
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
    `import-excel:${clientIp}`,
    30,
    60 * 1000
  );
  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Presežena omejitev uvozov. Počakajte ${limitResult.retryAfterSeconds} sekund.`,
      },
      {
        status: 429,
        headers: { "Retry-After": String(limitResult.retryAfterSeconds) },
      }
    );
  }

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
      { error: "Manjka Excel (.xlsx) datoteka." },
      { status: 400 }
    );
  }

  const arrayBuffer = await fileEntry.arrayBuffer();
  const buffer = Buffer.from(arrayBuffer);

  const validation = validateXlsxBuffer(buffer, fileEntry.name);
  if (!validation.valid) {
    return NextResponse.json(
      { error: validation.error ?? "Neveljavna Excel datoteka." },
      { status: 400 }
    );
  }

  try {
    await inspectZipArchiveLimits(buffer, OOXML_ZIP_GUARD_OPTIONS);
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
      { error: "Excel datoteke ni bilo mogoče prebrati. Preverite, ali je veljavna datoteka .xlsx." },
      { status: 400 }
    );
  }

  const sheet = workbook.worksheets[0];
  if (!sheet) {
    return NextResponse.json(
      { error: "Naložena Excel datoteka ne vsebuje nobenega delovnega lista." },
      { status: 400 }
    );
  }

  const row1HasHeader = detectHeaderRowInSheet(sheet);
  const idColNumber = findIdColumnNumber(sheet, row1HasHeader);
  const issueDateColInfo = inspectIssueDateColumn(sheet, row1HasHeader);

  let existingRows = 0;
  let maxId: number | null = null;

  sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (!isExcelRowNonEmpty(row)) return;
    if (rowNumber === 1 && row1HasHeader) return;

    existingRows += 1;
    const candidateId = extractExcelNumericId(row.getCell(idColNumber).value);
    if (candidateId !== null && (maxId === null || candidateId > maxId)) {
      maxId = candidateId;
    }
  });

  const nextId = maxId !== null ? maxId + 1 : 70001;

  return NextResponse.json({
    fileName: fileEntry.name,
    sheetName: sheet.name,
    existingRows,
    maxId,
    nextId,
    headerCount: issueDateColInfo.headerCount,
    hasIssueDateColumn: !issueDateColInfo.willAddColumn,
    issueDateColumnHeader:
      issueDateColInfo.header ?? DOCUMENT_DATE_COLUMN_HEADER,
    issueDateColumnNumber: issueDateColInfo.targetColumnNumber,
    issueDateColumnLetter: issueDateColInfo.targetColumnLetter,
    willAddIssueDateColumn: issueDateColInfo.willAddColumn,
  });
}
