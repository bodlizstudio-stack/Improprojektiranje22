import { NextRequest, NextResponse } from "next/server";
import {
  computeDatumA,
  computeMesecObracuna,
  DocumentMetadataSchema,
  FILENAME_CASE_STYLES,
  generateDocumentFilename,
  type FilenameCaseStyle,
  type FilenameRenderOptions,
} from "@/lib/schemas/document";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import { validateUploadedDocumentBuffer } from "@/lib/security/pdf-validator";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import {
  deletePdfFromLocalArchive,
  savePdfToLocalArchive,
} from "@/lib/storage/local-archive";
import {
  listLocalDocuments,
  upsertLocalDocument,
} from "@/lib/storage/local-ledger";
import { writeLocalServerSettings } from "@/lib/storage/local-settings";

export const runtime = "nodejs";

export async function GET(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  if (isBrowserOnlyStorage()) {
    return NextResponse.json({
      documents: [],
      nextId: null,
      storageMode: "browser",
    });
  }

  try {
    const { documents, nextId } = await listLocalDocuments();
    return NextResponse.json({ documents, nextId });
  } catch {
    return NextResponse.json(
      { error: "Branje lokalne evidence ni uspelo." },
      { status: 500 }
    );
  }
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

  const limitResult = checkRateLimit(
    `documents-write:${getClientIp(request)}`,
    120,
    60 * 1000
  );
  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Preveč zahtev za shranjevanje dokumentov. Poskusite znova čez ${limitResult.retryAfterSeconds} sekund.`,
      },
      {
        status: 429,
        headers: { "Retry-After": String(limitResult.retryAfterSeconds) },
      }
    );
  }

  if (isBrowserOnlyStorage()) {
    return NextResponse.json(
      {
        error:
          "V spletnem načinu se dokumenti hranijo v brskalniku in ne na strežniškem disku.",
      },
      { status: 400 }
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
      { error: "Manjka datoteka za arhiviranje." },
      { status: 400 }
    );
  }

  const documentRaw = formData.get("document");
  if (typeof documentRaw !== "string") {
    return NextResponse.json(
      { error: "Manjkajo metapodatki dokumenta." },
      { status: 400 }
    );
  }

  let documentJson: unknown;
  try {
    documentJson = JSON.parse(documentRaw);
  } catch {
    return NextResponse.json(
      { error: "Metapodatki dokumenta niso veljaven JSON." },
      { status: 400 }
    );
  }

  const parsedDoc = DocumentMetadataSchema.safeParse(documentJson);
  if (!parsedDoc.success) {
    return NextResponse.json(
      {
        error:
          parsedDoc.error.issues[0]?.message ??
          "Metapodatki dokumenta niso veljavni.",
      },
      { status: 400 }
    );
  }

  const buffer = Buffer.from(await fileEntry.arrayBuffer());
  const fileCheck = validateUploadedDocumentBuffer(buffer, fileEntry.name);
  if (
    !fileCheck.valid ||
    (fileCheck.isPdf && !fileCheck.isEmpty && !fileCheck.hasValidPdfHeader)
  ) {
    return NextResponse.json(
      { error: fileCheck.error ?? "Datoteka ni dovoljena." },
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

  const doc = parsedDoc.data;
  const datumA = doc.datumA || computeDatumA(doc.datumPrejema);
  const mesecObracuna =
    computeMesecObracuna(doc.datumPrejema) || doc.mesecObracuna;
  const resolvedExtension =
    doc.fileExtension || fileCheck.extension || ".pdf";
  const normalizedDoc = {
    ...doc,
    datumA,
    mesecObracuna,
    fileExtension: resolvedExtension,
  };
  const generatedFileName = generateDocumentFilename(
    normalizedDoc,
    filenameOptions
  );

  const warnings: string[] = [];

  // 1. Shranjevanje PDF v lokalno/Drive datumsko mapo
  const localRes = await savePdfToLocalArchive(
    doc.datumPrejema,
    generatedFileName,
    buffer
  );
  const savedLocalRelPath = localRes.ok ? localRes.relativePath : null;
  if (!localRes.ok) {
    warnings.push(localRes.warning);
  }

  // 2. Atomski zapis metapodatkov v lokalno evidenco (./data/evidenca.json)
  try {
    const { record, previousRecord, nextId } = await upsertLocalDocument({
      metadata: normalizedDoc,
      originalFileName: fileEntry.name,
      generatedFileName,
      localArchiveRelPath: savedLocalRelPath,
      fileSizeBytes: buffer.byteLength,
    });

    await writeLocalServerSettings({ nextId }).catch(() => {});

    if (
      previousRecord?.localArchiveRelPath &&
      savedLocalRelPath &&
      previousRecord.localArchiveRelPath !== savedLocalRelPath
    ) {
      await deletePdfFromLocalArchive(previousRecord.localArchiveRelPath);
    }

    return NextResponse.json({
      ok: true,
      id: record.id,
      document: record,
      nextId,
      generatedFileName,
      localArchiveRelPath: record.localArchiveRelPath,
      persisted: {
        localLedger: true,
        localArchive: localRes.ok,
      },
      warnings,
    });
  } catch {
    return NextResponse.json(
      {
        error: "Shranjevanje v lokalno evidenco ni uspelo.",
        localArchiveRelPath: savedLocalRelPath,
        warnings,
      },
      { status: 500 }
    );
  }
}
