import { NextRequest, NextResponse } from "next/server";
import {
  ExportZipDraftManifestSchema,
  ExportZipJsonRequestSchema,
  ExportZipManifestSchema,
  FILENAME_CASE_STYLES,
  getTodaySlovenianDate,
  isValidSlovenianDate,
  type FilenameCaseStyle,
  type FilenameRenderOptions,
} from "@/lib/schemas/document";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import { validateUploadedDocumentBuffer } from "@/lib/security/pdf-validator";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import {
  buildArchiveRelativePath,
  readPdfFromLocalArchive,
} from "@/lib/storage/local-archive";
import {
  listLocalDocuments,
  type LocalDocumentRecord,
} from "@/lib/storage/local-ledger";
import { buildRenamedZipArchive, type ZipDocumentEntry } from "@/lib/zip-builder";

export const runtime = "nodejs";

function resolveFilenameOptions(
  templateRaw?: string | null,
  caseStyleRaw?: string | null
): FilenameRenderOptions | undefined {
  const customTemplate =
    typeof templateRaw === "string" ? templateRaw.trim().slice(0, 240) : "";
  if (!customTemplate) return undefined;
  const caseStyle: FilenameCaseStyle =
    typeof caseStyleRaw === "string" &&
    (FILENAME_CASE_STYLES as readonly string[]).includes(caseStyleRaw)
      ? (caseStyleRaw as FilenameCaseStyle)
      : "as_is";
  return { customTemplate, caseStyle };
}

function resolveBatchDate(raw?: string | null): string {
  if (typeof raw === "string" && isValidSlovenianDate(raw.trim())) {
    return raw.trim();
  }
  return getTodaySlovenianDate();
}

async function buildArchiveZipResponse({
  documentIds,
  batchDate,
  filenameTemplate,
  filenameCaseStyle,
}: {
  documentIds?: string[];
  batchDate?: string | null;
  filenameTemplate?: string | null;
  filenameCaseStyle?: string | null;
}): Promise<NextResponse> {
  if (isBrowserOnlyStorage()) {
    return NextResponse.json(
      {
        error:
          "V spletnem načinu se ZIP arhiv sestavi neposredno v brskalniku.",
      },
      { status: 400 }
    );
  }

  const { documents } = await listLocalDocuments();
  let selectedRecords: LocalDocumentRecord[] = documents;

  if (documentIds && documentIds.length > 0) {
    const byId = new Map<string, LocalDocumentRecord>();
    for (const rec of documents) {
      byId.set(rec.id, rec);
      byId.set(String(rec.docId), rec);
    }
    const matched: LocalDocumentRecord[] = [];
    const seen = new Set<string>();
    for (const requestedId of documentIds) {
      const rec = byId.get(requestedId);
      if (rec && !seen.has(rec.id)) {
        seen.add(rec.id);
        matched.push(rec);
      }
    }
    selectedRecords = matched;
  }

  if (selectedRecords.length === 0) {
    return NextResponse.json(
      { error: "V arhivu ni izbranih dokumentov za ZIP izvoz." },
      { status: 404 }
    );
  }

  const entries: ZipDocumentEntry[] = [];
  const skippedDocs: string[] = [];
  for (const record of selectedRecords) {
    const relPath =
      record.localArchiveRelPath ||
      buildArchiveRelativePath(record.datumPrejema, record.generatedFileName);
    const fileBuffer = await readPdfFromLocalArchive(relPath);
    if (!fileBuffer) {
      console.warn(
        `[export-zip] Preskočena manjkajoča datoteka v arhivu za dokument #${record.docId} (${record.id}): ${relPath}`
      );
      skippedDocs.push(`#${record.docId} (${record.originalFileName})`);
      continue;
    }
    entries.push({
      document: {
        id: record.docId,
        datumA: record.datumA,
        datumPrejema: record.datumPrejema,
        mesecObracuna: record.mesecObracuna,
        vrstaDokumenta: record.vrstaDokumenta,
        podjetje: record.podjetje,
        sifraPodjetja: record.sifraPodjetja,
        stInterneFakture: record.stInterneFakture,
        stDobaviteljeveFakture: record.stDobaviteljeveFakture,
        naslovnik: record.naslovnik,
        vrstaStoritve: record.vrstaStoritve,
        neto: record.neto,
        ddv: record.ddv,
        bruto: record.bruto,
        placano: record.placano,
        zalozenaSredstva: record.zalozenaSredstva,
        fileExtension: record.fileExtension,
      },
      originalFileName: record.originalFileName,
      bytes: new Uint8Array(fileBuffer),
    });
  }

  if (entries.length === 0) {
    const sampleMissing = skippedDocs.slice(0, 5).join(", ");
    return NextResponse.json(
      {
        error: `Nobena izmed izbranih datotek ni na voljo v lokalnem arhivu (${sampleMissing}).`,
      },
      { status: 404 }
    );
  }

  const filenameOptions = resolveFilenameOptions(
    filenameTemplate,
    filenameCaseStyle
  );
  const { zip } = buildRenamedZipArchive(entries, filenameOptions);
  const zipBuffer = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  const zipDownloadName = `INPRO_GROUP_preimenovani_${resolveBatchDate(batchDate)}.zip`;
  const headers: Record<string, string> = {
    "Content-Type": "application/zip",
    "Content-Disposition": `attachment; filename="${zipDownloadName}"`,
    "Cache-Control": "no-store",
    "X-Zip-Included-Count": String(entries.length),
    "X-Zip-Skipped-Count": String(skippedDocs.length),
  };
  if (skippedDocs.length > 0) {
    headers["X-Zip-Skipped-Docs"] = encodeURIComponent(skippedDocs.join(", "));
  }

  return new NextResponse(new Uint8Array(zipBuffer), {
    status: 200,
    headers,
  });
}

export async function GET(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  const idsParam = request.nextUrl.searchParams.get("ids")?.trim();
  const documentIds = idsParam
    ? idsParam
        .split(",")
        .map((s) => s.trim())
        .filter(Boolean)
    : undefined;

  return buildArchiveZipResponse({
    documentIds,
    batchDate: request.nextUrl.searchParams.get("batchDate"),
    filenameTemplate: request.nextUrl.searchParams.get("filenameTemplate"),
    filenameCaseStyle: request.nextUrl.searchParams.get("filenameCaseStyle"),
  });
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

  if (contentType.includes("application/json")) {
    let jsonBody: unknown;
    try {
      jsonBody = await request.json();
    } catch (err) {
      console.error("[export-zip] JSON parse error:", err);
      return NextResponse.json(
        { error: "Neveljavno JSON telo zahteve za ZIP izvoz." },
        { status: 400 }
      );
    }

    const parsedJson = ExportZipJsonRequestSchema.safeParse(jsonBody);
    if (!parsedJson.success) {
      console.error(
        "[export-zip] JSON validation error:",
        parsedJson.error.issues
      );
      return NextResponse.json(
        {
          error:
            parsedJson.error.issues[0]?.message ??
            "Neveljavni parametri za ZIP izvoz.",
        },
        { status: 400 }
      );
    }

    return buildArchiveZipResponse({
      documentIds: parsedJson.data.documentIds,
      batchDate: parsedJson.data.batchDate,
      filenameTemplate: parsedJson.data.filenameTemplate,
      filenameCaseStyle: parsedJson.data.filenameCaseStyle,
    });
  }

  let formData: FormData;
  try {
    formData = await request.formData();
  } catch (err) {
    console.error("[export-zip] FormData parse error:", err);
    const reason =
      err instanceof Error && err.message ? err.message : "neznana napaka";
    const isBodyTooLarge = /size|limit|exceeded|length|10mb|body/i.test(reason);
    return NextResponse.json(
      {
        error: isBodyTooLarge
          ? `Paket datotek presega dovoljeno velikost zahteve (${reason}).`
          : `Branje poslanih podatkov obrazca za ZIP izvoz ni uspelo (${reason}).`,
      },
      { status: isBodyTooLarge ? 413 : 400 }
    );
  }

  const manifestRaw = formData.get("manifest");
  if (typeof manifestRaw !== "string") {
    console.error("[export-zip] Missing manifest field in FormData.");
    return NextResponse.json(
      { error: "Manjka manifest dokumentov." },
      { status: 400 }
    );
  }

  let manifestJson: unknown;
  try {
    manifestJson = JSON.parse(manifestRaw);
  } catch (err) {
    console.error("[export-zip] Manifest JSON parse error:", err);
    return NextResponse.json(
      { error: "Manifest dokumentov ni veljaven JSON." },
      { status: 400 }
    );
  }

  const allowDrafts = formData.get("allowDrafts") === "1";
  const parsedManifest = allowDrafts
    ? ExportZipDraftManifestSchema.safeParse(manifestJson)
    : ExportZipManifestSchema.safeParse(manifestJson);
  if (!parsedManifest.success) {
    console.error(
      "[export-zip] Manifest validation error:",
      parsedManifest.error.issues
    );
    const firstIssue = parsedManifest.error.issues[0];
    const issuePath =
      firstIssue && firstIssue.path.length > 0
        ? ` (${firstIssue.path.join(".")})`
        : "";
    return NextResponse.json(
      {
        error: firstIssue
          ? `${firstIssue.message}${issuePath}`
          : "Podatki dokumentov za ZIP izvoz niso veljavni.",
      },
      { status: 400 }
    );
  }

  const entries: ZipDocumentEntry[] = [];
  for (const item of parsedManifest.data) {
    const fileEntry = formData.get(item.fileKey);
    if (!(fileEntry instanceof File)) {
      console.error(
        `[export-zip] Missing fileKey="${item.fileKey}" for document #${item.document.id}.`
      );
      return NextResponse.json(
        {
          error: `Manjka datoteka za dokument ID ${item.document.id}.`,
        },
        { status: 400 }
      );
    }

    const buffer = Buffer.from(await fileEntry.arrayBuffer());
    const validation = validateUploadedDocumentBuffer(buffer, fileEntry.name);
    if (!validation.valid) {
      console.error(
        `[export-zip] Invalid uploaded file for document #${item.document.id}: ${validation.error}`
      );
      return NextResponse.json(
        {
          error: `Dokument ID ${item.document.id}: ${validation.error}`,
        },
        { status: 400 }
      );
    }

    entries.push({
      document: {
        ...item.document,
        fileExtension:
          item.document.fileExtension || validation.extension || ".pdf",
      },
      originalFileName: fileEntry.name,
      bytes: new Uint8Array(buffer),
    });
  }

  const templateRaw = formData.get("filenameTemplate");
  const caseStyleRaw = formData.get("filenameCaseStyle");
  const filenameOptions = resolveFilenameOptions(
    typeof templateRaw === "string" ? templateRaw : undefined,
    typeof caseStyleRaw === "string" ? caseStyleRaw : undefined
  );

  const { zip } = buildRenamedZipArchive(entries, filenameOptions);
  const zipBuffer = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  const batchDateRaw = formData.get("batchDate");
  const zipDownloadName = `INPRO_GROUP_preimenovani_${resolveBatchDate(
    typeof batchDateRaw === "string" ? batchDateRaw : undefined
  )}.zip`;

  return new NextResponse(new Uint8Array(zipBuffer), {
    status: 200,
    headers: {
      "Content-Type": "application/zip",
      "Content-Disposition": `attachment; filename="${zipDownloadName}"`,
      "Cache-Control": "no-store",
    },
  });
}
