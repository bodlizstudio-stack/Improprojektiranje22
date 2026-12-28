import { NextRequest, NextResponse } from "next/server";
import {
  computeDatumA,
  computeMesecObracuna,
  DEFAULT_COMPANIES,
  DocumentMetadataSchema,
  FILENAME_CASE_STYLES,
  generateDocumentFilename,
  type FilenameCaseStyle,
  type FilenameRenderOptions,
} from "@/lib/schemas/document";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import { extractSafeFileExtension } from "@/lib/security/pdf-validator";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import {
  buildArchiveRelativePath,
  deletePdfFromLocalArchive,
  movePdfInLocalArchive,
} from "@/lib/storage/local-archive";
import {
  deleteLocalDocument,
  findLocalDocument,
  isValidDocumentIdentifier,
  updateLocalDocument,
} from "@/lib/storage/local-ledger";
import { writeLocalServerSettings } from "@/lib/storage/local-settings";

export const runtime = "nodejs";

export async function GET(
  request: NextRequest,
  context: { params: Promise<{ id: string }> }
) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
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

  const { id } = await context.params;
  if (!isValidDocumentIdentifier(id)) {
    return NextResponse.json(
      { error: "Neveljaven identifikator dokumenta." },
      { status: 400 }
    );
  }

  const record = await findLocalDocument(id);
  if (!record) {
    return NextResponse.json(
      { error: "Dokument ni najden." },
      { status: 404 }
    );
  }

  return NextResponse.json({ document: record });
}

export async function PATCH(
  request: NextRequest,
  context: { params: Promise<{ id: string }> }
) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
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

  const { id } = await context.params;
  if (!isValidDocumentIdentifier(id)) {
    return NextResponse.json(
      { error: "Neveljaven identifikator dokumenta." },
      { status: 400 }
    );
  }

  let rawBody: unknown;
  try {
    rawBody = await request.json();
  } catch {
    return NextResponse.json(
      { error: "Neveljavna JSON zahteva." },
      { status: 400 }
    );
  }

  if (!rawBody || typeof rawBody !== "object") {
    return NextResponse.json(
      { error: "Manjkajo podatki za posodobitev." },
      { status: 400 }
    );
  }

  const bodyObj = rawBody as Record<string, unknown>;
  const patchObj =
    bodyObj.metadata && typeof bodyObj.metadata === "object"
      ? (bodyObj.metadata as Record<string, unknown>)
      : bodyObj;

  const existing = await findLocalDocument(id);
  if (!existing) {
    return NextResponse.json(
      { error: "Dokument ni najden." },
      { status: 404 }
    );
  }

  const patchPodjetje =
    typeof patchObj.podjetje === "string"
      ? patchObj.podjetje.trim()
      : existing.podjetje;
  const resolvedSifra =
    typeof patchObj.sifraPodjetja === "string" && patchObj.sifraPodjetja.trim()
      ? patchObj.sifraPodjetja.trim()
      : DEFAULT_COMPANIES.find(
          (c) => c.name.toUpperCase() === patchPodjetje.toUpperCase()
        )?.code ?? existing.sifraPodjetja;

  const mergedCandidate = {
    id: patchObj.id ?? existing.docId,
    datumA: patchObj.datumA ?? existing.datumA,
    datumPrejema: patchObj.datumPrejema ?? existing.datumPrejema,
    datumDokumenta:
      patchObj.datumDokumenta ?? existing.datumDokumenta ?? "",
    mesecObracuna: patchObj.mesecObracuna ?? existing.mesecObracuna,
    vrstaDokumenta: patchObj.vrstaDokumenta ?? existing.vrstaDokumenta,
    podjetje: patchPodjetje,
    sifraPodjetja: resolvedSifra,
    stInterneFakture:
      patchObj.stInterneFakture ?? existing.stInterneFakture,
    stDobaviteljeveFakture:
      patchObj.stDobaviteljeveFakture ?? existing.stDobaviteljeveFakture,
    naslovnik: patchObj.naslovnik ?? existing.naslovnik,
    vrstaStoritve: patchObj.vrstaStoritve ?? existing.vrstaStoritve,
    neto: patchObj.neto !== undefined ? patchObj.neto : existing.neto,
    ddv: patchObj.ddv !== undefined ? patchObj.ddv : existing.ddv,
    bruto: patchObj.bruto !== undefined ? patchObj.bruto : existing.bruto,
    valuta: patchObj.valuta ?? existing.valuta ?? "EUR",
    placano: patchObj.placano ?? existing.placano,
    zalozenaSredstva:
      patchObj.zalozenaSredstva ?? existing.zalozenaSredstva,
    vkljuciVTerminskiPlan:
      typeof patchObj.vkljuciVTerminskiPlan === "boolean"
        ? patchObj.vkljuciVTerminskiPlan
        : Boolean(existing.vkljuciVTerminskiPlan),
    imeDatotekePoMeri:
      typeof patchObj.imeDatotekePoMeri === "string"
        ? patchObj.imeDatotekePoMeri
        : existing.imeDatotekePoMeri ?? "",
    fileExtension:
      patchObj.fileExtension ??
      existing.fileExtension ??
      (extractSafeFileExtension(existing.originalFileName) || ".pdf"),
  };

  if (
    mergedCandidate.vrstaDokumenta === "POŠTA" ||
    mergedCandidate.vrstaDokumenta === "DOPIS"
  ) {
    mergedCandidate.stInterneFakture = "";
    mergedCandidate.stDobaviteljeveFakture = "";
  }

  const parsedMeta = DocumentMetadataSchema.safeParse(mergedCandidate);
  if (!parsedMeta.success) {
    return NextResponse.json(
      {
        error:
          parsedMeta.error.issues[0]?.message ??
          "Posodobljeni podatki niso veljavni.",
      },
      { status: 400 }
    );
  }

  const validMeta = parsedMeta.data;
  const datumA = computeDatumA(validMeta.datumPrejema) || validMeta.datumA;
  const mesecObracuna =
    computeMesecObracuna(validMeta.datumPrejema) || validMeta.mesecObracuna;

  const customTemplate =
    typeof bodyObj.filenameTemplate === "string"
      ? bodyObj.filenameTemplate.trim().slice(0, 240)
      : "";
  const caseStyle: FilenameCaseStyle =
    typeof bodyObj.filenameCaseStyle === "string" &&
    (FILENAME_CASE_STYLES as readonly string[]).includes(
      bodyObj.filenameCaseStyle
    )
      ? (bodyObj.filenameCaseStyle as FilenameCaseStyle)
      : "as_is";
  const filenameOptions: FilenameRenderOptions | undefined = customTemplate
    ? { customTemplate, caseStyle }
    : undefined;

  const newGeneratedFileName = generateDocumentFilename(
    { ...validMeta, datumA, mesecObracuna },
    filenameOptions
  );

  const warnings: string[] = [];
  const oldRelPath =
    existing.localArchiveRelPath ||
    buildArchiveRelativePath(existing.datumPrejema, existing.generatedFileName);

  const moveResult = await movePdfInLocalArchive(
    oldRelPath,
    validMeta.datumPrejema,
    newGeneratedFileName
  );
  if (!moveResult.ok && moveResult.warning) {
    warnings.push(moveResult.warning);
  }

  const updated = await updateLocalDocument(existing.id, (current) => ({
    ...current,
    docId: validMeta.id,
    datumA,
    datumPrejema: validMeta.datumPrejema,
    datumDokumenta: validMeta.datumDokumenta ?? "",
    mesecObracuna,
    vrstaDokumenta: validMeta.vrstaDokumenta,
    podjetje: validMeta.podjetje,
    sifraPodjetja: validMeta.sifraPodjetja,
    stInterneFakture: validMeta.stInterneFakture,
    stDobaviteljeveFakture: validMeta.stDobaviteljeveFakture,
    naslovnik: validMeta.naslovnik,
    vrstaStoritve: validMeta.vrstaStoritve,
    neto: validMeta.neto,
    ddv: validMeta.ddv,
    bruto: validMeta.bruto,
    valuta: validMeta.valuta,
    placano: validMeta.placano,
    zalozenaSredstva: validMeta.zalozenaSredstva,
    vkljuciVTerminskiPlan: Boolean(validMeta.vkljuciVTerminskiPlan),
    imeDatotekePoMeri: validMeta.imeDatotekePoMeri ?? "",
    fileExtension: validMeta.fileExtension || current.fileExtension,
    generatedFileName: newGeneratedFileName,
    localArchiveRelPath: moveResult.relativePath,
  }));

  if (!updated) {
    return NextResponse.json(
      { error: "Dokument ni najden." },
      { status: 404 }
    );
  }

  await writeLocalServerSettings({ nextId: updated.nextId }).catch(() => {});

  return NextResponse.json({
    ok: true,
    document: updated.record,
    nextId: updated.nextId,
    warnings,
  });
}

export async function DELETE(
  request: NextRequest,
  context: { params: Promise<{ id: string }> }
) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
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

  const { id } = await context.params;
  if (!isValidDocumentIdentifier(id)) {
    return NextResponse.json(
      { error: "Neveljaven identifikator dokumenta." },
      { status: 400 }
    );
  }

  const { removed, nextId } = await deleteLocalDocument(id);
  if (!removed) {
    return NextResponse.json(
      { error: "Dokument ni najden." },
      { status: 404 }
    );
  }

  const warnings: string[] = [];
  const localRelPath =
    removed.localArchiveRelPath ||
    buildArchiveRelativePath(removed.datumPrejema, removed.generatedFileName);
  const localRes = await deletePdfFromLocalArchive(localRelPath);
  if (localRes.warning) {
    warnings.push(localRes.warning);
  }

  return NextResponse.json({
    ok: true,
    deleted: {
      localLedger: true,
      localArchive: localRes.deleted,
    },
    nextId,
    warnings,
  });
}
