import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { extractText } from "unpdf";
import { buildRenamedZipArchive } from "../src/lib/zip-builder";
import { extractWithMockAdapter } from "../src/lib/ai/mock-adapter";
import { parseNamingRuleLocally } from "../src/lib/ai/naming-rule";
import { normalizeRawExtractionToResult } from "../src/lib/ai/normalize";
import { buildExtractionSystemPrompt } from "../src/lib/ai/prompt";
import { createDemoPdfFiles } from "../src/lib/demo-pdfs";
import {
  AiRawExtractionSchema,
  checkInvoiceMath,
  computeDatumA,
  computeMesecObracuna,
  DEFAULT_COMPANIES,
  DEFAULT_FILENAME_RULE,
  deriveDateFields,
  DocumentMetadataSchema,
  ExportZipDraftManifestSchema,
  ExportZipJsonRequestSchema,
  ExportZipManifestSchema,
  formatAmountForFilename,
  generateDocumentFilename,
  getActiveFilenameOptions,
  isoDateToSlovenianDate,
  isOwnCompanyName,
  migrateCompaniesRegistry,
  OWN_COMPANY_RECIPIENT_WARNING,
  sanitizeFilenameSegment,
  slovenianDateToUtcDate,
  truncateServiceDescription,
} from "../src/lib/schemas/document";
import { hashPasswordPbkdf2, verifyPassword, verifyAccessCode } from "../src/lib/security/password";
import {
  buildSessionCookieOptions,
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "../src/lib/security/session";
import {
  getAuthMode,
  getMaxUploadMb,
  getRuntimeModeInfo,
  getStorageMode,
  isBrowserOnlyStorage,
} from "../src/lib/runtime-mode";
import { POST as loginRoutePost } from "../src/app/api/auth/login/route";
import { GET as authModeRouteGet } from "../src/app/api/auth/mode/route";
import {
  getMimeTypeForFileName,
  MAX_PDF_SIZE_BYTES,
  validatePdfBuffer,
  validateUploadedDocumentBuffer,
} from "../src/lib/security/pdf-validator";
import { extractTextFromOfficeOrTextBuffer } from "../src/lib/security/text-extractor";
import {
  getAiUsageSnapshot,
  recordAiUsageEvent,
  updateAiUsageConfig,
} from "../src/lib/storage/ai-usage";
import {
  buildArchiveRelativePath,
  readPdfFromLocalArchive,
  resolveSafeArchivePath,
} from "../src/lib/storage/local-archive";
import {
  archiveAndClearLocalLedger,
  deleteLocalDocument,
  listLocalDocuments,
  updateLocalDocument,
  upsertLocalDocument,
} from "../src/lib/storage/local-ledger";

async function run() {
  console.log("1. Preverjanje datumov in formatiranja zneskov...");
  assert.equal(computeMesecObracuna("12.11.2026"), "1.11.2026");
  assert.equal(computeDatumA("05.09.2025"), "2025-09-05");
  assert.equal(computeMesecObracuna("05.09.2025"), "1.09.2025");
  assert.equal(isoDateToSlovenianDate("2025-09-05"), "05.09.2025");
  assert.deepEqual(deriveDateFields("05.09.2025"), {
    datumA: "2025-09-05",
    datumPrejema: "05.09.2025",
    mesecObracuna: "1.09.2025",
  });
  const utcDate = slovenianDateToUtcDate("05.09.2025");
  assert.ok(utcDate instanceof Date);
  assert.equal(utcDate.toISOString().slice(0, 10), "2025-09-05");

  const septFilename = generateDocumentFilename({
    id: 70010,
    vrstaDokumenta: "P_RAČUN",
    stDobaviteljeveFakture: "123",
    stInterneFakture: "",
    naslovnik: "TEST D.O.O.",
    vrstaStoritve: "STORITEV",
    bruto: 100,
    podjetje: "INPRO GROUP D.O.O.",
    datumPrejema: "05.09.2025",
  });
  assert.ok(
    septFilename.endsWith("_prejeto dne 05.09.2025.pdf"),
    `Pričakovana končnica _prejeto dne 05.09.2025.pdf, dobljeno: ${septFilename}`
  );

  // ExcelJS zapis in branje DATUM A. brez časovnega zamika
  const testWb = new ExcelJS.Workbook();
  const testWs = testWb.addWorksheet("Test");
  const testRow = testWs.addRow([70010, utcDate, "05.09.2025", "1.09.2025"]);
  testRow.getCell(2).numFmt = "yyyy-mm-dd";
  const roundtripBuf = await testWb.xlsx.writeBuffer();
  const readWb = new ExcelJS.Workbook();
  await readWb.xlsx.load(roundtripBuf);
  const readRow = readWb.worksheets[0]!.getRow(1);
  const readDatumA = readRow.getCell(2).value;
  assert.ok(readDatumA instanceof Date);
  assert.equal(readDatumA.toISOString().slice(0, 10), "2025-09-05");
  assert.equal(readRow.getCell(2).numFmt, "yyyy-mm-dd");
  assert.equal(readRow.getCell(3).value, "05.09.2025");
  assert.equal(readRow.getCell(4).value, "1.09.2025");

  assert.equal(formatAmountForFilename(793), "793");
  assert.equal(formatAmountForFilename(14.5), "14,5");
  assert.equal(formatAmountForFilename(14.55), "14,55");
  assert.equal(formatAmountForFilename(null), "");

  console.log("2. Preverjanje sanitizacije in sestavljanja imen datotek...");
  assert.equal(sanitizeFilenameSegment('412/3:test*?"<>|'), "412-3-test------");

  const invoiceName = generateDocumentFilename({
    id: 70001,
    vrstaDokumenta: "P_RAČUN",
    stDobaviteljeveFakture: "412/3",
    stInterneFakture: "",
    naslovnik: "geo-meritve d.o.o.",
    vrstaStoritve: "geodetski načrt",
    bruto: 793,
    podjetje: "INPRO GROUP D.O.O.",
    datumPrejema: "12.11.2026",
  });
  assert.equal(
    invoiceName,
    "70001_P_RAČUN_412-3_GEO-MERITVE D.O.O._GEODETSKI NAČRT_793 EUR_INPRO GROUP D.O.O._prejeto dne 12.11.2026.pdf"
  );

  const dopisName = generateDocumentFilename({
    id: 70002,
    vrstaDokumenta: "DOPIS",
    stDobaviteljeveFakture: "",
    stInterneFakture: "",
    naslovnik: "OBČINA LJUBLJANA",
    vrstaStoritve: "DOPOLNITEV VLOGE ZA ODMERO KOMUNALNEGA PRISPEVKA, TOMAŽ ZUPAN",
    bruto: null,
    podjetje: "INOVATIVNO PROJEKTIRANJE 22",
    datumPrejema: "14.11.2026",
  });
  assert.equal(
    dopisName,
    "70002_DOPIS__OBČINA LJUBLJANA_DOPOLNITEV VLOGE ZA ODMERO KOMUNALNEGA PRISPEVKA, TOMAŽ ZUPAN_ EUR_INOVATIVNO PROJEKTIRANJE 22_prejeto dne 14.11.2026.pdf"
  );

  console.log("3. Preverjanje Zod sheme in matematične kontrole...");
  const badMail = DocumentMetadataSchema.safeParse({
    id: 70003,
    datumPrejema: "12.11.2026",
    mesecObracuna: "1.11.2026",
    vrstaDokumenta: "POŠTA",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    stInterneFakture: "123",
    stDobaviteljeveFakture: "",
    naslovnik: "TEST",
    vrstaStoritve: "TEST",
    neto: null,
    ddv: null,
    bruto: null,
    placano: "",
    zalozenaSredstva: "",
  });
  assert.equal(badMail.success, false);

  const mathBad = checkInvoiceMath(1000, 220, 1250);
  assert.equal(mathBad.valid, false);
  assert.equal(mathBad.expectedBruto, 1220);

  console.log("4. Preverjanje PDF Magic Bytes in omejitve velikosti (50 MB)...");
  assert.equal(MAX_PDF_SIZE_BYTES, 50 * 1024 * 1024);
  assert.equal(
    validatePdfBuffer(Buffer.from("%PDF-1.4\n%test"), "doc.pdf").valid,
    true
  );
  const sixteenMbPdf = Buffer.alloc(16 * 1024 * 1024);
  Buffer.from("%PDF-1.4\n").copy(sixteenMbPdf);
  assert.equal(validatePdfBuffer(sixteenMbPdf, "large16.pdf").valid, true);
  const fiftyOneMbPdf = Buffer.alloc(51 * 1024 * 1024);
  Buffer.from("%PDF-1.4\n").copy(fiftyOneMbPdf);
  assert.equal(validatePdfBuffer(fiftyOneMbPdf, "too-big.pdf").valid, false);
  assert.equal(
    validatePdfBuffer(Buffer.from("MZ\x90\x00fake"), "evil.pdf").valid,
    false
  );
  assert.equal(
    validatePdfBuffer(Buffer.from("%PDF-1.4"), "doc.exe").valid,
    false
  );

  console.log("5. Preverjanje demo PDF-jev z unpdf + mock adapterjem...");
  const demoFiles = createDemoPdfFiles();
  assert.equal(demoFiles.length, 3);

  const extractedTexts: string[] = [];
  for (const file of demoFiles) {
    const buf = Buffer.from(await file.arrayBuffer());
    assert.equal(validatePdfBuffer(buf, file.name).valid, true);
    const parsed = await extractText(new Uint8Array(buf), { mergePages: true });
    const text = Array.isArray(parsed.text)
      ? parsed.text.join("\n")
      : parsed.text;
    assert.ok(text.length > 30, `Demo PDF ${file.name} mora vsebovati besedilo`);
    extractedTexts.push(text);
  }

  const res1 = extractWithMockAdapter({
    text: extractedTexts[0]!,
    fileName: demoFiles[0]!.name,
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(res1.fields.vrstaDokumenta, "P_RAČUN");
  assert.equal(res1.fields.podjetje, "INPRO GROUP D.O.O.");
  assert.equal(res1.fields.sifraPodjetja, "2");
  assert.equal(res1.fields.stDobaviteljeveFakture, "412/3");
  assert.equal(res1.fields.naslovnik, "GEO-MERITVE GEODETSKE STORITVE D.O.O.");
  assert.equal(res1.fields.neto, 650);
  assert.equal(res1.fields.ddv, 143);
  assert.equal(res1.fields.bruto, 793);
  assert.equal(res1.warnings.length, 0);

  const res2 = extractWithMockAdapter({
    text: extractedTexts[1]!,
    fileName: demoFiles[1]!.name,
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(res2.fields.vrstaDokumenta, "DOPIS");
  assert.equal(res2.fields.podjetje, "INOVATIVNO PROJEKTIRANJE 22");
  assert.equal(res2.fields.sifraPodjetja, "4");

  const res3 = extractWithMockAdapter({
    text: extractedTexts[2]!,
    fileName: demoFiles[2]!.name,
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(res3.fields.vrstaDokumenta, "I_RAČUN");
  assert.ok(
    res3.warnings.some((w) => w.includes("ne ujema")),
    "Sample 3 mora sprožiti opozorilo za neto+ddv!=bruto"
  );

  console.log("6. Preverjanje PBKDF2 zgoščevanja gesel...");
  const hash = hashPasswordPbkdf2("TestGeslo123!");
  assert.equal(await verifyPassword("TestGeslo123!", hash), true);
  assert.equal(await verifyPassword("Napacno", hash), false);

  console.log("7. Preverjanje pravil poimenovanja po meri in privzetega načina...");
  const sampleDocForRule = {
    id: 70001,
    vrstaDokumenta: "P_RAČUN" as const,
    stDobaviteljeveFakture: "412/3",
    stInterneFakture: "",
    naslovnik: "geo-meritve d.o.o.",
    vrstaStoritve: "geodetski načrt",
    bruto: 793,
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    datumPrejema: "12.11.2026",
  };
  assert.equal(
    generateDocumentFilename(
      sampleDocForRule,
      getActiveFilenameOptions(DEFAULT_FILENAME_RULE)
    ),
    invoiceName
  );
  assert.equal(
    generateDocumentFilename(sampleDocForRule, {
      customTemplate: "test_{OPIS}_{SIFRA}",
      caseStyle: "as_is",
    }),
    "test_GEODETSKI NAČRT_2.pdf"
  );
  assert.equal(
    generateDocumentFilename(sampleDocForRule, {
      customTemplate: "test_{OPIS}_{SIFRA}",
      caseStyle: "lower",
    }),
    "test_geodetski načrt_2.pdf"
  );
  assert.equal(
    generateDocumentFilename(sampleDocForRule, {
      customTemplate: "../test:a/b_{ID}",
      caseStyle: "as_is",
    }),
    "test-a-b_70001.pdf"
  );
  const parsedRule = parseNamingRuleLocally(
    "hočem da je dokument od sedaj naprej shranjen kot test_opis_sifra"
  );
  assert.equal(parsedRule.template, "test_{OPIS}_{SIFRA}");

  console.log("8. Preverjanje poti arhiva po datumih (LETO/LETO-MESEC/DD.MM.LLLL/datoteka)...");
  assert.equal(
    buildArchiveRelativePath("26.11.2026", invoiceName),
    `2026/2026-11/26.11.2026/${invoiceName}`
  );
  assert.throws(() => resolveSafeArchivePath("../../etc/passwd"));

  console.log("9. Preverjanje rokopisa, negotovih polj in povratne združljivosti sheme...");
  const legacyRaw = AiRawExtractionSchema.parse({
    datumPrejema: "26.11.2026",
    vrstaDokumenta: "P_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    stDobaviteljeveFakture: "412/3",
    naslovnik: "GEO-MERITVE D.O.O.",
    vrstaStoritve: "GEODETSKI NAČRT",
    neto: 100,
    ddv: 22,
    bruto: 122,
  });
  const legacyNormalized = normalizeRawExtractionToResult(
    legacyRaw,
    DEFAULT_COMPANIES,
    "mock",
    "Test",
    true
  );
  assert.equal(legacyNormalized.hasHandwriting, false);
  assert.deepEqual(legacyNormalized.uncertainFields, []);

  const handwrittenRaw = AiRawExtractionSchema.parse({
    datumPrejema: "26.11.2026",
    vrstaDokumenta: "P_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    stDobaviteljeveFakture: "412/3",
    naslovnik: "KOVAČ GRADNJE S.P.",
    vrstaStoritve: "GRADBENA DELA, PROJEKT KOVAČ, KAMNIK",
    neto: 500,
    ddv: 110,
    bruto: 610,
    placano: "plačano",
    hasHandwriting: true,
    handwritingNote: "Ročni pripis projekta na vrhu strani; nejasna 2. številka v priimku",
    uncertainFields: ["naslovnik", "neznanoPolje"],
  });
  const handwrittenNormalized = normalizeRawExtractionToResult(
    handwrittenRaw,
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(handwrittenNormalized.hasHandwriting, true);
  assert.equal(
    handwrittenNormalized.handwritingNote,
    "Ročni pripis projekta na vrhu strani; nejasna 2. številka v priimku"
  );
  assert.deepEqual(handwrittenNormalized.uncertainFields, ["naslovnik"]);
  assert.equal(handwrittenNormalized.confidence.naslovnik, "low");

  const promptText = buildExtractionSystemPrompt(DEFAULT_COMPANIES);
  assert.ok(promptText.includes("hasHandwriting"));
  assert.ok(promptText.includes("handwritingNote"));
  assert.ok(promptText.includes("uncertainFields"));

  console.log("10. Preverjanje atomske lokalne evidence (evidenca.json)...");
  const tmpLedgerPath = path.join(
    os.tmpdir(),
    `inpro22-ledger-test-${Date.now()}.json`
  );
  try {
    const emptyList = await listLocalDocuments(tmpLedgerPath);
    assert.equal(emptyList.documents.length, 0);
    assert.equal(emptyList.nextId, 70001);

    const upserted = await upsertLocalDocument(
      {
        metadata: {
          id: 70001,
          datumA: "2026-11-26",
          datumPrejema: "26.11.2026",
          mesecObracuna: "1.11.2026",
          vrstaDokumenta: "P_RAČUN",
          podjetje: "INPRO GROUP D.O.O.",
          sifraPodjetja: "2",
          stInterneFakture: "",
          stDobaviteljeveFakture: "412/3",
          naslovnik: "GEO-MERITVE D.O.O.",
          vrstaStoritve: "GEODETSKI NAČRT",
          neto: 650,
          ddv: 143,
          bruto: 793,
          placano: "",
          zalozenaSredstva: "",
        },
        originalFileName: "racun.pdf",
        generatedFileName: invoiceName,
        localArchiveRelPath: `2026/2026-11/26.11.2026/${invoiceName}`,
        fileSizeBytes: 1234,
      },
      tmpLedgerPath
    );
    assert.equal(upserted.nextId, 70002);

    const listed = await listLocalDocuments(tmpLedgerPath);
    assert.equal(listed.documents.length, 1);
    assert.equal(listed.documents[0]!.docId, 70001);

    const patched = await updateLocalDocument(
      upserted.record.id,
      (cur) => ({ ...cur, placano: "plačano" }),
      tmpLedgerPath
    );
    assert.equal(patched?.record.placano, "plačano");

    const deleted = await deleteLocalDocument(upserted.record.id, tmpLedgerPath);
    assert.equal(deleted.removed?.docId, 70001);
    const afterDelete = await listLocalDocuments(tmpLedgerPath);
    assert.equal(afterDelete.documents.length, 0);
  } finally {
    await fs.unlink(tmpLedgerPath).catch(() => {});
  }

  // 11. Testi naloženih ne-PDF in praznih datotek (DXF, 0 B PDF, slike, blokada EXE)
  console.log("11. Preverjanje podpore za DXF, prazne datoteke in slike...");
  const dxfCheck = validateUploadedDocumentBuffer(
    Buffer.from("0\nSECTION\n2\nENTITIES\n0\nENDSEC\n0\nEOF\n", "utf8"),
    "dokument_36.dxf"
  );
  assert.equal(dxfCheck.valid, true);
  assert.equal(dxfCheck.extension, ".dxf");
  assert.equal(dxfCheck.isEmpty, false);
  assert.equal(dxfCheck.isPdf, false);
  assert.equal(dxfCheck.isCad, true);
  assert.equal(dxfCheck.isTextExtractable, true);
  assert.equal(dxfCheck.canRunAi, true);

  const binaryDxfCheck = validateUploadedDocumentBuffer(
    Buffer.from("AutoCAD Binary DXF\r\n\x1a\x00binarydata", "latin1"),
    "binarni.dxf"
  );
  assert.equal(binaryDxfCheck.valid, true);
  assert.equal(binaryDxfCheck.isCad, true);
  assert.equal(binaryDxfCheck.isTextExtractable, false);
  assert.equal(binaryDxfCheck.canRunAi, false);

  const emptyPdfCheck = validateUploadedDocumentBuffer(
    Buffer.alloc(0),
    "dokument_20.pdf"
  );
  assert.equal(emptyPdfCheck.valid, true);
  assert.equal(emptyPdfCheck.isEmpty, true);
  assert.equal(emptyPdfCheck.isPdf, true);
  assert.equal(emptyPdfCheck.canRunAi, false);

  const imgCheck = validateUploadedDocumentBuffer(
    Buffer.from([0xff, 0xd8, 0xff, 0xe0]),
    "zapiski.JPG"
  );
  assert.equal(imgCheck.valid, true);
  assert.equal(imgCheck.isImage, true);
  assert.equal(imgCheck.canRunAi, true);
  assert.equal(getMimeTypeForFileName("zapiski.JPG"), "image/jpeg");

  const exeCheck = validateUploadedDocumentBuffer(
    Buffer.from("MZ"),
    "virus.exe"
  );
  assert.equal(exeCheck.valid, false);

  const dxfGeneratedName = generateDocumentFilename({
    id: 70099,
    vrstaDokumenta: "POŠTA",
    naslovnik: "STRANKA D.O.O.",
    vrstaStoritve: "NAČRT DXF",
    bruto: null,
    podjetje: "INPRO GROUP D.O.O.",
    datumPrejema: "26.11.2026",
    fileExtension: ".dxf",
  });
  assert.equal(
    dxfGeneratedName,
    "70099_POŠTA__STRANKA D.O.O._NAČRT DXF_ EUR_INPRO GROUP D.O.O._prejeto dne 26.11.2026.dxf"
  );
  assert.equal(
    buildArchiveRelativePath("26.11.2026", dxfGeneratedName),
    "2026/2026-11/26.11.2026/70099_POŠTA__STRANKA D.O.O._NAČRT DXF_ EUR_INPRO GROUP D.O.O._prejeto dne 26.11.2026.dxf"
  );

  // 12. Preverjanje sledenja porabe AI (ai-usage.json)
  console.log("12. Preverjanje sledenja porabe AI (ai-usage.json)...");
  const tmpUsagePath = path.join(
    os.tmpdir(),
    `inpro22-ai-usage-${Date.now()}.json`
  );
  try {
    const initialSnap = await getAiUsageSnapshot("gemini-3.5-flash-lite", tmpUsagePath);
    assert.equal(initialSnap.usedToday, 0);
    assert.equal(initialSnap.dailyLimit, 1000);
    assert.equal(initialSnap.remainingToday, 1000);
    assert.equal(initialSnap.percentRemaining, 100);
    assert.equal(initialSnap.last7Days.length, 7);

    await recordAiUsageEvent(
      {
        model: "gemini-3.5-flash-lite",
        ok: true,
        promptTokens: 500,
        outputTokens: 120,
        totalTokens: 620,
      },
      tmpUsagePath
    );
    await recordAiUsageEvent(
      {
        model: "gemini-3.5-flash-lite",
        ok: false,
        status: 429,
      },
      tmpUsagePath
    );

    const afterEvents = await getAiUsageSnapshot("gemini-3.5-flash-lite", tmpUsagePath);
    assert.equal(afterEvents.usedToday, 2);
    assert.equal(afterEvents.remainingToday, 998);
    assert.equal(afterEvents.rateLimitsToday, 1);
    assert.equal(afterEvents.totalTokensToday, 620);
    assert.equal(afterEvents.totalRequestsAllTime, 2);

    await updateAiUsageConfig({ dailyRequestLimit: 100 }, tmpUsagePath);
    const customSnap = await getAiUsageSnapshot("gemini-3.5-flash-lite", tmpUsagePath);
    assert.equal(customSnap.dailyLimit, 100);
    assert.equal(customSnap.remainingToday, 98);
    assert.equal(customSnap.percentUsed, 2);
    assert.equal(customSnap.percentRemaining, 98);

    await updateAiUsageConfig({ resetToday: true, dailyRequestLimit: null }, tmpUsagePath);
    const resetSnap = await getAiUsageSnapshot("gemini-2.5-flash", tmpUsagePath);
    assert.equal(resetSnap.usedToday, 0);
    assert.equal(resetSnap.dailyLimit, 250);
    assert.equal(resetSnap.remainingToday, 250);
  } finally {
    await fs.unlink(tmpUsagePath).catch(() => {});
  }

  // 13. Pravila arhiva INPRO GROUP (P_RAČUN brez opisa, kopija fakture, Hotel Malin/Čoln, predračun, 65 znakov)
  console.log("13. Preverjanje pravil arhiva INPRO GROUP...");
  const pRacunEmptyDesc = DocumentMetadataSchema.parse({
    id: 70100,
    datumPrejema: "27.11.2026",
    mesecObracuna: "1.11.2026",
    vrstaDokumenta: "P_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    stInterneFakture: "",
    stDobaviteljeveFakture: "7011294265",
    naslovnik: "HRVATSKE AUTOCESTE",
    vrstaStoritve: "",
    neto: 10,
    ddv: 2.5,
    bruto: 12.5,
    placano: "",
    zalozenaSredstva: "",
  });
  assert.equal(pRacunEmptyDesc.vrstaStoritve, "");
  assert.equal(pRacunEmptyDesc.stInterneFakture, "7011294265");

  const postaEmptyDesc = DocumentMetadataSchema.safeParse({
    id: 70101,
    datumPrejema: "27.11.2026",
    mesecObracuna: "1.11.2026",
    vrstaDokumenta: "POŠTA",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    naslovnik: "OBČINA DOMŽALE",
    vrstaStoritve: "",
  });
  assert.equal(postaEmptyDesc.success, false);

  const boatNorm = normalizeRawExtractionToResult(
    AiRawExtractionSchema.parse({
      datumPrejema: "27.11.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      stDobaviteljeveFakture: "3937-0100-10",
      naslovnik: "G.P.P. MIKIČ HOTEL MALIN",
      vrstaStoritve: "PRIVEZ ZA ČOLN",
      bruto: 350,
    }),
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(boatNorm.fields.podjetje, "INOVATIVNO PROJEKTIRANJE 22");
  assert.equal(boatNorm.fields.sifraPodjetja, "4");
  assert.equal(boatNorm.fields.stInterneFakture, "3937-0100-10");

  const predracunNorm = normalizeRawExtractionToResult(
    AiRawExtractionSchema.parse({
      datumPrejema: "27.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "OKNA NAGODE",
      vrstaStoritve: "PREDRAČUN ZA OKNA, JANA SMOLNIKAR",
      bruto: 1500,
    }),
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(predracunNorm.fields.bruto, null);
  assert.equal(predracunNorm.fields.neto, null);

  const longDesc = truncateServiceDescription(
    "ODLOČBA O ODMERI KOMUNALNEGA PRISPEVKA ZA NOVOGRADNJO ENOSTANOVANJSKE STAVBE, JANA SMOLNIKAR",
    65
  );
  assert.ok(longDesc.length <= 65, `Dolžina opisa mora biti <= 65, je ${longDesc.length}`);
  assert.ok(promptText.includes("HRVATSKE AUTOCESTE"));
  assert.ok(promptText.includes("G.P.P. MIKIČ HOTEL MALIN"));
  assert.ok(promptText.includes("PLAN DELA"));

  // 14. Podpora za ne-PDF datoteke (.docx, .xlsx, .txt, .eml, .dwg) in izvlek besedila
  console.log("14. Preverjanje ne-PDF datotek (.docx, .xlsx, .txt, .eml, .dwg) in izvleka besedila...");
  assert.equal(getMimeTypeForFileName("mail.eml"), "message/rfc822");

  const dwgCheck = validateUploadedDocumentBuffer(
    Buffer.from("AC1032dummy"),
    "nacrt_prerez.dwg"
  );
  assert.equal(dwgCheck.valid, true);
  assert.equal(dwgCheck.isCad, true);
  assert.equal(dwgCheck.isTextExtractable, false);
  assert.equal(dwgCheck.canRunAi, false);

  // .docx iz pomnilnika z JSZip + šumniki
  const docxZip = new JSZip();
  docxZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>
        <w:p><w:r><w:t>INPRO GROUP D.O.O. &amp; Občina Škofljica</w:t></w:r></w:p>
        <w:p><w:r><w:t>Dopolnitev vloge za gradbeno dovoljenje</w:t></w:r></w:p>
      </w:body>
    </w:document>`
  );
  const docxBuffer = await docxZip.generateAsync({ type: "nodebuffer" });
  const docxCheck = validateUploadedDocumentBuffer(docxBuffer, "dopis.docx");
  assert.equal(docxCheck.valid, true);
  assert.equal(docxCheck.isTextExtractable, true);
  assert.equal(docxCheck.canRunAi, true);
  const docxText = await extractTextFromOfficeOrTextBuffer(docxBuffer, "dopis.docx");
  assert.ok(docxText.text.includes("INPRO GROUP D.O.O. & Občina Škofljica"));
  assert.ok(docxText.text.includes("Dopolnitev vloge"));

  // .xlsx iz pomnilnika z ExcelJS
  const xlsxWb = new ExcelJS.Workbook();
  const xlsxWs = xlsxWb.addWorksheet("Specifikacija");
  xlsxWs.addRow(["Dobavitelj", "Znesek", "Datum"]);
  xlsxWs.addRow(["ELEKTRO LJUBLJANA D.D.", 145.5, new Date(Date.UTC(2026, 10, 27))]);
  const xlsxBuf = Buffer.from(await xlsxWb.xlsx.writeBuffer());
  const xlsxCheck = validateUploadedDocumentBuffer(xlsxBuf, "stroski.xlsx");
  assert.equal(xlsxCheck.valid, true);
  assert.equal(xlsxCheck.isTextExtractable, true);
  assert.equal(xlsxCheck.canRunAi, true);
  const xlsxText = await extractTextFromOfficeOrTextBuffer(xlsxBuf, "stroski.xlsx");
  assert.ok(xlsxText.text.includes("ELEKTRO LJUBLJANA D.D."));
  assert.ok(xlsxText.text.includes("145.5"));
  assert.ok(xlsxText.text.includes("27.11.2026"));

  // .txt in .eml (vključno z izpustom base64 priponke)
  const txtBuf = Buffer.from("Predračun za geodetski posnetek 420 EUR", "utf8");
  assert.equal(validateUploadedDocumentBuffer(txtBuf, "opomba.txt").canRunAi, true);
  const txtOut = await extractTextFromOfficeOrTextBuffer(txtBuf, "opomba.txt");
  assert.ok(txtOut.text.includes("Predračun za geodetski posnetek"));

  const encodedSubject = Buffer.from("Račun za projekt", "utf8").toString("base64");
  const emlRaw = [
    "From: janez@primer.si",
    `Subject: =?UTF-8?B?${encodedSubject}?=`,
    "Content-Type: multipart/mixed; boundary=\"B1\"",
    "",
    "--B1",
    "Content-Type: text/plain; charset=\"utf-8\"",
    "",
    "Pozdravljeni, v prilogi posiljamo racun za PZI.",
    "--B1",
    "Content-Type: application/pdf",
    "Content-Transfer-Encoding: base64",
    "",
    "JVBERi0xLjQK" + "A".repeat(120),
    "--B1--",
  ].join("\n");
  const emlBuf = Buffer.from(emlRaw, "utf8");
  assert.equal(validateUploadedDocumentBuffer(emlBuf, "sporocilo.eml").canRunAi, true);
  const emlOut = await extractTextFromOfficeOrTextBuffer(emlBuf, "sporocilo.eml");
  assert.ok(emlOut.text.includes("Subject: Račun za projekt"));
  assert.ok(emlOut.text.includes("posiljamo racun za PZI"));
  assert.ok(!emlOut.text.includes("AAAAAAAAAAAA"), "Base64 priponka mora biti izpuščena");

  for (const ext of [".docx", ".xlsx", ".eml", ".dwg", ".jpg"]) {
    const renamed = generateDocumentFilename({
      id: 70200,
      vrstaDokumenta: "POŠTA",
      naslovnik: "TEST",
      vrstaStoritve: "PRILOGA",
      bruto: null,
      podjetje: "INPRO GROUP D.O.O.",
      datumPrejema: "27.11.2026",
      fileExtension: ext,
    });
    assert.ok(renamed.endsWith(ext), `Končnica ${ext} mora biti ohranjena v ${renamed}`);
  }

  // 15. Varno praznjenje evidence z varnostno kopijo, ohranitvi nextId in nedotaknjenim arhivom
  console.log("15. Preverjanje varnega praznjenja evidence (archiveAndClearLocalLedger)...");
  const tmpSandboxDir = await fs.mkdtemp(path.join(os.tmpdir(), "inpro22-clear-"));
  const tmpClearLedgerPath = path.join(tmpSandboxDir, "evidenca.json");
  const tmpBackupDir = path.join(tmpSandboxDir, "varnostne_kopije");
  const tmpDriveArchiveDir = path.join(tmpSandboxDir, "drive_arhiv");
  const simulatedArchiveFile = path.join(tmpDriveArchiveDir, "2026", "2026-11", "27.11.2026", "70500_TEST.pdf");
  try {
    await fs.mkdir(path.dirname(simulatedArchiveFile), { recursive: true });
    await fs.writeFile(simulatedArchiveFile, Buffer.from("%PDF-1.4\n%keep-intact"));

    await upsertLocalDocument(
      {
        metadata: {
          id: 70500,
          datumA: "2026-11-27",
          datumPrejema: "27.11.2026",
          mesecObracuna: "1.11.2026",
          vrstaDokumenta: "POŠTA",
          podjetje: "INPRO GROUP D.O.O.",
          sifraPodjetja: "2",
          stInterneFakture: "",
          stDobaviteljeveFakture: "",
          naslovnik: "TEST 1",
          vrstaStoritve: "ZADEVA 1",
          neto: null,
          ddv: null,
          bruto: null,
          placano: "",
          zalozenaSredstva: "",
        },
        originalFileName: "t1.pdf",
        generatedFileName: "70500_TEST.pdf",
        localArchiveRelPath: "2026/2026-11/27.11.2026/70500_TEST.pdf",
        fileSizeBytes: 20,
      },
      tmpClearLedgerPath
    );
    await upsertLocalDocument(
      {
        metadata: {
          id: 70501,
          datumA: "2026-11-27",
          datumPrejema: "27.11.2026",
          mesecObracuna: "1.11.2026",
          vrstaDokumenta: "POŠTA",
          podjetje: "INPRO GROUP D.O.O.",
          sifraPodjetja: "2",
          stInterneFakture: "",
          stDobaviteljeveFakture: "",
          naslovnik: "TEST 2",
          vrstaStoritve: "ZADEVA 2",
          neto: null,
          ddv: null,
          bruto: null,
          placano: "",
          zalozenaSredstva: "",
        },
        originalFileName: "t2.pdf",
        generatedFileName: "70501_TEST.pdf",
        localArchiveRelPath: "2026/2026-11/27.11.2026/70501_TEST.pdf",
        fileSizeBytes: 20,
      },
      tmpClearLedgerPath
    );

    const beforeClear = await listLocalDocuments(tmpClearLedgerPath);
    assert.equal(beforeClear.documents.length, 2);
    assert.equal(beforeClear.nextId, 70502);

    const clearResult = await archiveAndClearLocalLedger(tmpClearLedgerPath, tmpBackupDir);
    assert.equal(clearResult.clearedCount, 2);
    assert.equal(clearResult.nextId, 70502);
    assert.match(clearResult.backupFileName, /^evidenca_backup_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}\.json$/);

    const backupFileContent = JSON.parse(
      await fs.readFile(path.join(tmpBackupDir, clearResult.backupFileName), "utf8")
    ) as { nextId: number; documents: Array<{ docId: number }> };
    assert.equal(backupFileContent.nextId, 70502);
    assert.equal(backupFileContent.documents.length, 2);
    assert.deepEqual(
      backupFileContent.documents.map((d) => d.docId),
      [70500, 70501]
    );

    const afterClear = await listLocalDocuments(tmpClearLedgerPath);
    assert.equal(afterClear.documents.length, 0);
    assert.equal(afterClear.nextId, 70502);

    const archiveFileStillExists = await fs
      .readFile(simulatedArchiveFile, "utf8")
      .then((c) => c.includes("%PDF-1.4"));
    assert.equal(archiveFileStillExists, true, "Datoteka v lokalnem arhivu mora ostati nedotaknjena!");
    const missingArchiveRead = await readPdfFromLocalArchive("2026/2026-11/28.11.2026/neobstaja_99999.pdf");
    assert.equal(missingArchiveRead, null, "Manjkajoča datoteka v lokalnem arhivu mora vrniti null");
  } finally {
    await fs.rm(tmpSandboxDir, { recursive: true, force: true }).catch(() => {});
  }

  // 16. Preverjanje šifranta INPRO GROUP D.O.O., vzdevkov in samodejne migracije predpomnilnika
  console.log("16. Preverjanje šifranta INPRO GROUP D.O.O. in migracije...");
  const defaultMainCompany = DEFAULT_COMPANIES.find((c) => c.code === "2");
  assert.ok(defaultMainCompany, "Privzeti šifrant mora vsebovati šifro 2");
  assert.equal(defaultMainCompany.name, "INPRO GROUP D.O.O.");
  for (const expectedAlias of [
    "INPRO GROUP",
    "INPRO GROUP DOO",
    "INPRO 22 D.O.O.",
    "INPRO 22",
    "INPRO 22 DOO",
    "PROJEKTIVA 26 D.O.O.",
  ]) {
    assert.ok(
      defaultMainCompany.aliases.includes(expectedAlias),
      `Šifra 2 mora vsebovati vzdevek ${expectedAlias}`
    );
  }
  assert.equal(
    DEFAULT_COMPANIES.find((c) => c.code === "4")?.name,
    "INOVATIVNO PROJEKTIRANJE 22"
  );
  assert.equal(
    DEFAULT_COMPANIES.find((c) => c.code === "5")?.name,
    "INOVATIVNO PROJEKTIRANJE 22, SLO"
  );

  for (const legacyLabel of ["INPRO 22 D.O.O.", "INPRO 22"]) {
    const mappedLegacy = normalizeRawExtractionToResult(
      AiRawExtractionSchema.parse({
        datumPrejema: "28.11.2026",
        vrstaDokumenta: "P_RAČUN",
        podjetje: legacyLabel,
        stDobaviteljeveFakture: "100-1",
        naslovnik: "DOBAVITELJ D.O.O.",
        bruto: 122,
      }),
      DEFAULT_COMPANIES,
      "gemini",
      "Gemini",
      true
    );
    assert.equal(mappedLegacy.fields.podjetje, "INPRO GROUP D.O.O.");
    assert.equal(mappedLegacy.fields.sifraPodjetja, "2");
  }

  const mappedSlo = normalizeRawExtractionToResult(
    AiRawExtractionSchema.parse({
      datumPrejema: "28.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO 22 SLO D.O.O.",
      naslovnik: "TEST",
      vrstaStoritve: "DOPIS",
    }),
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(mappedSlo.fields.podjetje, "INOVATIVNO PROJEKTIRANJE 22, SLO");
  assert.equal(mappedSlo.fields.sifraPodjetja, "5");

  const legacySavedCompanies = [
    {
      code: "2",
      name: "INPRO 22 D.O.O.",
      aliases: ["PROJEKTIVA 26 D.O.O."],
    },
    {
      code: "4",
      name: "INOVATIVNO PROJEKTIRANJE 22",
      aliases: ["PROJEKTIVA STUDIO 26"],
    },
    {
      code: "5",
      name: "INOVATIVNO PROJEKTIRANJE 22, SLO",
      aliases: ["INPRO 22 SLO"],
    },
  ];
  const migratedFirst = migrateCompaniesRegistry(legacySavedCompanies);
  assert.equal(migratedFirst.migrated, true);
  assert.equal(migratedFirst.companies[0]?.name, "INPRO GROUP D.O.O.");
  assert.ok(migratedFirst.companies[0]?.aliases.includes("INPRO 22 D.O.O."));
  assert.ok(migratedFirst.companies[0]?.aliases.includes("PROJEKTIVA 26 D.O.O."));
  assert.equal(migratedFirst.companies[1]?.name, "INOVATIVNO PROJEKTIRANJE 22");
  assert.equal(
    migratedFirst.companies[2]?.name,
    "INOVATIVNO PROJEKTIRANJE 22, SLO"
  );

  const migratedSecond = migrateCompaniesRegistry(migratedFirst.companies);
  assert.equal(migratedSecond.migrated, false);

  assert.ok(promptText.includes("INPRO GROUP d.o.o."));
  assert.ok(promptText.includes("INPRO GROUP D.O.O."));
  assert.ok(promptText.includes("INPRO 22"));

  // 17. Razčlenjevanje ASCII .dxf (CP1250 šumniki, sloji, TEXT/MTEXT) in skenirani PDF brez 0 B napake
  console.log("17. Preverjanje razčlenjevanja ASCII .dxf (CP1250) in skeniranega PDF...");
  const dxfAsciiContent = [
    "0",
    "SECTION",
    "2",
    "HEADER",
    "9",
    "$PROJECTNAME",
    "1",
    "Ureditev meje parcele Škofljica",
    "0",
    "ENDSEC",
    "0",
    "SECTION",
    "2",
    "TABLES",
    "0",
    "TABLE",
    "2",
    "LAYER",
    "0",
    "LAYER",
    "2",
    "0",
    "0",
    "LAYER",
    "2",
    "DEFPOINTS",
    "0",
    "LAYER",
    "2",
    "TOPOGRAFIJA",
    "0",
    "LAYER",
    "2",
    "UREJENA_MEJA_PARCELE",
    "0",
    "LAYER",
    "2",
    "OBJEKTI_STAVBE",
    "0",
    "ENDTAB",
    "0",
    "ENDSEC",
    "0",
    "SECTION",
    "2",
    "ENTITIES",
    "0",
    "TEXT",
    "8",
    "TOPOGRAFIJA",
    "1",
    "298.45",
    "0",
    "TEXT",
    "8",
    "UREJENA_MEJA_PARCELE",
    "1",
    "Investitor: Žiga Povhe, k.o. Škofljica, parc. št. 1245/2",
    "0",
    "MTEXT",
    "8",
    "OBJEKTI_STAVBE",
    "3",
    "{\\fArial|b0;Geodetski načrt",
    "1",
    "\\PČiščenje ceste %%c400}",
    "0",
    "TEXT",
    "8",
    "OBJEKTI_STAVBE",
    "1",
    "Geodetski načrt",
    "0",
    "ENDSEC",
    "0",
    "EOF",
    "",
  ].join("\n");

  const cp1250Map: Record<string, number> = {
    Č: 0xc8,
    č: 0xe8,
    Š: 0x8a,
    š: 0x9a,
    Ž: 0x8e,
    ž: 0x9e,
  };
  const cp1250Bytes = Buffer.from(
    Array.from(dxfAsciiContent, (ch) => cp1250Map[ch] ?? ch.charCodeAt(0))
  );
  const dxfCp1250Check = validateUploadedDocumentBuffer(cp1250Bytes, "geodetski_posnetek.dxf");
  assert.equal(dxfCp1250Check.valid, true);
  assert.equal(dxfCp1250Check.isTextExtractable, true);
  assert.equal(dxfCp1250Check.canRunAi, true);

  const dxfExtracted = await extractTextFromOfficeOrTextBuffer(cp1250Bytes, "geodetski_posnetek.dxf");
  assert.ok(dxfExtracted.text.includes("TOPOGRAFIJA"));
  assert.ok(dxfExtracted.text.includes("UREJENA_MEJA_PARCELE"));
  assert.ok(dxfExtracted.text.includes("OBJEKTI_STAVBE"));
  assert.ok(dxfExtracted.text.includes("Žiga Povhe"), "CP1250 Ž mora biti pravilno dekodiran");
  assert.ok(dxfExtracted.text.includes("Škofljica"), "CP1250 Š mora biti pravilno dekodiran");
  assert.ok(dxfExtracted.text.includes("Čiščenje ceste Ø400"), "CP1250 Č/č/š in %%c morajo biti očiščeni");
  assert.ok(!dxfExtracted.text.includes("298.45"), "Čiste višinske kote morajo biti filtrirane");
  assert.ok(!dxfExtracted.text.includes("\\fArial"), "MTEXT oblikovne kode morajo biti odstranjene");
  assert.ok(dxfExtracted.preview.length > 0);

  const binaryDxfExtracted = await extractTextFromOfficeOrTextBuffer(
    Buffer.from("AutoCAD Binary DXF\r\n\x1a\x00binary", "latin1"),
    "binarni.dxf"
  );
  assert.equal(binaryDxfExtracted.text, "");
  assert.ok(binaryDxfExtracted.warning?.includes("Binarni DXF"));

  // Skenirani PDF (veljaven %PDF-, neprazen, z 0 znaki besedilne plasti)
  const scannedPdfBytes = Buffer.from(
    [
      "%PDF-1.4",
      "1 0 obj",
      "<< /Type /Catalog /Pages 2 0 R >>",
      "endobj",
      "2 0 obj",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "endobj",
      "3 0 obj",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] >>",
      "endobj",
      "xref",
      "0 4",
      "0000000000 65535 f ",
      "0000000009 00000 n ",
      "0000000058 00000 n ",
      "0000000115 00000 n ",
      "trailer",
      "<< /Size 4 /Root 1 0 R >>",
      "startxref",
      "184",
      "%%EOF",
    ].join("\n"),
    "ascii"
  );
  const scannedValidation = validateUploadedDocumentBuffer(scannedPdfBytes, "sken_racun.pdf");
  assert.equal(scannedValidation.valid, true);
  assert.equal(scannedValidation.isEmpty, false);
  assert.equal(scannedValidation.hasValidPdfHeader, true);
  assert.equal(scannedValidation.canRunAi, true);

  const scannedUnpdf = await extractText(new Uint8Array(scannedPdfBytes), { mergePages: true });
  const scannedText = Array.isArray(scannedUnpdf.text)
    ? scannedUnpdf.text.join("\n")
    : scannedUnpdf.text;
  assert.equal(scannedText.trim(), "", "Skenirani PDF ima 0 znakov besedilne plasti");

  const bomPdfBytes = Buffer.concat([
    Buffer.from([0xef, 0xbb, 0xbf]),
    scannedPdfBytes,
  ]);
  const bomValidation = validateUploadedDocumentBuffer(bomPdfBytes, "bom_sken.pdf");
  assert.equal(bomValidation.valid, true);
  assert.equal(bomValidation.isEmpty, false);
  assert.equal(bomValidation.hasValidPdfHeader, true);
  assert.equal(bomValidation.canRunAi, true);

  const neznanoNorm = normalizeRawExtractionToResult(
    AiRawExtractionSchema.parse({
      datumPrejema: "28.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "NEZNANO",
      vrstaStoritve: "GEODETSKI POSNETEK",
    }),
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(neznanoNorm.confidence.naslovnik, "low");
  assert.ok(neznanoNorm.missingFields.includes("naslovnik"));

  // 18. Zaščita proti vpisu lastnega podjetja v polje Naslovnik
  console.log("18. Preverjanje zaščite proti vpisu lastnega podjetja v Naslovnik...");
  assert.equal(isOwnCompanyName("INPRO GROUP D.O.O."), true);
  assert.equal(isOwnCompanyName("INPRO 22 D.O.O."), true);
  assert.equal(isOwnCompanyName("INOVATIVNO PROJEKTIRANJE 22"), true);
  assert.equal(isOwnCompanyName("INOVATIVNO PROJEKTIRANJE 22, SLO"), true);
  assert.equal(isOwnCompanyName("PROJEKTIVA 26 D.O.O."), true);
  assert.equal(isOwnCompanyName("T-2"), false);
  assert.equal(isOwnCompanyName("POŠTA SLOVENIJE"), false);
  assert.equal(isOwnCompanyName("ELEKTRO LJUBLJANA D.D."), false);

  for (const ownName of ["INPRO GROUP D.O.O.", "INPRO 22 D.O.O."]) {
    const ownRecipientNorm = normalizeRawExtractionToResult(
      AiRawExtractionSchema.parse({
        datumPrejema: "28.11.2026",
        vrstaDokumenta: "P_RAČUN",
        podjetje: "INPRO GROUP D.O.O.",
        stDobaviteljeveFakture: "12345",
        naslovnik: ownName,
        bruto: 100,
      }),
      DEFAULT_COMPANIES,
      "gemini",
      "Gemini",
      true
    );
    assert.ok(
      ownRecipientNorm.missingFields.includes("naslovnik"),
      `Naslovnik "${ownName}" mora dodati naslovnik v missingFields`
    );
    assert.equal(ownRecipientNorm.confidence.naslovnik, "low");
    assert.ok(
      ownRecipientNorm.warnings.includes(OWN_COMPANY_RECIPIENT_WARNING),
      `Naslovnik "${ownName}" mora sprožiti opozorilo za lastno podjetje`
    );
  }

  assert.ok(promptText.includes('Pri "P_RAČUN" je "naslovnik" VEDNO izdajatelj / dobavitelj'));
  assert.ok(promptText.includes('Polje "naslovnik" NE SME NIKOLI vsebovati imena ali vzdevka lastnega podjetja'));

  // 19. Sestavljanje ZIP arhiva z različnimi končnicami in podvojenim imenom datoteke
  console.log("19. Preverjanje sestavljanja ZIP arhiva (.pdf, .jpg, .docx, .eml, .dxf + podvojitev)...");
  const baseZipDoc = {
    datumPrejema: "28.11.2026",
    vrstaDokumenta: "POŠTA" as const,
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    naslovnik: "STRANKA D.O.O.",
    vrstaStoritve: "PRILOGA",
    bruto: null,
  };
  const { zip: multiExtZip, fileNames: zipFileNames } = buildRenamedZipArchive([
    {
      document: { ...baseZipDoc, id: 70301, fileExtension: ".pdf" },
      originalFileName: "a.pdf",
      bytes: Buffer.from("%PDF-1.4\n%first"),
    },
    {
      document: { ...baseZipDoc, id: 70301, fileExtension: ".pdf" },
      originalFileName: "b.pdf",
      bytes: Buffer.from("%PDF-1.4\n%second"),
    },
    {
      document: { ...baseZipDoc, id: 70302, fileExtension: ".jpg" },
      originalFileName: "slika.jpg",
      bytes: Buffer.from([0xff, 0xd8, 0xff, 0xe0]),
    },
    {
      document: { ...baseZipDoc, id: 70303, fileExtension: ".docx" },
      originalFileName: "dopis.docx",
      bytes: docxBuffer,
    },
    {
      document: { ...baseZipDoc, id: 70304, fileExtension: ".eml" },
      originalFileName: "mail.eml",
      bytes: emlBuf,
    },
    {
      document: { ...baseZipDoc, id: 70305, fileExtension: ".dxf" },
      originalFileName: "nacrt.dxf",
      bytes: cp1250Bytes,
    },
  ]);

  assert.equal(zipFileNames.length, 6);
  assert.equal(
    zipFileNames[0],
    "70301_POŠTA__STRANKA D.O.O._PRILOGA_ EUR_INPRO GROUP D.O.O._prejeto dne 28.11.2026.pdf"
  );
  assert.equal(
    zipFileNames[1],
    "70301_POŠTA__STRANKA D.O.O._PRILOGA_ EUR_INPRO GROUP D.O.O._prejeto dne 28.11.2026 (2).pdf"
  );
  assert.ok(zipFileNames[2]!.endsWith(".jpg"));
  assert.ok(zipFileNames[3]!.endsWith(".docx"));
  assert.ok(zipFileNames[4]!.endsWith(".eml"));
  assert.ok(zipFileNames[5]!.endsWith(".dxf"));

  const multiExtZipBuffer = await multiExtZip.generateAsync({ type: "nodebuffer" });
  const reloadedZip = await JSZip.loadAsync(multiExtZipBuffer);
  assert.equal(Object.keys(reloadedZip.files).length, 6);
  assert.equal(
    await reloadedZip.file(zipFileNames[0]!)?.async("string"),
    "%PDF-1.4\n%first"
  );
  assert.equal(
    await reloadedZip.file(zipFileNames[1]!)?.async("string"),
    "%PDF-1.4\n%second"
  );

  // Preverjanje shem manifestov za vse dovoljene končnice in prazna neobvezna polja
  const jsonZipReq = ExportZipJsonRequestSchema.parse({
    documentIds: ["doc-1", "doc-2"],
    batchDate: "28.11.2026",
  });
  assert.equal(jsonZipReq.documentIds?.length, 2);

  for (const ext of [".pdf", ".jpg", ".png", ".docx", ".xlsx", ".eml", ".dxf", ".dwg"]) {
    const draftParsed = ExportZipDraftManifestSchema.parse([
      {
        fileKey: "file_0",
        document: {
          id: 70400,
          datumPrejema: "",
          vrstaDokumenta: "POŠTA",
          podjetje: "INPRO GROUP D.O.O.",
          sifraPodjetja: "2",
          naslovnik: "",
          vrstaStoritve: "",
          fileExtension: ext,
        },
      },
    ]);
    assert.equal(draftParsed[0]!.document.fileExtension, ext);

    const strictParsed = ExportZipManifestSchema.parse([
      {
        fileKey: "file_0",
        document: {
          id: 70401,
          datumA: "2026-11-28",
          datumPrejema: "28.11.2026",
          mesecObracuna: "1.11.2026",
          vrstaDokumenta: "P_RAČUN",
          podjetje: "INPRO GROUP D.O.O.",
          sifraPodjetja: "2",
          stInterneFakture: "",
          stDobaviteljeveFakture: "123",
          naslovnik: "T-2 D.O.O.",
          vrstaStoritve: "",
          neto: null,
          ddv: null,
          bruto: 25,
          placano: "",
          zalozenaSredstva: "",
          fileExtension: ext,
        },
      },
    ]);
    assert.equal(strictParsed[0]!.document.fileExtension, ext);
  }

  // 20. Preverjanje prijave z dostopno kodo (ACCESS_CODE) in sejnega piškotka
  console.log("20. Preverjanje prijave z dostopno kodo (ACCESS_CODE) in sejnega piškotka...");
  assert.equal(verifyAccessCode("INPRO-2026", "INPRO-2026"), true);
  assert.equal(verifyAccessCode("  INPRO-2026  ", "INPRO-2026"), true);
  assert.equal(verifyAccessCode("INPRO-2025", "INPRO-2026"), false);
  assert.equal(verifyAccessCode("", "INPRO-2026"), false);
  assert.equal(verifyAccessCode("INPRO-2026", ""), false);

  const localHttpCookieOpts = buildSessionCookieOptions(
    3600,
    new Request("http://localhost:3000/api/auth/login")
  );
  assert.equal(localHttpCookieOpts.httpOnly, true);
  assert.equal(localHttpCookieOpts.secure, false);

  const vercelHttpsCookieOpts = buildSessionCookieOptions(
    3600,
    new Request("https://inpro-center.vercel.app/api/auth/login", {
      headers: { "x-forwarded-proto": "https" },
    })
  );
  assert.equal(vercelHttpsCookieOpts.httpOnly, true);
  assert.equal(vercelHttpsCookieOpts.secure, true);

  const prevAccessCode = process.env.ACCESS_CODE;
  const prevSessionSecret = process.env.SESSION_SECRET;
  const prevAdminEmail = process.env.ADMIN_EMAIL;
  try {
    process.env.ACCESS_CODE = "INPRO-2026";
    process.env.SESSION_SECRET = "0123456789abcdef0123456789abcdef";
    delete process.env.ADMIN_EMAIL;

    const emptyCodeRes = await loginRoutePost(
      new Request("https://inpro-center.vercel.app/api/auth/login", {
        method: "POST",
        headers: {
          "content-type": "application/json",
          "x-forwarded-for": "198.51.100.10",
          "x-forwarded-proto": "https",
        },
        body: JSON.stringify({ code: "" }),
      })
    );
    assert.equal(emptyCodeRes.status, 400);

    const wrongCodeRes = await loginRoutePost(
      new Request("https://inpro-center.vercel.app/api/auth/login", {
        method: "POST",
        headers: {
          "content-type": "application/json",
          "x-forwarded-for": "198.51.100.11",
          "x-forwarded-proto": "https",
        },
        body: JSON.stringify({ code: "NAPACNA-KODA" }),
      })
    );
    assert.equal(wrongCodeRes.status, 401);

    const validCodeRes = await loginRoutePost(
      new Request("https://inpro-center.vercel.app/api/auth/login", {
        method: "POST",
        headers: {
          "content-type": "application/json",
          "x-forwarded-for": "198.51.100.12",
          "x-forwarded-proto": "https",
        },
        body: JSON.stringify({ code: "INPRO-2026" }),
      })
    );
    assert.equal(validCodeRes.status, 200);
    const validBody = (await validCodeRes.json()) as {
      ok?: boolean;
      authMode?: string;
    };
    assert.equal(validBody.ok, true);
    assert.equal(validBody.authMode, "code");

    const sessionCookie = validCodeRes.cookies.get(SESSION_COOKIE_NAME);
    assert.ok(sessionCookie?.value, "Odgovor prijave mora nastaviti inpro22_session piškotek");
    const verifiedSession = await verifySessionToken(sessionCookie.value);
    assert.ok(verifiedSession, "Nastavljeni sejni piškotek mora biti veljaven HMAC žeton");
    assert.equal(verifiedSession.sub, "INPRO GROUP");
  } finally {
    if (prevAccessCode === undefined) delete process.env.ACCESS_CODE;
    else process.env.ACCESS_CODE = prevAccessCode;
    if (prevSessionSecret === undefined) delete process.env.SESSION_SECRET;
    else process.env.SESSION_SECRET = prevSessionSecret;
    if (prevAdminEmail === undefined) delete process.env.ADMIN_EMAIL;
    else process.env.ADMIN_EMAIL = prevAdminEmail;
  }

  // 21. Preverjanje zaznavanja spletnega načina (browser vs local) in /api/auth/mode
  console.log("21. Preverjanje zaznavanja načina shranjevanja (browser vs local) in /api/auth/mode...");
  assert.equal(isBrowserOnlyStorage({}), false);
  assert.equal(getStorageMode({}), "local");
  assert.equal(getMaxUploadMb({}), 50);
  assert.equal(getAuthMode({}), "password");
  assert.deepEqual(getRuntimeModeInfo({}), {
    authMode: "password",
    storageMode: "local",
    maxUploadMb: 50,
  });

  assert.equal(isBrowserOnlyStorage({ VERCEL: "1" }), true);
  assert.equal(getStorageMode({ VERCEL: "1" }), "browser");
  assert.equal(getMaxUploadMb({ VERCEL: "1" }), 4);

  assert.equal(
    isBrowserOnlyStorage({ STORAGE_MODE: "browser" }),
    true
  );
  assert.equal(
    getStorageMode({ STORAGE_MODE: "browser" }),
    "browser"
  );
  assert.equal(
    getMaxUploadMb({ STORAGE_MODE: "browser" }),
    4
  );
  assert.deepEqual(
    getRuntimeModeInfo({
      VERCEL: "1",
      ACCESS_CODE: "INPRO-2026",
    }),
    {
      authMode: "code",
      storageMode: "browser",
      maxUploadMb: 4,
    }
  );

  const prevVercel = process.env.VERCEL;
  const prevStorageMode = process.env.STORAGE_MODE;
  const prevAccessCodeForMode = process.env.ACCESS_CODE;
  try {
    delete process.env.VERCEL;
    delete process.env.STORAGE_MODE;
    delete process.env.ACCESS_CODE;
    const localModeRes = await authModeRouteGet();
    assert.equal(localModeRes.status, 200);
    assert.deepEqual(await localModeRes.json(), {
      authMode: "password",
      storageMode: "local",
      maxUploadMb: 50,
    });

    process.env.VERCEL = "1";
    process.env.ACCESS_CODE = "INPRO-2026";
    const vercelModeRes = await authModeRouteGet();
    assert.equal(vercelModeRes.status, 200);
    assert.deepEqual(await vercelModeRes.json(), {
      authMode: "code",
      storageMode: "browser",
      maxUploadMb: 4,
    });
  } finally {
    if (prevVercel === undefined) delete process.env.VERCEL;
    else process.env.VERCEL = prevVercel;
    if (prevStorageMode === undefined) delete process.env.STORAGE_MODE;
    else process.env.STORAGE_MODE = prevStorageMode;
    if (prevAccessCodeForMode === undefined) delete process.env.ACCESS_CODE;
    else process.env.ACCESS_CODE = prevAccessCodeForMode;
  }

  console.log("VSI TESTI OSNOVNE LOGIKE SO USPEŠNO OPRAVLJENI!");
}

run().catch((err) => {
  console.error("Napaka pri preverjanju:", err);
  process.exit(1);
});
