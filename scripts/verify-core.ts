import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { extractText } from "unpdf";
import {
  buildRenamedZipArchive,
} from "../src/lib/zip-builder";
import {
  expandZipArchiveBytes,
  readFileBytesReliably,
} from "../src/lib/upload-reader";
import {
  completeBatchTimer,
  computeBatchElapsedMs,
  findNextDocumentUidAfterConfirm,
  formatBatchDuration,
  formatElapsedSeconds,
  INITIAL_BATCH_TIMER_STATE,
  migrateWorkspaceQueueSpeed,
  pauseBatchTimer,
  resetBatchTimer,
  resumeBatchTimer,
  startBatchTimer,
} from "../src/lib/workspace-helpers";
import {
  buildDocumentRowValues,
  buildExcelWorkbook,
  detectHeaderRowInSheet,
  DOCUMENT_DATE_COLUMN_HEADER,
  DOCUMENT_DATE_NUM_FMT,
  ensureExcelColumnWidths,
  ensureIssueDateColumnInSheet,
  EXCEL_COLUMNS,
  EXCEL_EUR_NUM_FMT,
  EXCEL_USD_NUM_FMT,
  excelColumnNumberToLetter,
  findIdColumnNumber,
  findLastDataRowNumber,
  inspectIssueDateColumn,
  resolveAmountNumFmt,
  sanitizeExcelCellText,
  styleDataRow,
  writeIssueDateToCell,
} from "../src/lib/excel-export";
import { extractWithMockAdapter } from "../src/lib/ai/mock-adapter";
import { extractDocumentMetadata } from "../src/lib/ai";
import { parseNamingRuleLocally } from "../src/lib/ai/naming-rule";
import { normalizeRawExtractionToResult } from "../src/lib/ai/normalize";
import { buildExtractionSystemPrompt } from "../src/lib/ai/prompt";
import { HANDWRITING_PRECISION_MODEL } from "../src/lib/ai/types";
import { createDemoPdfFiles } from "../src/lib/demo-pdfs";
import {
  AiRawExtractionSchema,
  appendEmailSuffixIfNeeded,
  checkInvoiceMath,
  cleanRecipientLegalForm,
  computeDatumA,
  computeMesecObracuna,
  deduplicateServiceDescription,
  DEFAULT_COMPANIES,
  DEFAULT_FILENAME_RULE,
  deriveDateFields,
  detectCurrencyFromText,
  DocumentMetadataSchema,
  ExportExcelRequestSchema,
  ExportZipDraftManifestSchema,
  ExportZipJsonRequestSchema,
  ExportZipManifestSchema,
  findSuspiciousYearInDescription,
  formatAmountForFilename,
  formatCurrencyAmount,
  formatSuspiciousYearWarning,
  GENERIC_HANDWRITING_DESCRIPTION_WARNING,
  generateDocumentFilename,
  getActiveFilenameOptions,
  isGenericHandwritingDescription,
  isInternalInproEmailContext,
  isoDateToSlovenianDate,
  isOwnCompanyName,
  migrateCompaniesRegistry,
  normalizeCurrencyCode,
  normalizeDatesInDescription,
  OWN_COMPANY_RECIPIENT_WARNING,
  sanitizeFilenameSegment,
  slovenianDateToUtcDate,
  truncateServiceDescription,
  type DocumentMetadata,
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
import {
  extractTextFromOfficeOrTextBuffer,
} from "../src/lib/security/text-extractor";
import { getClientIp } from "../src/lib/security/rate-limit";
import { isSameOriginMutationRequest } from "../src/lib/security/request-origin";
import {
  inspectZipArchiveLimits,
  ZipLimitError,
} from "../src/lib/security/zip-guard";
import {
  getAiUsageSnapshot,
  recordAiUsageEvent,
  updateAiUsageConfig,
} from "../src/lib/storage/ai-usage";
import {
  buildArchiveRelativePath,
  movePdfInLocalArchive,
  readPdfFromLocalArchive,
  resolveSafeArchivePath,
  savePdfToLocalArchive,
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
    "70002_DOPIS__OBČINA LJUBLJANA_DOPOLNITEV VLOGE ZA ODMERO KOMUNALNEGA PRISPEVKA, TOMAŽ ZUPAN_ EUR_INOVATIVNO PROJEKTIRANJE 22_izdano dne 14.11.2026.pdf"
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
  assert.equal(res1.fields.sifraPodjetja, "6");
  assert.equal(res1.fields.stDobaviteljeveFakture, "412/3");
  assert.equal(res1.fields.naslovnik, "GEO-MERITVE GEODETSKE STORITVE");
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
  assert.equal(res2.fields.podjetje, "INPRO 22 DESIGN");
  assert.equal(res2.fields.sifraPodjetja, "1");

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
          datumDokumenta: "",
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
          valuta: "EUR",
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
  assert.equal(boatNorm.fields.podjetje, "INPRO 22 DESIGN");
  assert.equal(boatNorm.fields.sifraPodjetja, "1");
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
  assert.equal(txtOut.warning, undefined);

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
  assert.equal(emlOut.warning, undefined);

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
          datumDokumenta: "",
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
          valuta: "EUR",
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
          datumDokumenta: "",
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
          valuta: "EUR",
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
  const defaultMainCompany = DEFAULT_COMPANIES.find((c) => c.code === "6");
  assert.ok(defaultMainCompany, "Privzeti šifrant mora vsebovati šifro 6");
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
      `Šifra 6 mora vsebovati vzdevek ${expectedAlias}`
    );
  }
  assert.equal(
    DEFAULT_COMPANIES.find((c) => c.code === "1")?.name,
    "INPRO 22 DESIGN"
  );
  assert.equal(
    DEFAULT_COMPANIES.find((c) => c.code === "5")?.name,
    "INOVATIVNO PROJEKTIRANJE 22, SLO"
  );
  assert.equal(DEFAULT_COMPANIES.find((c) => c.code === "4"), undefined);
  assert.equal(DEFAULT_COMPANIES.find((c) => c.code === "2"), undefined);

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
    assert.equal(mappedLegacy.fields.sifraPodjetja, "6");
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
  assert.equal(migratedFirst.companies.length, 3);
  assert.equal(migratedFirst.companies[0]?.code, "6");
  assert.equal(migratedFirst.companies[0]?.name, "INPRO GROUP D.O.O.");
  assert.ok(migratedFirst.companies[0]?.aliases.includes("INPRO 22 D.O.O."));
  assert.ok(migratedFirst.companies[0]?.aliases.includes("PROJEKTIVA 26 D.O.O."));
  assert.equal(migratedFirst.companies[1]?.code, "1");
  assert.equal(migratedFirst.companies[1]?.name, "INPRO 22 DESIGN");
  assert.ok(
    migratedFirst.companies[1]?.aliases.includes("INOVATIVNO PROJEKTIRANJE 22")
  );
  assert.ok(
    migratedFirst.companies[1]?.aliases.includes(
      "INPRO 22 INNOVATIVE DESIGN FZCO"
    )
  );
  assert.equal(migratedFirst.companies[2]?.code, "5");
  assert.equal(
    migratedFirst.companies[2]?.name,
    "INOVATIVNO PROJEKTIRANJE 22, SLO"
  );
  assert.notEqual(migratedFirst.companies[2]?.code, "6");
  assert.notEqual(migratedFirst.companies[2]?.code, "1");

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

  console.log("22. Preverjanje normalizacije imen, ', EMAIL', opozoril letnice/rokopisa in Excel izvoza...");
  assert.equal(cleanRecipientLegalForm("ROLTEK D.O.O"), "ROLTEK");
  assert.equal(cleanRecipientLegalForm("ROLTEK D.O.O."), "ROLTEK");
  assert.equal(cleanRecipientLegalForm("STEKLARNA ROGAŠKA D.O.O."), "STEKLARNA ROGAŠKA");
  assert.equal(cleanRecipientLegalForm("TOČKA NEPREMIČNIN D.O.O."), "TOČKA NEPREMIČNIN");
  assert.equal(cleanRecipientLegalForm("SAM D.O.O. DOMŽALE"), "SAM DOMŽALE");

  assert.equal(
    deduplicateServiceDescription("POTRDILO O PLAČILU, ROLTEK", "ROLTEK"),
    "POTRDILO O PLAČILU"
  );
  assert.equal(
    deduplicateServiceDescription("FINANCE, STEKLARNA ROGAŠKA", "STEKLARNA ROGAŠKA"),
    "FINANCE"
  );
  assert.equal(
    deduplicateServiceDescription("SESTANEK V KOPRU, KOPER", "MILAN KOSTREVC"),
    "SESTANEK V KOPRU"
  );
  assert.equal(
    deduplicateServiceDescription("PZI MEŽIK, MEŽIK", "JANKO MEŽIK"),
    "PZI MEŽIK"
  );
  assert.equal(
    deduplicateServiceDescription("ZALOŽENA SREDSTVA, ANTON GLAVAČ", "ANTON GLAVAČ"),
    "ZALOŽENA SREDSTVA"
  );

  // Odstranitev pravne oblike, podvajanja in samodejni ", EMAIL" v normalizeRawExtractionToResult
  const normEmail = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "ROLTEK D.O.O",
      vrstaStoritve: "POTRDILO O PLAČILU, ROLTEK D.O.O.",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    { fileName: "Gmail - Potrdilo o plačilu.pdf" }
  );
  assert.equal(normEmail.fields.naslovnik, "ROLTEK");
  assert.equal(normEmail.fields.vrstaStoritve, "POTRDILO O PLAČILU, EMAIL");

  const normEml = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "DOPIS",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "UE DOMŽALE",
      vrstaStoritve: "DOPOLNITEV VLOGE, EMAIL",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    { fileName: "Dopolnitev.eml" }
  );
  assert.equal(normEml.fields.vrstaDokumenta, "DOPIS");
  assert.equal(normEml.fields.vrstaStoritve, "DOPOLNITEV VLOGE, EMAIL");

  // Izpis Gmaila brez glave pošiljatelja, ki ga AI označi kot DOPIS, ostane uradni izhodni DOPIS
  const normGmailDopis = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "DOPIS",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "UE DOMŽALE",
      vrstaStoritve: "DOPOLNITEV VLOGE UE DOMŽALE",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    { fileName: "Gmail - Dopolnitev vloge UE Domžale.pdf" }
  );
  assert.equal(normGmailDopis.fields.vrstaDokumenta, "DOPIS");
  assert.equal(
    normGmailDopis.fields.vrstaStoritve,
    "DOPOLNITEV VLOGE UE DOMŽALE, EMAIL"
  );

  // Običajen račun z naslovom "Izdan račun" (brez e-mail ozadja) ostane P_RAČUN
  const normPlainInvoice = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "SAM D.O.O. DOMŽALE",
      stDobaviteljeveFakture: "PRA26 004794",
      vrstaStoritve: "",
      neto: 100,
      ddv: 22,
      bruto: 122,
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    { fileName: "Izdan račun PRA26 004794.pdf" }
  );
  assert.equal(normPlainInvoice.fields.vrstaDokumenta, "P_RAČUN");
  assert.equal(normPlainInvoice.fields.naslovnik, "SAM DOMŽALE");
  assert.equal(normPlainInvoice.fields.vrstaStoritve, "");

  // Sumljiva letnica v opisu vs katastrske številke in običajne razlike <= 1 leta
  assert.equal(
    findSuspiciousYearInDescription("ODLOČBA IZ 2016, OBČINA DOMŽALE", "16.11.2026"),
    2016
  );
  assert.equal(
    findSuspiciousYearInDescription("KATASTER STAVBA 1943-521, PARCELA 1245/2", "16.11.2026"),
    null
  );
  assert.equal(
    findSuspiciousYearInDescription("PORAČUN ZA 2025", "16.01.2026"),
    null
  );

  const normSuspiciousYear = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "OBČINA DOMŽALE",
      vrstaStoritve: "ZAPISNIK 2016",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.ok(normSuspiciousYear.missingFields.includes("vrstaStoritve"));
  assert.ok(
    normSuspiciousYear.warnings.includes(formatSuspiciousYearWarning(2016))
  );

  // Generičen opis rokopisa brez datuma ali projekta
  assert.equal(isGenericHandwritingDescription("POŠTA", "ROČNI ZAPIS"), true);
  assert.equal(
    isGenericHandwritingDescription("POŠTA", "ZAPISKI, ROČNI ZAPIS"),
    true
  );
  assert.equal(
    isGenericHandwritingDescription("POŠTA", "DNE 02.12.2026"),
    false
  );
  const normGenericHandwriting = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "DEDNA GORA",
      vrstaStoritve: "ROČNI ZAPISKI",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.ok(normGenericHandwriting.missingFields.includes("vrstaStoritve"));
  assert.ok(
    normGenericHandwriting.warnings.includes(
      GENERIC_HANDWRITING_DESCRIPTION_WARNING
    )
  );

  // Excel izvoz: širina stolpca G >= 22 ter autoFilter čez vse vrstice tabele
  const sampleExcelDocs: DocumentMetadata[] = [
    {
      id: 70001,
      datumA: "2026-11-16",
      datumPrejema: "16.11.2026",
      datumDokumenta: "",
      mesecObracuna: "1.11.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      sifraPodjetja: "2",
      stInterneFakture: "PRA26 004794",
      stDobaviteljeveFakture: "PRA26 004794",
      naslovnik: "ROLTEK",
      vrstaStoritve: "",
      neto: 100,
      ddv: 22,
      bruto: 122,
      valuta: "EUR",
      placano: "",
      zalozenaSredstva: "",
      fileExtension: ".pdf",
    },
    {
      id: 70002,
      datumA: "2026-11-16",
      datumPrejema: "16.11.2026",
      datumDokumenta: "",
      mesecObracuna: "1.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      sifraPodjetja: "2",
      stInterneFakture: "",
      stDobaviteljeveFakture: "",
      naslovnik: "UE DOMŽALE",
      vrstaStoritve: "ODLOČBA, JANA SMOLNIKAR, EMAIL",
      neto: null,
      ddv: null,
      bruto: null,
      valuta: "EUR",
      placano: "",
      zalozenaSredstva: "",
      fileExtension: ".pdf",
    },
  ];
  const exportedWb = buildExcelWorkbook(sampleExcelDocs);
  const exportedSheet = exportedWb.getWorksheet("Evidenca dokumentov");
  assert.ok(exportedSheet, "Delovni list Evidenca dokumentov mora obstajati");
  assert.ok(
    (exportedSheet.getColumn(7).width ?? 0) >= 22,
    "Stolpec G (ŠT DOB. FAKTURE) mora imeti širino >= 22"
  );
  assert.equal(exportedSheet.autoFilter, "A1:R3");

  console.log(
    "23. Preverjanje ', EMAIL' pri dolgih opisih, podčrtajev '_', šifre ČOLN, širine stolpca G in naknadnega urejanja..."
  );

  // 23.1 Ohranitev ', EMAIL' pri dolgem opisu (75+ znakov)
  const longEmailDesc =
    "OBVESTILO O DOPOLNITVI GRADBENE DOKUMENTACIJE ZA PROJEKT KOLESARSKA POT DOMŽALE IN OKOLICA";
  const longWithEmail = appendEmailSuffixIfNeeded("POŠTA", longEmailDesc, true, 65);
  assert.ok(
    longWithEmail.endsWith(", EMAIL"),
    `Dolg opis mora končati z ', EMAIL', dobljeno: ${longWithEmail}`
  );
  assert.ok(
    longWithEmail.length <= 65,
    `Skrajšan opis z ', EMAIL' mora biti <= 65 znakov, dobljeno: ${longWithEmail.length}`
  );

  const normLongEmail = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "UE DOMŽALE",
      vrstaStoritve: longEmailDesc,
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    { fileName: "Gmail - Dopolnitev dokumentacije.pdf" }
  );
  assert.ok(normLongEmail.fields.vrstaStoritve.endsWith(", EMAIL"));
  assert.ok(normLongEmail.fields.vrstaStoritve.length <= 65);

  // 23.2 Zamenjava '_' s presledkom v naslovnik / vrstaStoritve ob ohranitvi P_RAČUN / I_RAČUN
  const normUnderscore = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      stDobaviteljeveFakture: "1234",
      naslovnik: "TRGOVINA_TEST D.O.O.",
      vrstaStoritve: "HIŠA_VIC DOLGI MOST LJ",
      neto: 10,
      ddv: 2.2,
      bruto: 12.2,
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(normUnderscore.fields.naslovnik, "TRGOVINA TEST");
  assert.equal(normUnderscore.fields.vrstaStoritve, "HIŠA VIC DOLGI MOST LJ");

  const parsedUnderscoreMeta = DocumentMetadataSchema.parse({
    id: 70003,
    datumA: "2026-11-16",
    datumPrejema: "16.11.2026",
    mesecObracuna: "1.11.2026",
    vrstaDokumenta: "P_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    stInterneFakture: "1234",
    stDobaviteljeveFakture: "1234",
    naslovnik: "HIŠA_VIC",
    vrstaStoritve: "OBNOVA_FASADE_LJ",
    neto: 100,
    ddv: 22,
    bruto: 122,
    placano: "",
    zalozenaSredstva: "",
    fileExtension: ".pdf",
  });
  assert.equal(parsedUnderscoreMeta.naslovnik, "HIŠA VIC");
  assert.equal(parsedUnderscoreMeta.vrstaStoritve, "OBNOVA FASADE LJ");
  const filenameWithUnderscoreCleaned = generateDocumentFilename({
    ...parsedUnderscoreMeta,
    naslovnik: "HIŠA_VIC",
    vrstaStoritve: "OBNOVA_FASADE_LJ",
  });
  assert.ok(filenameWithUnderscoreCleaned.includes("_P_RAČUN_"));
  assert.ok(filenameWithUnderscoreCleaned.includes("_HIŠA VIC_OBNOVA FASADE LJ_"));

  // 23.3 ČOLN -> samodejna šifra 1 (INPRO 22 DESIGN)
  const normColn = normalizeRawExtractionToResult(
    {
      datumPrejema: "16.11.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "ČOLN",
      vrstaStoritve: "ZAPISKI PRIVEZ",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(normColn.fields.sifraPodjetja, "1");
  assert.equal(normColn.fields.podjetje, "INPRO 22 DESIGN");

  // 23.4 Širina stolpca G >= 22 tudi pri dopisu v obstoječ uvožen delovni zvezek
  const narrowImportWb = new ExcelJS.Workbook();
  const narrowSheet = narrowImportWb.addWorksheet("List1");
  narrowSheet.getColumn(6).width = 12;
  narrowSheet.getColumn(7).width = 12;
  ensureExcelColumnWidths(narrowSheet);
  assert.ok((narrowSheet.getColumn(6).width ?? 0) >= 22);
  assert.ok((narrowSheet.getColumn(7).width ?? 0) >= 22);

  // 23.5 Naknadna posodobitev potrjenega dokumenta v lokalnem arhivu + evidenci
  const editTestDir = await fs.mkdtemp(
    path.join(os.tmpdir(), "inpro-post-edit-")
  );
  const editArchiveDir = path.join(editTestDir, "arhiv");
  const editLedgerPath = path.join(editTestDir, "evidenca.json");
  const prevDriveDirForEdit = process.env.DRIVE_ARCHIVE_DIR;
  try {
    process.env.DRIVE_ARCHIVE_DIR = editArchiveDir;
    const samplePdfBytes = Buffer.from("%PDF-1.4\n%post-edit-test\n", "utf8");
    const initialMeta: DocumentMetadata = {
      id: 70099,
      datumA: "2026-11-10",
      datumPrejema: "10.11.2026",
      datumDokumenta: "",
      mesecObracuna: "1.11.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      sifraPodjetja: "2",
      stInterneFakture: "R-100",
      stDobaviteljeveFakture: "R-100",
      naslovnik: "ROLTEK",
      vrstaStoritve: "ROLOTEH",
      neto: 100,
      ddv: 22,
      bruto: 122,
      valuta: "EUR",
      placano: "",
      zalozenaSredstva: "",
      fileExtension: ".dxf",
    };
    const oldFilename = generateDocumentFilename(initialMeta);
    assert.ok(oldFilename.endsWith(".dxf"));

    const savedArch = await savePdfToLocalArchive(
      initialMeta.datumPrejema,
      oldFilename,
      samplePdfBytes
    );
    if (!savedArch.ok) throw new Error(savedArch.warning);
    assert.equal(savedArch.ok, true);

    const createdRec = await upsertLocalDocument(
      {
        metadata: initialMeta,
        originalFileName: "nacrt_v1.dxf",
        generatedFileName: oldFilename,
        localArchiveRelPath: savedArch.relativePath,
        fileSizeBytes: samplePdfBytes.byteLength,
      },
      editLedgerPath
    );

    const updatedMeta: DocumentMetadata = {
      ...initialMeta,
      datumPrejema: "18.12.2026",
      datumA: computeDatumA("18.12.2026"),
      mesecObracuna: computeMesecObracuna("18.12.2026"),
      naslovnik: "ROLTEK POSODOBLJENO",
      vrstaStoritve: "NOV OPIS",
      placano: "plačano",
    };
    const newFilename = generateDocumentFilename(updatedMeta);
    assert.ok(newFilename.endsWith(".dxf"));
    assert.notEqual(newFilename, oldFilename);

    const movedArch = await movePdfInLocalArchive(
      savedArch.relativePath,
      updatedMeta.datumPrejema,
      newFilename
    );
    assert.equal(movedArch.ok, true);
    assert.equal(movedArch.moved, true);
    assert.notEqual(movedArch.relativePath, savedArch.relativePath);

    const updatedRec = await updateLocalDocument(
      createdRec.record.id,
      (cur) => ({
        ...cur,
        datumA: updatedMeta.datumA,
        datumPrejema: updatedMeta.datumPrejema,
        mesecObracuna: updatedMeta.mesecObracuna,
        naslovnik: updatedMeta.naslovnik,
        vrstaStoritve: updatedMeta.vrstaStoritve,
        placano: updatedMeta.placano,
        generatedFileName: newFilename,
        localArchiveRelPath: movedArch.relativePath,
      }),
      editLedgerPath
    );
    assert.ok(updatedRec);
    assert.equal(updatedRec.record.generatedFileName, newFilename);
    assert.equal(updatedRec.record.localArchiveRelPath, movedArch.relativePath);

    const oldFileCheck = await readPdfFromLocalArchive(savedArch.relativePath);
    const newFileCheck = await readPdfFromLocalArchive(movedArch.relativePath);
    assert.equal(oldFileCheck, null);
    assert.ok(newFileCheck && newFileCheck.equals(samplePdfBytes));
  } finally {
    if (prevDriveDirForEdit === undefined) {
      delete process.env.DRIVE_ARCHIVE_DIR;
    } else {
      process.env.DRIVE_ARCHIVE_DIR = prevDriveDirForEdit;
    }
    await fs.rm(editTestDir, { recursive: true, force: true });
  }

  console.log(
    "24. Preverjanje preskoka čakalne vrste po potrditvi in časovnika AI obdelave..."
  );
  const queueOrderDocs = [
    { uid: "d-70249", status: "confirmed" },
    { uid: "d-70250", status: "processing" },
    { uid: "d-70251", status: "queued" },
    { uid: "d-70252", status: "confirmed" },
    { uid: "d-70253", status: "review" },
    { uid: "d-70254", status: "warning" },
  ];
  assert.equal(
    findNextDocumentUidAfterConfirm(queueOrderDocs, "d-70252"),
    "d-70253"
  );
  assert.equal(
    findNextDocumentUidAfterConfirm(queueOrderDocs, "d-70253"),
    "d-70254"
  );
  // Ko pod seboj ni več pregledanega dokumenta, gre na že pregledanega zgoraj, nikoli nazaj na čakajočega
  const wrapReadyDocs = [
    { uid: "d-70249", status: "confirmed" },
    { uid: "d-70250", status: "processing" },
    { uid: "d-70251", status: "review" },
    { uid: "d-70252", status: "confirmed" },
  ];
  assert.equal(
    findNextDocumentUidAfterConfirm(wrapReadyDocs, "d-70252"),
    "d-70251"
  );
  // Šele ko nikjer ni več že pregledanih nepotrjenih dokumentov, izbere čakajočega
  const onlyQueuedDocs = [
    { uid: "d-70249", status: "confirmed" },
    { uid: "d-70250", status: "processing" },
    { uid: "d-70251", status: "queued" },
    { uid: "d-70252", status: "confirmed" },
  ];
  assert.equal(
    findNextDocumentUidAfterConfirm(onlyQueuedDocs, "d-70252"),
    "d-70250"
  );

  assert.equal(formatElapsedSeconds(1000, 1000), "0 s");
  assert.equal(formatElapsedSeconds(1000, 13_500), "12 s");
  assert.equal(formatElapsedSeconds(1000, 66_000), "1:05");

  console.log(
    "25. Preverjanje skupnega časovnika celotnega paketa (s premorom) in širine stolpca G v .xlsx..."
  );

  // Življenjski cikel štoparice paketa
  let bt = startBatchTimer(INITIAL_BATCH_TIMER_STATE, 1_000, 39, 0, true);
  assert.equal(bt.status, "running");
  assert.equal(computeBatchElapsedMs(bt, 43_000), 42_000);
  assert.equal(formatBatchDuration(computeBatchElapsedMs(bt, 43_000)), "42 s");

  // Prehod na naslednji dokument ne sme ponastaviti skupnega časa
  bt = startBatchTimer(bt, 45_000, 39, 1, false);
  assert.equal(computeBatchElapsedMs(bt, 61_000), 60_000);

  // Pavza ob t=61_000 (skupaj 60_000 ms), čakanje 30 s se NE sme prišteti
  bt = pauseBatchTimer(bt, 61_000);
  assert.equal(bt.status, "paused");
  assert.equal(computeBatchElapsedMs(bt, 91_000), 60_000);

  // Nadaljuj ob t=91_000 -> ob t=126_000 mora biti 95_000 ms ("1 min 35 s")
  bt = resumeBatchTimer(bt, 91_000);
  assert.equal(bt.status, "running");
  assert.equal(computeBatchElapsedMs(bt, 126_000), 95_000);
  assert.equal(
    formatBatchDuration(computeBatchElapsedMs(bt, 126_000)),
    "1 min 35 s"
  );

  // Zaključek ob zadnjem dokumentu zamrzne čas
  bt = completeBatchTimer(bt, 126_000, 39, 39);
  assert.equal(bt.status, "completed");
  assert.equal(bt.completedDocs, 39);
  assert.equal(bt.totalDocs, 39);
  assert.equal(computeBatchElapsedMs(bt, 500_000), 95_000);

  // Oblikovanje ur
  assert.equal(
    formatBatchDuration((3600 + 2 * 60 + 15) * 1000),
    "1 h 02 min 15 s"
  );

  // Ponastavitev
  bt = resetBatchTimer();
  assert.equal(bt.status, "idle");
  assert.equal(computeBatchElapsedMs(bt, 999_000), 0);

  // Dejanski .xlsx zapis + ponovno branje za stolpec G (ŠT DOB. FAKTURE)
  const longInvoiceWb = buildExcelWorkbook([
    {
      ...sampleExcelDocs[0]!,
      stInterneFakture: "000000B102000663495",
      stDobaviteljeveFakture: "000000B102000663495",
    },
  ]);
  const longInvoiceBuf = await longInvoiceWb.xlsx.writeBuffer();
  const reloadedWb = new ExcelJS.Workbook();
  await reloadedWb.xlsx.load(longInvoiceBuf);
  const reloadedSheet = reloadedWb.getWorksheet("Evidenca dokumentov");
  assert.ok(reloadedSheet);
  assert.ok(
    (reloadedSheet.getColumn(6).width ?? 0) >= 22,
    "Stolpec F po zapisu in ponovnem branju .xlsx mora imeti širino >= 22"
  );
  assert.ok(
    (reloadedSheet.getColumn(7).width ?? 0) >= 22,
    "Stolpec G (ŠT DOB. FAKTURE) po zapisu in ponovnem branju .xlsx mora imeti širino >= 22"
  );

  // Tudi ob dopisu v uvožen Excel z ožjim stolpcem G (13) ga ensureExcelColumnWidths razširi na >= 22
  const preNarrowWb = new ExcelJS.Workbook();
  const preNarrowWs = preNarrowWb.addWorksheet("Evidenca");
  preNarrowWs.columns = [
    { header: "A", width: 10 },
    { header: "B", width: 14 },
    { header: "C", width: 14 },
    { header: "D", width: 13 },
    { header: "E", width: 9 },
    { header: "F", width: 22 },
    { header: "G", width: 13 },
  ];
  preNarrowWs.addRow([1, 2, 3, 4, 5, "F1", "000000B102000663495"]);
  const narrowBuf = await preNarrowWb.xlsx.writeBuffer();
  const appendWb = new ExcelJS.Workbook();
  await appendWb.xlsx.load(narrowBuf);
  const appendWs = appendWb.worksheets[0]!;
  ensureExcelColumnWidths(appendWs);
  const appendOutBuf = await appendWb.xlsx.writeBuffer();
  const verifyAppendWb = new ExcelJS.Workbook();
  await verifyAppendWb.xlsx.load(appendOutBuf);
  assert.ok((verifyAppendWb.worksheets[0]!.getColumn(7).width ?? 0) >= 22);

  console.log(
    "26. Preverjanje samodejnega razpakiranja .zip arhivov in zanesljivega branja datotek..."
  );
  const uploadZip = new JSZip();
  uploadZip.folder("mapa");
  uploadZip.file("mapa/racun_1.pdf", Buffer.from("%PDF-1.4\n%pdf1\n", "utf8"));
  uploadZip.file("dopis_2.pdf", Buffer.from("%PDF-1.4\n%pdf2\n", "utf8"));
  uploadZip.file("__MACOSX/._racun_1.pdf", Buffer.from("appledouble", "utf8"));
  uploadZip.file("prazna.pdf", Buffer.alloc(0));
  const uploadZipBytes = await uploadZip.generateAsync({ type: "uint8array" });

  const unpackedEntries = await expandZipArchiveBytes(uploadZipBytes);
  assert.equal(unpackedEntries.length, 2);
  assert.deepEqual(
    unpackedEntries.map((e) => e.name).sort(),
    ["dopis_2.pdf", "racun_1.pdf"]
  );
  assert.equal(
    Buffer.from(
      unpackedEntries.find((e) => e.name === "racun_1.pdf")!.bytes
    ).toString("utf8"),
    "%PDF-1.4\n%pdf1\n"
  );

  const nonEmptyFile = new File([Buffer.from("%PDF-1.4\n%ok\n", "utf8")], "ok.pdf", {
    type: "application/pdf",
  });
  const readBackNonEmpty = await readFileBytesReliably(nonEmptyFile);
  assert.equal(readBackNonEmpty.byteLength, "%PDF-1.4\n%ok\n".length);

  const zeroFile = new File([], "empty.pdf", { type: "application/pdf" });
  const readBackZero = await readFileBytesReliably(zeroFile);
  assert.equal(readBackZero.byteLength, 0);

  console.log(
    "27. Preverjanje šifre 1 (INPRO 22 DESIGN / FZCO), AI prepoznave in migracije..."
  );
  assert.deepEqual(
    DEFAULT_COMPANIES.map((c) => c.code),
    ["6", "1", "5"]
  );
  const fzcoDefault = DEFAULT_COMPANIES.find((c) => c.code === "1");
  assert.ok(fzcoDefault);
  assert.equal(fzcoDefault.name, "INPRO 22 DESIGN");
  for (const alias of [
    "INPRO 22 INNOVATIVE DESIGN FZCO",
    "INPRO 22 INNOVATIVE DESIGN",
    "INPRO22 INNOVATIVE DESIGN FZCO",
    "ENPRO22 INNOVATIVE DESIGN FZCO",
    "INNOVATIVE DESIGN FZCO",
    "INPRO 22 FZCO",
    "INPRO FZCO",
    "INOVATIVNO PROJEKTIRANJE 22",
  ]) {
    assert.ok(fzcoDefault.aliases.includes(alias), alias);
  }

  // Prepoznava vseh vzdevkov in besedila za šifro 3
  for (const variant of [
    "INPRO 22 INNOVATIVE DESIGN FZCO",
    "INPRO 22 INNOVATIVE DESIGN",
    "INPRO22 INNOVATIVE DESIGN FZCO",
    "ENPRO22 INNOVATIVE DESIGN FZCO",
    "INNOVATIVE DESIGN FZCO",
    "INPRO 22 FZCO",
    "INPRO FZCO",
  ]) {
    const normVariant = normalizeRawExtractionToResult(
      {
        datumPrejema: "08.12.2026",
        vrstaDokumenta: "P_RAČUN",
        podjetje: variant,
        stDobaviteljeveFakture: "FZ-101",
        naslovnik: "DUBAI SUPPLIER",
        neto: 100,
        ddv: 0,
        bruto: 100,
      },
      DEFAULT_COMPANIES,
      "gemini",
      "Gemini",
      true
    );
    assert.equal(normVariant.fields.podjetje, "INPRO 22 DESIGN");
    assert.equal(normVariant.fields.sifraPodjetja, "1");
  }

  // Samodejna prepoznava iz besedila ("INPRO ... FZCO"), tudi če AI vrne šifro 2
  const normFromContextText = normalizeRawExtractionToResult(
    {
      datumPrejema: "08.12.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      stDobaviteljeveFakture: "FZ-202",
      naslovnik: "EMIRATES TELECOM",
      neto: 50,
      ddv: 0,
      bruto: 50,
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    {
      fileName: "Invoice_FZ-202.pdf",
      sourceText: "Customer: INPRO 22 INNOVATIVE DESIGN FZCO, Dubai Silicon Oasis",
    }
  );
  assert.equal(normFromContextText.fields.podjetje, "INPRO 22 DESIGN");
  assert.equal(normFromContextText.fields.sifraPodjetja, "1");

  // Zaščita pred vpisom lastnega podjetja šifre 3 v polje naslovnik
  assert.equal(isOwnCompanyName("INPRO 22 INNOVATIVE DESIGN FZCO"), true);
  assert.equal(isOwnCompanyName("INPRO FZCO"), true);
  const normFzcoInNaslovnik = normalizeRawExtractionToResult(
    {
      datumPrejema: "08.12.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO 22 INNOVATIVE DESIGN FZCO",
      stDobaviteljeveFakture: "FZ-303",
      naslovnik: "INPRO 22 INNOVATIVE DESIGN FZCO",
      neto: 100,
      ddv: 0,
      bruto: 100,
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.ok(normFzcoInNaslovnik.missingFields.includes("naslovnik"));
  assert.ok(
    normFzcoInNaslovnik.warnings.includes(OWN_COMPANY_RECIPIENT_WARNING)
  );

  // Migracija ohrani uporabniška podjetja in brez podvajanja doda šifro 3
  const customWithLegacy = [
    {
      code: "2",
      name: "INPRO GROUP D.O.O.",
      aliases: ["INPRO 22 D.O.O."],
    },
    {
      code: "4",
      name: "INOVATIVNO PROJEKTIRANJE 22",
      aliases: ["PROJEKTIVA STUDIO 26"],
    },
    {
      code: "9",
      name: "MOJE PODJETJE D.O.O.",
      aliases: ["MOJE"],
    },
  ];
  const migratedCustom = migrateCompaniesRegistry(customWithLegacy);
  assert.equal(migratedCustom.migrated, true);
  assert.deepEqual(
    migratedCustom.companies.map((c) => c.code),
    ["6", "1", "9"]
  );
  assert.equal(migratedCustom.companies[2]?.name, "MOJE PODJETJE D.O.O.");
  const migratedCustomAgain = migrateCompaniesRegistry(migratedCustom.companies);
  assert.equal(migratedCustomAgain.migrated, false);

  assert.ok(promptText.includes("INPRO 22 INNOVATIVE DESIGN FZCO"));
  assert.ok(promptText.includes("INPRO 22 DESIGN"));
  assert.ok(promptText.includes("[šifra 1]"));
  assert.ok(promptText.includes("[šifra 6]"));

  console.log(
    "28. Preverjanje internih e-mailov (INPRO GROUP -> INPRO GROUP = DOPIS) in datumov DD.MM.LLLL v opisih..."
  );

  // 28.a Normalizacija datumov z vodilnimi ničlami v vrstaStoritve (brez poseganja v parcele/fakture)
  assert.equal(
    normalizeDatesInDescription("SESTANEK 3.12.2026"),
    "SESTANEK 03.12.2026"
  );
  assert.equal(
    normalizeDatesInDescription("ROK 13.3.2026 IN 5. 4. 2026"),
    "ROK 13.03.2026 IN 05.04.2026"
  );
  assert.equal(
    normalizeDatesInDescription("PARCELA 1245/2, STAVBA 1943-521, REF 1.2.2026/3"),
    "PARCELA 1245/2, STAVBA 1943-521, REF 1.2.2026/3"
  );

  const normDatedDesc = normalizeRawExtractionToResult(
    {
      datumPrejema: "08.12.2026",
      vrstaDokumenta: "POŠTA",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "PLAN DELA",
      vrstaStoritve: "PLAN DELA 3.12.2026, SESTANEK 13.3.2026",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(
    normDatedDesc.fields.vrstaStoritve,
    "PLAN DELA 03.12.2026, SESTANEK 13.03.2026"
  );

  // 28.b Interni e-mail INPRO GROUP -> INPRO GROUP ostane DOPIS z ', EMAIL' (tudi pri dolgem opisu)
  const internalEmlText = [
    "From: Luka Povhe <luka@inpro-projektiranje.com>",
    "To: Igor Povhe <igor@inprogroup.si>",
    "Subject: Razpored dela 3.12.2026",
    "",
    "Zdravo, prilagam razpored dela.",
  ].join("\n");
  assert.equal(isInternalInproEmailContext(internalEmlText), true);

  const normInternalEmail = normalizeRawExtractionToResult(
    {
      datumPrejema: "03.12.2026",
      vrstaDokumenta: "DOPIS",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "IGOR POVHE",
      vrstaStoritve:
        "INTERNI RAZPORED DELA ZA TEREN IN PROJEKTIRANJE ZA DATUM 3.12.2026 V LJUBLJANI",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    {
      fileName: "Gmail - Razpored dela.pdf",
      sourceText: internalEmlText,
    }
  );
  assert.equal(normInternalEmail.fields.vrstaDokumenta, "DOPIS");
  assert.ok(normInternalEmail.fields.vrstaStoritve.endsWith(", EMAIL"));
  assert.ok(normInternalEmail.fields.vrstaStoritve.length <= 65);
  assert.ok(
    !normInternalEmail.fields.vrstaStoritve.includes(" 3.12.2026")
  );

  // 28.c Skeniran Gmail brez izvlečenega besedila, kjer AI za internega naslovnika vrne DOPIS -> ohrani DOPIS
  const normInternalVisualEmail = normalizeRawExtractionToResult(
    {
      datumPrejema: "03.12.2026",
      vrstaDokumenta: "DOPIS",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "IGOR POVHE",
      vrstaStoritve: "NAČRT DELA ZA 3.12.2026",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    { fileName: "Gmail - Načrt dela.pdf" }
  );
  assert.equal(normInternalVisualEmail.fields.vrstaDokumenta, "DOPIS");
  assert.equal(
    normInternalVisualEmail.fields.vrstaStoritve,
    "NAČRT DELA ZA 03.12.2026, EMAIL"
  );

  // 28.d E-pošta, ki jo pošlje INPRO (tudi zunanji stranki), je DOPIS + ', EMAIL'
  const externalEmailText = [
    "From: Luka Povhe <luka@inpro-projektiranje.com>",
    "To: UE Domžale <referat@ue-domzale.si>",
    "Subject: Dopolnitev vloge 3.12.2026",
  ].join("\n");
  assert.equal(isInternalInproEmailContext(externalEmailText), false);
  const normExternalEmail = normalizeRawExtractionToResult(
    {
      datumPrejema: "03.12.2026",
      vrstaDokumenta: "DOPIS",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "UE DOMŽALE",
      vrstaStoritve: "DOPOLNITEV VLOGE 3.12.2026",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    {
      fileName: "Gmail - Dopolnitev vloge.pdf",
      sourceText: externalEmailText,
    }
  );
  assert.equal(normExternalEmail.fields.vrstaDokumenta, "DOPIS");
  assert.equal(
    normExternalEmail.fields.vrstaStoritve,
    "DOPOLNITEV VLOGE 03.12.2026, EMAIL"
  );

  const incomingEmailText = [
    "From: UE Domžale <referat@ue-domzale.si>",
    "To: Luka Povhe <luka@inpro-projektiranje.com>",
    "Subject: Poziv k dopolnitvi",
  ].join("\n");
  const normIncomingEmail = normalizeRawExtractionToResult(
    {
      datumPrejema: "03.12.2026",
      vrstaDokumenta: "DOPIS",
      podjetje: "INPRO GROUP D.O.O.",
      naslovnik: "UE DOMŽALE",
      vrstaStoritve: "POZIV K DOPOLNITVI 3.12.2026",
    },
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    {
      fileName: "Gmail - Poziv.pdf",
      sourceText: incomingEmailText,
    }
  );
  assert.equal(normIncomingEmail.fields.vrstaDokumenta, "POŠTA");
  assert.ok(normIncomingEmail.fields.vrstaStoritve.endsWith(", EMAIL"));
  assert.equal(normIncomingEmail.fields.sifraPodjetja, "6");

  // 29. Varnostni testi (Excel Formula Injection, bela lista + magic-bytes, Zip Bomb, Zod meje, getClientIp)
  console.log("29. Preverjanje varnostnih zaščit (Excel, Upload Allowlist, Zip Bomb, Zod, IP)...");

  // 29.a Excel Formula Injection
  assert.equal(
    sanitizeExcelCellText('=HYPERLINK("http://x","klik")'),
    '\'=HYPERLINK("http://x","klik")'
  );
  assert.equal(sanitizeExcelCellText("+cmd|'/C calc'!A0"), "'+cmd|'/C calc'!A0");
  assert.equal(sanitizeExcelCellText("-1+1"), "'-1+1");
  assert.equal(sanitizeExcelCellText("@SUM(A1:A2)"), "'@SUM(A1:A2)");
  assert.equal(sanitizeExcelCellText("\t=1+1"), "'\t=1+1");
  assert.equal(sanitizeExcelCellText("\r+2"), "'\r+2");
  assert.equal(sanitizeExcelCellText("UE DOMŽALE"), "UE DOMŽALE");

  const formulaRow = buildDocumentRowValues({
    id: 70999,
    datumA: "2026-12-08",
    datumPrejema: "08.12.2026",
    datumDokumenta: "",
    mesecObracuna: "1.12.2026",
    vrstaDokumenta: "POŠTA",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    stInterneFakture: "",
    stDobaviteljeveFakture: "=1+1",
    naslovnik: "@EVIL",
    vrstaStoritve: "+POZOR",
    neto: 100,
    ddv: 22,
    bruto: 122,
    valuta: "EUR",
    placano: "",
    zalozenaSredstva: "",
  });
  assert.equal(typeof formulaRow[0], "number");
  assert.equal(formulaRow[6], "'=1+1");
  assert.equal(formulaRow[8], "'@EVIL");
  assert.equal(formulaRow[9], "'+POZOR");
  assert.equal(typeof formulaRow[10], "number");
  assert.equal(typeof formulaRow[11], "number");
  assert.equal(typeof formulaRow[12], "number");

  // 29.b Stroga bela lista datotek + magic-bytes
  for (const [name, buf] of [
    ["stran.html", Buffer.from("<html><script>alert(1)</script></html>")],
    ["stran.htm", Buffer.from("<html></html>")],
    ["ikona.svg", Buffer.from("<svg xmlns='http://www.w3.org/2000/svg'></svg>")],
    ["makro.xlsm", Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00])],
    ["skripta.js", Buffer.from("console.log(1)")],
    ["program.exe", Buffer.from("MZ\x90\x00")],
  ] as const) {
    assert.equal(
      validateUploadedDocumentBuffer(buf, name).valid,
      false,
      `Datoteka ${name} mora biti zavrnjena`
    );
  }

  // Lažni neprazni dokumenti brez ustreznih magic bajtov
  assert.equal(
    validateUploadedDocumentBuffer(Buffer.from("NOT_A_PDF"), "fake.pdf").valid,
    false
  );
  assert.equal(
    validateUploadedDocumentBuffer(Buffer.from("NOT_A_JPG"), "fake.jpg").valid,
    false
  );
  assert.equal(
    validateUploadedDocumentBuffer(Buffer.from("NOT_A_PNG"), "fake.png").valid,
    false
  );
  assert.equal(
    validateUploadedDocumentBuffer(Buffer.from("NOT_A_WEBP"), "fake.webp").valid,
    false
  );
  assert.equal(
    validateUploadedDocumentBuffer(Buffer.from("NOT_A_DOCX"), "fake.docx").valid,
    false
  );

  // Veljavni podpisi magic-bytes
  assert.equal(
    validateUploadedDocumentBuffer(
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      "slika.png"
    ).valid,
    true
  );
  assert.equal(
    validateUploadedDocumentBuffer(
      Buffer.from([0x52, 0x49, 0x46, 0x46, 0x10, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50]),
      "slika.webp"
    ).valid,
    true
  );
  assert.equal(
    validateUploadedDocumentBuffer(Buffer.alloc(0), "prazno.pdf").valid,
    true
  );

  // 29.c Zip Bomb meje (> 200 vnosov)
  const manyEntriesZip = new JSZip();
  for (let i = 0; i < 205; i++) {
    manyEntriesZip.file(`doc_${i}.txt`, "vsebina");
  }
  const manyEntriesBuffer = new Uint8Array(
    await manyEntriesZip.generateAsync({ type: "nodebuffer" })
  );
  await assert.rejects(
    () => inspectZipArchiveLimits(manyEntriesBuffer),
    (err: unknown) => err instanceof ZipLimitError
  );
  await assert.rejects(
    () => expandZipArchiveBytes(manyEntriesBuffer),
    (err: unknown) => err instanceof ZipLimitError
  );

  // 29.d Zod meje (Prompt Injection / DoS)
  assert.equal(
    AiRawExtractionSchema.safeParse({ naslovnik: "A".repeat(201) }).success,
    false
  );
  assert.equal(
    AiRawExtractionSchema.safeParse({
      uncertainFields: Array.from({ length: 21 }, (_, idx) => `polje_${idx}`),
    }).success,
    false
  );
  const validMetaStub = {
    id: 70001,
    datumA: "2026-12-08",
    datumPrejema: "08.12.2026",
    mesecObracuna: "1.12.2026",
    vrstaDokumenta: "POŠTA" as const,
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "2",
    stInterneFakture: "",
    stDobaviteljeveFakture: "",
    naslovnik: "UE DOMŽALE",
    vrstaStoritve: "DOPOLNITEV VLOGE",
    neto: null,
    ddv: null,
    bruto: null,
    placano: "" as const,
    zalozenaSredstva: "" as const,
  };
  assert.equal(
    ExportExcelRequestSchema.safeParse({
      documents: Array.from({ length: 501 }, (_, idx) => ({
        ...validMetaStub,
        id: 70001 + idx,
      })),
    }).success,
    false
  );

  // 29.e Varno branje IP
  const vercelReq = new Request("https://primer.si/api/auth/login", {
    headers: {
      "x-vercel-forwarded-for": "198.51.100.10",
      "x-forwarded-for": "203.0.113.99, 10.0.0.1",
    },
  });
  assert.equal(getClientIp(vercelReq), "198.51.100.10");

  const proxyReq = new Request("https://primer.si/api/auth/login", {
    headers: {
      "x-forwarded-for": "spoofed-client, real-proxy-ip",
    },
  });
  assert.equal(getClientIp(proxyReq), "real-proxy-ip");

  const prevVercelFlag = process.env.VERCEL;
  try {
    process.env.VERCEL = "1";
    const spoofedForwardedReq = new Request("https://primer.si/api/auth/login", {
      headers: {
        "x-forwarded-for": "203.0.113.99",
        "x-real-ip": "198.51.100.10",
      },
    });
    assert.equal(getClientIp(spoofedForwardedReq), "198.51.100.10");

    const spoofedOnlyReq = new Request("https://primer.si/api/auth/login", {
      headers: {
        "x-forwarded-for": "203.0.113.99",
      },
    });
    assert.equal(getClientIp(spoofedOnlyReq), "unknown");
  } finally {
    if (prevVercelFlag === undefined) delete process.env.VERCEL;
    else process.env.VERCEL = prevVercelFlag;
  }

  // 29.e2 CSRF: ponarejen X-Forwarded-Host ne sme dovoliti tujega izvora
  assert.equal(
    isSameOriginMutationRequest({
      method: "POST",
      headers: new Headers({
        host: "improprojektiranje22.vercel.app",
        origin: "https://evil.example",
        "x-forwarded-host": "evil.example",
      }),
      nextUrl: { host: "improprojektiranje22.vercel.app" },
    }),
    false
  );
  assert.equal(
    isSameOriginMutationRequest({
      method: "POST",
      headers: new Headers({
        host: "improprojektiranje22.vercel.app",
        origin: "https://improprojektiranje22.vercel.app",
      }),
      nextUrl: { host: "improprojektiranje22.vercel.app" },
    }),
    true
  );
  assert.equal(
    isSameOriginMutationRequest({
      method: "POST",
      headers: new Headers({
        host: "improprojektiranje22.vercel.app",
        "sec-fetch-site": "cross-site",
        origin: "https://improprojektiranje22.vercel.app",
      }),
      nextUrl: { host: "improprojektiranje22.vercel.app" },
    }),
    false
  );

  // 29.f Privzeta hitrost Tier 1 in migracija localStorage
  assert.deepEqual(migrateWorkspaceQueueSpeed({ queueSpeed: "free_safe" }), {
    queueSpeed: "auto",
    migrated: true,
  });
  assert.deepEqual(migrateWorkspaceQueueSpeed({ queueSpeed: "free" }), {
    queueSpeed: "auto",
    migrated: true,
  });
  assert.deepEqual(
    migrateWorkspaceQueueSpeed({
      queueSpeed: "free_safe",
      queueSpeedMigrationVersion: 2,
    }),
    {
      queueSpeed: "free_safe",
      migrated: false,
    }
  );
  assert.deepEqual(migrateWorkspaceQueueSpeed({ queueSpeed: "fast" }), {
    queueSpeed: "fast",
    migrated: true,
  });

  // 29.g Brskalniški Uint8Array, mešani ZIP arhiv in prazno .eml opozorilo
  const browserFakePdf = new Uint8Array([0x4e, 0x4f, 0x54, 0x5f, 0x50, 0x44, 0x46]);
  const browserFakePdfRes = validateUploadedDocumentBuffer(browserFakePdf, "ponaredek.pdf");
  assert.equal(browserFakePdfRes.valid, false);
  assert.equal(
    browserFakePdfRes.error,
    "Datoteka ni veljaven PDF (manjka %PDF- glava)."
  );

  const mixedZip = new JSZip();
  mixedZip.file("napad.html", "<html><script>alert(1)</script></html>");
  mixedZip.file("ikona.svg", "<svg></svg>");
  mixedZip.file("makro.xlsm", Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00]));
  mixedZip.file("ponaredek.pdf", "NOT_A_PDF_CONTENT");
  mixedZip.file("veljaven.pdf", "%PDF-1.4\n1 0 obj\n<<>>\nendobj\n%%EOF");
  const mixedZipBuf = new Uint8Array(
    await mixedZip.generateAsync({ type: "nodebuffer" })
  );
  const unpackedMixed = await expandZipArchiveBytes(mixedZipBuf);
  const acceptedFromMixed = unpackedMixed.filter(
    (entry) => validateUploadedDocumentBuffer(entry.bytes, entry.name).valid
  );
  assert.deepEqual(
    acceptedFromMixed.map((entry) => entry.name),
    ["veljaven.pdf"]
  );

  const emptyEmlOut = await extractTextFromOfficeOrTextBuffer(
    Buffer.from("Hi!", "utf8"),
    "prazno.eml"
  );
  assert.equal(emptyEmlOut.text, "");
  assert.equal(
    emptyEmlOut.warning,
    "E-poštno sporočilo (.eml) ne vsebuje berljivega besedila."
  );

  // 30. Podpora za zneske v dolarjih ($ / USD) poleg EUR (AI, model, preimenovanje, Excel)
  console.log("30. Preverjanje podpore za valuto USD ($ / USD) in privzeto EUR...");

  // 30.a Prompt vsebuje navodilo za prepoznavo valute USD/EUR
  assert.ok(promptText.includes('"valuta": "EUR | USD"'));
  assert.ok(promptText.includes("USD"));
  assert.ok(promptText.includes("US$"));

  // 30.b Normalizacija kode valute in zaznava iz besedila
  assert.equal(normalizeCurrencyCode("USD"), "USD");
  assert.equal(normalizeCurrencyCode("$"), "USD");
  assert.equal(normalizeCurrencyCode("US$"), "USD");
  assert.equal(normalizeCurrencyCode("usd"), "USD");
  assert.equal(normalizeCurrencyCode("EUR"), "EUR");
  assert.equal(normalizeCurrencyCode("€"), "EUR");
  assert.equal(normalizeCurrencyCode(undefined), "EUR");
  assert.equal(normalizeCurrencyCode(null), "EUR");
  assert.equal(normalizeCurrencyCode(""), "EUR");
  assert.equal(formatCurrencyAmount(1250.5, "USD"), "1250,50 $");
  assert.equal(formatCurrencyAmount(1250.5, "EUR"), "1250,50 €");
  assert.equal(detectCurrencyFromText("Invoice Total: $1,250.50 USD"), "USD");
  assert.equal(detectCurrencyFromText("Skupaj za plačilo: 793,00 EUR"), "EUR");
  assert.equal(detectCurrencyFromText("Brez oznake valute 100,00"), null);

  // 30.c AI ekstrakcija + normalizacija USD in privzeto EUR brez izgube natančnosti
  const usdRaw = AiRawExtractionSchema.parse({
    datumPrejema: "15.12.2026",
    vrstaDokumenta: "P_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    stDobaviteljeveFakture: "INV-US-4401",
    naslovnik: "OPENAI LLC",
    vrstaStoritve: "API UPORABA",
    neto: 1000.25,
    ddv: 250.25,
    bruto: 1250.5,
    valuta: "$",
  });
  const usdNormalized = normalizeRawExtractionToResult(
    usdRaw,
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(usdNormalized.fields.valuta, "USD");
  assert.equal(usdNormalized.fields.neto, 1000.25);
  assert.equal(usdNormalized.fields.ddv, 250.25);
  assert.equal(usdNormalized.fields.bruto, 1250.5);
  assert.equal(usdNormalized.warnings.length, 0);

  // Če AI izpusti valuto, v besedilu pa je izrecno USD / $, fallback zazna USD
  const usdFallbackNorm = normalizeRawExtractionToResult(
    AiRawExtractionSchema.parse({
      datumPrejema: "15.12.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      stDobaviteljeveFakture: "INV-US-4402",
      naslovnik: "VERCEL INC",
      vrstaStoritve: "GOSTOVANJE",
      neto: 20,
      ddv: 0,
      bruto: 20,
    }),
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true,
    { sourceText: "VERCEL INC\nInvoice #INV-US-4402\nAmount Due: $20.00 USD\nDate: 15.12.2026" }
  );
  assert.equal(usdFallbackNorm.fields.valuta, "USD");

  // Če AI eksplicitno vrne EUR, ostane EUR
  const eurDefaultNorm = normalizeRawExtractionToResult(
    AiRawExtractionSchema.parse({
      datumPrejema: "15.12.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      stDobaviteljeveFakture: "R-12",
      naslovnik: "ROLTEK",
      vrstaStoritve: "",
      neto: 100,
      ddv: 22,
      bruto: 122,
    }),
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(eurDefaultNorm.fields.valuta, "EUR");

  // Opozorilo pri neskladju zneskov za USD prikaže simbol $
  const usdMismatchNorm = normalizeRawExtractionToResult(
    AiRawExtractionSchema.parse({
      datumPrejema: "15.12.2026",
      vrstaDokumenta: "P_RAČUN",
      podjetje: "INPRO GROUP D.O.O.",
      stDobaviteljeveFakture: "INV-US-4403",
      naslovnik: "ACME INC",
      neto: 100,
      ddv: 10,
      bruto: 120,
      valuta: "US$",
    }),
    DEFAULT_COMPANIES,
    "gemini",
    "Gemini",
    true
  );
  assert.equal(usdMismatchNorm.fields.valuta, "USD");
  assert.ok(
    usdMismatchNorm.warnings.some((w) => w.includes("110.00 $") && w.includes("120.00 $")),
    `Pričakovano opozorilo s simbolom $, dobljeno: ${usdMismatchNorm.warnings.join(" | ")}`
  );

  // Mock adapter prepozna USD račun z ameriškim zapisom števil ($1,250.50)
  const usdMockRes = extractWithMockAdapter({
    text: [
      "INVOICE",
      "Dobavitelj: CLOUD SERVICES INC",
      "Prejemnik: INPRO GROUP D.O.O.",
      "Datum: 15.12.2026",
      "Račun št.: US-9001",
      "Subtotal: $1,000.50",
      "Tax: $250.00",
      "Total: $1,250.50 USD",
    ].join("\n"),
    fileName: "invoice_usd.pdf",
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(usdMockRes.fields.vrstaDokumenta, "P_RAČUN");
  assert.equal(usdMockRes.fields.valuta, "USD");
  assert.equal(usdMockRes.fields.neto, 1000.5);
  assert.equal(usdMockRes.fields.ddv, 250);
  assert.equal(usdMockRes.fields.bruto, 1250.5);

  // 30.d DocumentMetadataSchema privzeto EUR in normalizacija USD
  const parsedDefaultCurrencyDoc = DocumentMetadataSchema.parse({
    id: 70900,
    datumA: "2026-12-15",
    datumPrejema: "15.12.2026",
    mesecObracuna: "1.12.2026",
    vrstaDokumenta: "P_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "6",
    stInterneFakture: "R-700",
    stDobaviteljeveFakture: "R-700",
    naslovnik: "ROLTEK",
    vrstaStoritve: "",
    neto: 500,
    ddv: 110,
    bruto: 610,
  });
  assert.equal(parsedDefaultCurrencyDoc.valuta, "EUR");

  const parsedUsdDoc = DocumentMetadataSchema.parse({
    id: 70901,
    datumA: "2026-12-15",
    datumPrejema: "15.12.2026",
    mesecObracuna: "1.12.2026",
    vrstaDokumenta: "P_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "6",
    stInterneFakture: "US-2026-15",
    stDobaviteljeveFakture: "US-2026-15",
    naslovnik: "ACME CLOUD INC",
    vrstaStoritve: "LICENCE PROGRAMSKA OPREMA",
    neto: 1000.25,
    ddv: 250.25,
    bruto: 1250.5,
    valuta: "$",
  });
  assert.equal(parsedUsdDoc.valuta, "USD");
  assert.equal(parsedUsdDoc.neto, 1000.25);
  assert.equal(parsedUsdDoc.ddv, 250.25);
  assert.equal(parsedUsdDoc.bruto, 1250.5);

  // 30.e Generiranje imena datoteke za USD vs EUR
  const usdFilename = generateDocumentFilename(parsedUsdDoc);
  assert.equal(
    usdFilename,
    "70901_P_RAČUN_US-2026-15_ACME CLOUD INC_LICENCE PROGRAMSKA OPREMA_1250,5 USD_INPRO GROUP D.O.O._prejeto dne 15.12.2026.pdf"
  );
  const eurFilenameUnchanged = generateDocumentFilename(parsedDefaultCurrencyDoc);
  assert.equal(
    eurFilenameUnchanged,
    "70900_P_RAČUN_R-700_ROLTEK__610 EUR_INPRO GROUP D.O.O._prejeto dne 15.12.2026.pdf"
  );
  assert.equal(
    generateDocumentFilename(parsedUsdDoc, {
      customTemplate: "{ID}_{ZNESEK_EUR}_{VALUTA}",
      caseStyle: "as_is",
    }),
    "70901_1250,5 USD_USD.pdf"
  );

  // 30.f Excel izvoz: nov delovni zvezek in dodajanje v obstoječo predlogo (EUR + USD)
  const mixedCurrencyWb = buildExcelWorkbook([
    parsedDefaultCurrencyDoc,
    parsedUsdDoc,
  ]);
  const mixedBuf = await mixedCurrencyWb.xlsx.writeBuffer();
  const readMixedWb = new ExcelJS.Workbook();
  await readMixedWb.xlsx.load(mixedBuf);
  const mixedSheet = readMixedWb.getWorksheet("Evidenca dokumentov");
  assert.ok(mixedSheet);

  const eurExcelRow = mixedSheet.getRow(2);
  assert.equal(eurExcelRow.getCell(11).value, 500);
  assert.equal(eurExcelRow.getCell(12).value, 110);
  assert.equal(eurExcelRow.getCell(13).value, 610);
  assert.equal(eurExcelRow.getCell(11).numFmt, EXCEL_EUR_NUM_FMT);
  assert.equal(eurExcelRow.getCell(12).numFmt, EXCEL_EUR_NUM_FMT);
  assert.equal(eurExcelRow.getCell(13).numFmt, EXCEL_EUR_NUM_FMT);
  assert.ok(String(eurExcelRow.getCell(17).value).includes("610 EUR"));

  const usdExcelRow = mixedSheet.getRow(3);
  assert.equal(usdExcelRow.getCell(11).value, 1000.25);
  assert.equal(usdExcelRow.getCell(12).value, 250.25);
  assert.equal(usdExcelRow.getCell(13).value, 1250.5);
  assert.equal(usdExcelRow.getCell(11).numFmt, EXCEL_USD_NUM_FMT);
  assert.equal(usdExcelRow.getCell(12).numFmt, EXCEL_USD_NUM_FMT);
  assert.equal(usdExcelRow.getCell(13).numFmt, EXCEL_USD_NUM_FMT);
  assert.ok(String(usdExcelRow.getCell(17).value).includes("1250,5 USD"));

  // Dodajanje USD vrstice v obstoječo EUR predlogo (vključno s slovenskim Excel formatom [$€-424])
  assert.equal(resolveAmountNumFmt("USD", "#,##0.00 €"), EXCEL_USD_NUM_FMT);
  assert.equal(resolveAmountNumFmt("USD", "#,##0.00 [$€-424]"), EXCEL_USD_NUM_FMT);
  assert.equal(resolveAmountNumFmt("EUR", "#,##0.00 [$€-424]"), "#,##0.00 [$€-424]");
  assert.equal(resolveAmountNumFmt("EUR", EXCEL_USD_NUM_FMT), EXCEL_EUR_NUM_FMT);
  assert.equal(resolveAmountNumFmt("USD", "$#,##0.00"), "$#,##0.00");

  const appendTemplateWb = buildExcelWorkbook([parsedDefaultCurrencyDoc]);
  const appendSheet = appendTemplateWb.getWorksheet("Evidenca dokumentov")!;
  const eurTemplateRow = appendSheet.getRow(2);
  const appendedUsdRow = appendSheet.getRow(3);
  buildDocumentRowValues(parsedUsdDoc).forEach((val, idx) => {
    appendedUsdRow.getCell(idx + 1).value = val;
  });
  styleDataRow(appendedUsdRow, false, false, eurTemplateRow, parsedUsdDoc.valuta);
  assert.equal(appendedUsdRow.getCell(11).numFmt, EXCEL_USD_NUM_FMT);
  assert.equal(appendedUsdRow.getCell(12).numFmt, EXCEL_USD_NUM_FMT);
  assert.equal(appendedUsdRow.getCell(13).numFmt, EXCEL_USD_NUM_FMT);

  // Shranjevanje USD zapisa v lokalno evidenco (evidenca.json)
  const tmpUsdLedgerPath = path.join(
    os.tmpdir(),
    `inpro22-usd-ledger-${Date.now()}.json`
  );
  try {
    await upsertLocalDocument(
      {
        metadata: parsedUsdDoc,
        originalFileName: "acme_usd.pdf",
        generatedFileName: usdFilename,
        localArchiveRelPath: `2026/2026-12/15.12.2026/${usdFilename}`,
        fileSizeBytes: 512,
      },
      tmpUsdLedgerPath
    );
    const usdListed = await listLocalDocuments(tmpUsdLedgerPath);
    assert.equal(usdListed.documents.length, 1);
    assert.equal(usdListed.documents[0]!.valuta, "USD");
    assert.equal(usdListed.documents[0]!.bruto, 1250.5);
  } finally {
    await fs.unlink(tmpUsdLedgerPath).catch(() => {});
  }

  console.log("31. Preverjanje zaznave datuma dokumenta, ločevanja prejeto/izdano dne in novega Excel stolpca (UTC Date)...");
  const issuedInvoiceResult = extractWithMockAdapter({
    text: [
      "Dobavitelj: ROLTEK d.o.o.",
      "Kupec: INPRO GROUP d.o.o.",
      "Račun št.: 2026-1055",
      "Datum izdaje: 03.12.2026",
      "Datum zapadlosti: 18.12.2026",
      "Datum prejema: 15.12.2026",
      "Osnova za DDV: 100,00 EUR",
      "DDV 22%: 22,00 EUR",
      "Skupaj za plačilo: 122,00 EUR",
    ].join("\n"),
    fileName: "roltek_racun.pdf",
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(issuedInvoiceResult.fields.datumDokumenta, "03.12.2026");
  assert.equal(issuedInvoiceResult.confidence.datumDokumenta, "high");

  const shortYearInvoiceResult = extractWithMockAdapter({
    text: [
      "IZDANI RAČUN",
      "INPRO GROUP d.o.o.",
      "Datum izdaje: 19.12.26",
      "Rok plačila: 31.12.26",
      "Skupaj za plačilo: 100,00 EUR",
    ].join("\n"),
    fileName: "izdani_19.pdf",
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(shortYearInvoiceResult.fields.datumDokumenta, "19.12.2026");

  const englishInvoiceResult = extractWithMockAdapter({
    text: [
      "Invoice Date: 2026-12-05",
      "Due Date: 2026-12-30",
      "Subtotal: $100.00",
      "VAT: $0.00",
      "Total: $100.00 USD",
    ].join("\n"),
    fileName: "us_invoice.pdf",
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(englishInvoiceResult.fields.datumDokumenta, "05.12.2026");

  const dopisIssueResult = extractWithMockAdapter({
    text: [
      "UPRAVNA ENOTA DOMŽALE",
      "Ljubljana, dne 7. 12. 2026",
      "Zadeva: Dopolnitev vloge, Anton Glavač",
    ].join("\n"),
    fileName: "dopis_ue.pdf",
    companies: DEFAULT_COMPANIES,
  });
  assert.equal(dopisIssueResult.fields.datumDokumenta, "07.12.2026");

  // 31.a Dinamične končnice _izdano dne vs _prejeto dne + neodvisnost datumA / mesecObracuna
  const outgoingInvoiceDoc: DocumentMetadata = DocumentMetadataSchema.parse({
    id: 70507,
    datumA: computeDatumA("21.12.2026"),
    datumPrejema: "21.12.2026",
    datumDokumenta: "19.12.2026",
    mesecObracuna: computeMesecObracuna("21.12.2026"),
    vrstaDokumenta: "I_RAČUN",
    podjetje: "INPRO GROUP D.O.O.",
    sifraPodjetja: "6",
    stInterneFakture: "RA26-00312",
    stDobaviteljeveFakture: "",
    naslovnik: "STAVBENIK CELJE",
    vrstaStoritve: "",
    neto: 2800,
    ddv: 616,
    bruto: 3416,
    valuta: "EUR",
    placano: "",
    zalozenaSredstva: "",
  });
  assert.equal(
    generateDocumentFilename(outgoingInvoiceDoc),
    "70507_I_RAČUN_RA26-00312_STAVBENIK CELJE__3416 EUR_INPRO GROUP D.O.O._izdano dne 19.12.2026.pdf"
  );
  assert.equal(outgoingInvoiceDoc.datumA, "2026-12-21");
  assert.equal(outgoingInvoiceDoc.mesecObracuna, "1.12.2026");

  // DOPIS brez datumDokumenta -> pade nazaj na datumPrejema z oznako _izdano dne
  const dopisNoDocDate = generateDocumentFilename({
    id: 70508,
    vrstaDokumenta: "DOPIS",
    naslovnik: "UE DOMŽALE",
    vrstaStoritve: "DOPOLNITEV VLOGE",
    podjetje: "INPRO GROUP D.O.O.",
    datumPrejema: "21.12.2026",
    datumDokumenta: "",
  });
  assert.ok(
    dopisNoDocDate.endsWith("_izdano dne 21.12.2026.pdf"),
    `Pričakovano _izdano dne 21.12.2026.pdf, dobljeno: ${dopisNoDocDate}`
  );

  // P_RAČUN in POŠTA -> ohranita _prejeto dne {datumPrejema}
  const incomingInvoiceName = generateDocumentFilename({
    id: 70509,
    vrstaDokumenta: "P_RAČUN",
    stDobaviteljeveFakture: "P-100",
    naslovnik: "ROLTEK",
    vrstaStoritve: "",
    bruto: 122,
    podjetje: "INPRO GROUP D.O.O.",
    datumPrejema: "21.12.2026",
    datumDokumenta: "19.12.2026",
  });
  assert.ok(
    incomingInvoiceName.endsWith("_prejeto dne 21.12.2026.pdf"),
    `Pričakovano _prejeto dne 21.12.2026.pdf, dobljeno: ${incomingInvoiceName}`
  );
  const incomingMailName = generateDocumentFilename({
    id: 70510,
    vrstaDokumenta: "POŠTA",
    naslovnik: "OBČINA VODICE",
    vrstaStoritve: "ODLOČBA",
    podjetje: "INPRO GROUP D.O.O.",
    datumPrejema: "21.12.2026",
    datumDokumenta: "19.12.2026",
  });
  assert.ok(
    incomingMailName.endsWith("_prejeto dne 21.12.2026.pdf"),
    `Pričakovano _prejeto dne 21.12.2026.pdf, dobljeno: ${incomingMailName}`
  );

  // Novi Excel izvoz vsebuje 18. stolpec R = DATUM DOKUMENTA kot pravi UTC Date (dd.mm.yyyy)
  assert.equal(EXCEL_COLUMNS.length, 18);
  assert.equal(excelColumnNumberToLetter(18), "R");
  const issueWb = buildExcelWorkbook([outgoingInvoiceDoc]);
  const issueBuf = await issueWb.xlsx.writeBuffer();
  const readIssueWb = new ExcelJS.Workbook();
  await readIssueWb.xlsx.load(issueBuf);
  const issueSheet = readIssueWb.getWorksheet("Evidenca dokumentov")!;
  assert.equal(issueSheet.getRow(1).getCell(18).value, DOCUMENT_DATE_COLUMN_HEADER);
  const readDocDateVal = issueSheet.getRow(2).getCell(18).value;
  assert.ok(readDocDateVal instanceof Date, "DATUM DOKUMENTA mora biti pravi Excel Date");
  assert.equal(readDocDateVal.toISOString().slice(0, 10), "2026-12-19");
  assert.equal(issueSheet.getRow(2).getCell(18).numFmt, DOCUMENT_DATE_NUM_FMT);
  assert.ok(String(issueSheet.getRow(2).getCell(17).value).endsWith("_izdano dne 19.12.2026.pdf"));
  assert.equal(issueSheet.autoFilter, "A1:R2");

  // Obstoječi 17-stolpčni Excel (A..Q) samodejno dobi nov stolpec R (DATUM DOKUMENTA) kot pravi UTC Date
  const legacyWb = new ExcelJS.Workbook();
  const legacyWs = legacyWb.addWorksheet("Evidenca");
  legacyWs.addRow(EXCEL_COLUMNS.slice(0, 17).map((c) => c.header));
  legacyWs.getRow(1).getCell(17).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF0F766E" },
  };
  const legacySampleValues = buildDocumentRowValues(parsedDefaultCurrencyDoc).slice(0, 17);
  legacyWs.addRow(legacySampleValues);
  const legacyHasHeader = detectHeaderRowInSheet(legacyWs);
  assert.equal(legacyHasHeader, true);
  assert.equal(findIdColumnNumber(legacyWs, legacyHasHeader), 1);
  const beforeInspect = inspectIssueDateColumn(legacyWs, legacyHasHeader);
  assert.equal(beforeInspect.willAddColumn, true);
  assert.equal(beforeInspect.targetColumnNumber, 18);
  assert.equal(beforeInspect.targetColumnLetter, "R");
  const ensured = ensureIssueDateColumnInSheet(legacyWs, legacyHasHeader);
  assert.equal(ensured.added, true);
  assert.equal(ensured.columnNumber, 18);
  assert.equal(legacyWs.getRow(1).getCell(18).value, DOCUMENT_DATE_COLUMN_HEADER);
  assert.deepEqual(legacyWs.getRow(1).getCell(18).fill, legacyWs.getRow(1).getCell(17).fill);
  const nextRowIdx = findLastDataRowNumber(legacyWs) + 1;
  const targetRow = legacyWs.getRow(nextRowIdx);
  buildDocumentRowValues({ ...parsedDefaultCurrencyDoc, id: 70999, datumDokumenta: "09.12.2026" })
    .slice(0, 17)
    .forEach((v, i) => {
      targetRow.getCell(i + 1).value = v;
    });
  writeIssueDateToCell(targetRow.getCell(18), "09.12.2026", legacyWs.getRow(2).getCell(18));
  assert.equal(targetRow.getCell(1).value, 70999);
  const legacyDocDateVal = targetRow.getCell(18).value;
  assert.ok(legacyDocDateVal instanceof Date);
  assert.equal(legacyDocDateVal.toISOString().slice(0, 10), "2026-12-09");
  assert.equal(targetRow.getCell(18).numFmt, DOCUMENT_DATE_NUM_FMT);

  // Obstoječi Excel s stolpcem po meri v R in obstoječim "DATUM DOKUMENTA" v S ne podvoji stolpca
  const customWb = new ExcelJS.Workbook();
  const customWs = customWb.addWorksheet("Custom");
  const customHeaders = [...EXCEL_COLUMNS.slice(0, 17).map((c) => c.header), "OPOMBA", "DATUM DOKUMENTA"];
  customWs.addRow(customHeaders);
  customWs.addRow([...legacySampleValues, "ostane", new Date(Date.UTC(2026, 11, 1))]);
  customWs.getRow(2).getCell(19).numFmt = "dd.mm.yyyy";
  const customInspect = inspectIssueDateColumn(customWs, true);
  assert.equal(customInspect.willAddColumn, false);
  assert.equal(customInspect.columnNumber, 19);
  assert.equal(customInspect.targetColumnLetter, "S");
  const customEnsured = ensureIssueDateColumnInSheet(customWs, true);
  assert.equal(customEnsured.added, false);
  assert.equal(customEnsured.columnNumber, 19);
  const customDateCell = customWs.getRow(3).getCell(19);
  writeIssueDateToCell(customDateCell, "10.12.2026", customWs.getRow(2).getCell(19));
  assert.ok(customDateCell.value instanceof Date);
  assert.equal(customDateCell.value.toISOString().slice(0, 10), "2026-12-10");
  assert.equal(customDateCell.numFmt, "dd.mm.yyyy");

  // 32. Skenirani PDF, Gemini Vision, rokopis in jasne napake API
  console.log("32. Preverjanje skeniranega PDF (Gemini Vision), rokopisa in napak API...");
  const visionPdfBytes = Buffer.from(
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

  const previousAiProvider = process.env.AI_PROVIDER;
  const previousGeminiKey = process.env.GEMINI_API_KEY;
  const previousGeminiModel = process.env.GEMINI_MODEL;
  const previousHandwritingModel = process.env.GEMINI_HANDWRITING_MODEL;
  const originalFetch = globalThis.fetch;

  const geminiSuccessPayload = {
    datumPrejema: "03.12.2026",
    datumDokumenta: "03.12.2026",
    vrstaDokumenta: "POŠTA",
    podjetje: null,
    naslovnik: "JERNEJ JENSTERLE",
    vrstaStoritve: "LUKA POVHE, OGLED OBJEKTA, 03.12.2026",
    hasHandwriting: true,
    handwritingNote:
      "Prebrano iz rokopisa: Jernej Jensterle, Luka Povhe – ogled objekta 03.12.2026",
    uncertainFields: [],
  };

  try {
    process.env.AI_PROVIDER = "mock";
    process.env.GEMINI_API_KEY = "test-gemini-key";
    process.env.GEMINI_MODEL = "gemini-3.5-flash-lite";
    delete process.env.GEMINI_HANDWRITING_MODEL;

    const capturedBodies: Array<Record<string, unknown>> = [];
    const capturedUrls: string[] = [];
    globalThis.fetch = (async (input: RequestInfo | URL, init?: RequestInit) => {
      capturedUrls.push(String(input));
      capturedBodies.push(JSON.parse(String(init?.body ?? "{}")) as Record<string, unknown>);
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [{ text: JSON.stringify(geminiSuccessPayload) }],
              },
            },
          ],
          usageMetadata: {
            promptTokenCount: 12,
            candidatesTokenCount: 24,
            totalTokenCount: 36,
          },
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    }) as typeof fetch;

    const scannedVision = await extractDocumentMetadata(
      "",
      "sken_rokopis.pdf",
      DEFAULT_COMPANIES,
      visionPdfBytes,
      "gemini-3.5-flash-lite",
      undefined,
      true,
      "application/pdf",
      true
    );
    assert.equal(scannedVision.provider, "gemini");
    assert.equal(
      scannedVision.warnings.some((w) => w.includes("izbrisljivega besedila")),
      false,
      "Skeniran PDF z Gemini Vision ne sme vrniti opozorila o neizbrisljivem besedilu"
    );
    assert.equal(
      scannedVision.warnings.some((w) => w.includes("Podjetje ni bilo jasno prepoznano")),
      false,
      "Privzeta dodelitev INPRO GROUP na ročnem listku ne sme biti napaka ekstrakcije"
    );
    assert.equal(scannedVision.fields.sifraPodjetja, "6");
    const scannedBody = capturedBodies[0] as {
      contents?: Array<{ parts?: Array<{ inlineData?: { mimeType?: string; data?: string }; text?: string }> }>;
      systemInstruction?: { parts?: Array<{ text?: string }> };
    };
    const scannedInline = scannedBody.contents?.[0]?.parts?.find((part) => part.inlineData);
    assert.equal(scannedInline?.inlineData?.mimeType, "application/pdf");
    assert.ok(
      (scannedInline?.inlineData?.data?.length ?? 0) > 20,
      "Skeniran PDF mora biti poslan kot inlineData application/pdf"
    );

    capturedBodies.length = 0;
    capturedUrls.length = 0;
    const handwritingResult = await extractDocumentMetadata(
      "Delni OCR sloj z nekaj tiskanimi znaki na skenu dokumenta.",
      "rokopis.pdf",
      DEFAULT_COMPANIES,
      visionPdfBytes,
      "gemini-3.5-flash-lite",
      undefined,
      true,
      "application/pdf",
      true,
      { handwritingMode: true, forceVision: true }
    );
    assert.equal(handwritingResult.provider, "gemini");
    assert.ok(
      capturedUrls[0]?.includes(HANDWRITING_PRECISION_MODEL),
      "Ponovi za rokopis mora uporabiti natančnejši model, ne flash-lite"
    );
    assert.equal(capturedUrls[0]?.includes("flash-lite"), false);
    const handwritingBody = capturedBodies[0] as {
      contents?: Array<{ parts?: Array<{ inlineData?: { mimeType?: string } }> }>;
      systemInstruction?: { parts?: Array<{ text?: string }> };
      generationConfig?: { thinkingConfig?: { thinkingBudget?: number } };
    };
    assert.ok(
      handwritingBody.contents?.[0]?.parts?.some((part) => part.inlineData),
      "handwritingMode mora prisilno poslati vizualne podatke"
    );
    const handwritingPrompt = handwritingBody.systemInstruction?.parts?.[0]?.text ?? "";
    assert.ok(handwritingPrompt.includes("STROGI POSTOPEK ZA ROKOPIS"));
    assert.ok(handwritingPrompt.includes("Prebrano iz rokopisa"));
    assert.equal(handwritingBody.generationConfig?.thinkingConfig?.thinkingBudget, 8192);
    assert.equal(
      handwritingResult.handwritingNote,
      geminiSuccessPayload.handwritingNote
    );

    globalThis.fetch = (async () =>
      new Response(
        JSON.stringify({
          error: { message: "Internal error from Gemini", status: "INTERNAL" },
        }),
        { status: 500, headers: { "Content-Type": "application/json" } }
      )) as typeof fetch;

    let apiErrorMessage = "";
    try {
      await extractDocumentMetadata(
        "",
        "sken_napaka.pdf",
        DEFAULT_COMPANIES,
        visionPdfBytes,
        "gemini-3.5-flash-lite",
        undefined,
        true,
        "application/pdf",
        true
      );
    } catch (err) {
      apiErrorMessage = err instanceof Error ? err.message : String(err);
    }
    assert.ok(apiErrorMessage.includes("500"), "Napaka API mora vsebovati dejanski status");
    assert.equal(
      apiErrorMessage.includes("izbrisljivega besedila"),
      false,
      "Napaka API se ne sme zamaskirati s sporočilom o skeniranem PDF"
    );
    assert.ok(
      apiErrorMessage.includes("Internal error from Gemini") ||
        apiErrorMessage.includes("Napaka Gemini API"),
      "Uporabnik mora dobiti konkreten razlog napake Gemini"
    );

    delete process.env.GEMINI_API_KEY;
    process.env.AI_PROVIDER = "mock";
    let missingKeyMessage = "";
    try {
      await extractDocumentMetadata(
        "",
        "sken_brez_kljuca.pdf",
        DEFAULT_COMPANIES,
        visionPdfBytes,
        undefined,
        undefined,
        true,
        "application/pdf",
        true
      );
    } catch (err) {
      missingKeyMessage = err instanceof Error ? err.message : String(err);
    }
    assert.ok(
      missingKeyMessage.includes("GEMINI_API_KEY"),
      "Brez ključa mora skeniran PDF vrniti jasen razlog, ne mock opozorila"
    );
    assert.equal(missingKeyMessage.includes("izbrisljivega besedila"), false);
  } finally {
    globalThis.fetch = originalFetch;
    if (previousAiProvider === undefined) delete process.env.AI_PROVIDER;
    else process.env.AI_PROVIDER = previousAiProvider;
    if (previousGeminiKey === undefined) delete process.env.GEMINI_API_KEY;
    else process.env.GEMINI_API_KEY = previousGeminiKey;
    if (previousGeminiModel === undefined) delete process.env.GEMINI_MODEL;
    else process.env.GEMINI_MODEL = previousGeminiModel;
    if (previousHandwritingModel === undefined) {
      delete process.env.GEMINI_HANDWRITING_MODEL;
    } else {
      process.env.GEMINI_HANDWRITING_MODEL = previousHandwritingModel;
    }
  }

  console.log("VSI TESTI OSNOVNE LOGIKE SO USPEŠNO OPRAVLJENI!");
}

run().catch((err) => {
  console.error("Napaka pri preverjanju:", err);
  process.exit(1);
});
