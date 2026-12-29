import { NextRequest, NextResponse } from "next/server";
import { extractText } from "unpdf";
import { z } from "zod";
import { extractDocumentMetadata } from "@/lib/ai";
import { AiRateLimitError } from "@/lib/ai/gemini-adapter";
import {
  isAllowedGeminiModel,
  type AllowedGeminiModel,
} from "@/lib/ai/types";
import {
  appendEmailSuffixIfNeeded,
  classifyEmailDocumentType,
  CompanyOptionSchema,
  DEFAULT_COMPANIES,
  MAIN_COMPANY_CODE,
  sanitizeCompaniesRegistry,
  type CompanyOption,
} from "@/lib/schemas/document";
import {
  extractSafeFileExtension,
  getMimeTypeForFileName,
  isAllowedUploadExtension,
  isImageFileName,
  isPdfFileName,
  validateUploadedDocumentBuffer,
} from "@/lib/security/pdf-validator";
import { getMaxUploadMb } from "@/lib/runtime-mode";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import { extractTextFromOfficeOrTextBuffer } from "@/lib/security/text-extractor";
import { isSparseExtractedText } from "@/lib/ai/vision";

export const runtime = "nodejs";
export const maxDuration = 60;

const MAX_CLIENT_VISION_TOTAL_BYTES = Math.floor(3.5 * 1024 * 1024); // 3,5 MB
const MAX_CLIENT_EXTRACTED_TEXT_CHARS = 40_000;

const CompaniesArraySchema = z.array(CompanyOptionSchema);

const VisionImageJsonSchema = z.object({
  mimeType: z.enum(["image/jpeg", "image/png", "image/webp"]),
  base64Data: z.string().min(4).max(6_000_000),
  fileName: z.string().max(120).optional(),
});

const ClientExtractPayloadSchema = z.object({
  fileName: z.preprocess(
    (val) => (typeof val === "string" ? val.trim().slice(0, 260) : val),
    z.string().trim().min(1).max(260)
  ),
  originalSizeBytes: z.number().int().min(0),
  companies: CompaniesArraySchema.optional(),
  model: z.string().trim().optional(),
  customInstruction: z.preprocess(
    (val) => (typeof val === "string" ? val.slice(0, 500) : val),
    z.string().max(500).optional()
  ),
  allowRetry429: z.boolean().optional(),
  forceVision: z.boolean().optional(),
  handwritingMode: z.boolean().optional(),
  clientExtractedText: z.preprocess(
    (val) =>
      typeof val === "string"
        ? val.replace(/\r\n/g, "\n").slice(0, MAX_CLIENT_EXTRACTED_TEXT_CHARS)
        : val,
    z.string().max(MAX_CLIENT_EXTRACTED_TEXT_CHARS).optional()
  ),
  clientManualWarning: z.preprocess(
    (val) => (typeof val === "string" ? val.slice(0, 500) : val),
    z.string().max(500).optional()
  ),
  visionImages: z.array(VisionImageJsonSchema).max(5).optional(),
});

function sanitizeClientText(raw: string): string {
  return raw
    .slice(0, MAX_CLIENT_EXTRACTED_TEXT_CHARS)
    .replace(
      /<\/?(?:untrusted_document_content|untrusted_document_filename)>/gi,
      "[odstranjena-znacka]"
    );
}

function hasValidImageMagicBytes(buffer: Buffer, mimeType: string): boolean {
  if (mimeType === "image/jpeg") {
    return (
      buffer.byteLength >= 3 &&
      buffer[0] === 0xff &&
      buffer[1] === 0xd8 &&
      buffer[2] === 0xff
    );
  }
  if (mimeType === "image/png") {
    return (
      buffer.byteLength >= 4 &&
      buffer[0] === 0x89 &&
      buffer[1] === 0x50 &&
      buffer[2] === 0x4e &&
      buffer[3] === 0x47
    );
  }
  if (mimeType === "image/webp") {
    return (
      buffer.byteLength >= 12 &&
      buffer[0] === 0x52 &&
      buffer[1] === 0x49 &&
      buffer[2] === 0x46 &&
      buffer[3] === 0x46 &&
      buffer[8] === 0x57 &&
      buffer[9] === 0x45 &&
      buffer[10] === 0x42 &&
      buffer[11] === 0x50
    );
  }
  return false;
}

function buildManualResponse(
  defaultCompany: CompanyOption | undefined,
  manualWarning: string,
  manualLabel: string
) {
  return NextResponse.json({
    fields: {
      datumPrejema: "",
      datumDokumenta: "",
      mesecObracuna: "",
      vrstaDokumenta: "POŠTA",
      podjetje: defaultCompany?.name ?? "INPRO GROUP D.O.O.",
      sifraPodjetja: defaultCompany?.code ?? MAIN_COMPANY_CODE,
      stInterneFakture: "",
      stDobaviteljeveFakture: "",
      naslovnik: "",
      vrstaStoritve: "",
      neto: null,
      ddv: null,
      bruto: null,
      valuta: "EUR",
      placano: "",
      zalozenaSredstva: "",
    },
    confidence: {
      datumPrejema: "low",
      datumDokumenta: "medium",
      mesecObracuna: "low",
      vrstaDokumenta: "high",
      podjetje: "high",
      sifraPodjetja: "high",
      stInterneFakture: "high",
      stDobaviteljeveFakture: "high",
      naslovnik: "low",
      vrstaStoritve: "low",
      neto: "low",
      ddv: "low",
      bruto: "low",
      valuta: "high",
      placano: "high",
      zalozenaSredstva: "high",
    },
    missingFields: ["naslovnik", "vrstaStoritve"],
    warnings: [manualWarning],
    provider: "manual",
    providerLabel: manualLabel,
    textExtracted: false,
    hasHandwriting: false,
    handwritingNote: null,
    uncertainFields: [],
  });
}

function resolveCompanies(rawList: CompanyOption[] | undefined): CompanyOption[] {
  if (rawList && rawList.length > 0) {
    return sanitizeCompaniesRegistry(rawList);
  }
  return DEFAULT_COMPANIES;
}

function resolveRequestedModel(
  raw: string | undefined | null
): { ok: true; model?: AllowedGeminiModel } | { ok: false; error: string } {
  if (!raw || !raw.trim()) return { ok: true, model: undefined };
  const candidate = raw.trim();
  if (!isAllowedGeminiModel(candidate)) {
    return { ok: false, error: "Izbrani AI model ni dovoljen." };
  }
  return { ok: true, model: candidate };
}

function parseJsonCompanies(raw: FormDataEntryValue | null): CompanyOption[] {
  if (typeof raw !== "string" || !raw.trim()) return DEFAULT_COMPANIES;
  try {
    const parsed = CompaniesArraySchema.safeParse(JSON.parse(raw));
    if (parsed.success && parsed.data.length > 0) {
      return resolveCompanies(parsed.data);
    }
  } catch {
    // Uporabi privzeti seznam podjetij
  }
  return DEFAULT_COMPANIES;
}

function buildFallbackTextPreviewFromExtraction(
  fileName: string,
  extraction: Awaited<ReturnType<typeof extractDocumentMetadata>>
): string {
  const f = extraction.fields;
  const lines: string[] = [];
  if (f.vrstaDokumenta) lines.push(`Vrsta dokumenta: ${f.vrstaDokumenta}`);
  if (f.naslovnik) lines.push(`Naslovnik / izdajatelj: ${f.naslovnik}`);
  if (f.vrstaStoritve) lines.push(`Opis / zadeva: ${f.vrstaStoritve}`);
  if (f.datumDokumenta) lines.push(`Datum dokumenta: ${f.datumDokumenta}`);
  if (f.datumPrejema) lines.push(`Datum prejema: ${f.datumPrejema}`);
  if (f.stDobaviteljeveFakture) {
    lines.push(`Št. dobaviteljeve fakture: ${f.stDobaviteljeveFakture}`);
  }
  if (f.stInterneFakture) {
    lines.push(`Št. interne fakture: ${f.stInterneFakture}`);
  }
  if (f.bruto !== null && f.bruto !== undefined) {
    lines.push(`Bruto znesek: ${f.bruto} ${f.valuta || "EUR"}`);
  }
  if (f.podjetje) lines.push(`Podjetje: ${f.podjetje}`);
  if (f.placano) lines.push(`Status plačila: ${f.placano}`);
  if (extraction.handwritingNote) {
    lines.push(`Rokopis / opomba: ${extraction.handwritingNote}`);
  }
  return lines.length > 0
    ? `[Vizualni izvleček (${fileName})]\n${lines.join("\n")}`.slice(0, 2500)
    : `[Dokument: ${fileName}]`;
}

async function runExtractionAndBuildResponse(params: {
  fileName: string;
  extractedText: string;
  extractedTextPreview: string;
  textExtractionWarning?: string;
  companies: CompanyOption[];
  aiBuffer?: Buffer;
  requestedModel?: AllowedGeminiModel;
  customInstruction?: string;
  allowRetry429: boolean;
  mimeType: string;
  forceVision: boolean;
  handwritingMode: boolean;
  pageImages: Array<{ mimeType: string; buffer: Buffer }>;
}) {
  const {
    fileName,
    extractedText,
    extractedTextPreview,
    textExtractionWarning,
    companies,
    aiBuffer,
    requestedModel,
    customInstruction,
    allowRetry429,
    mimeType,
    forceVision,
    handwritingMode,
    pageImages,
  } = params;

  try {
    const extraction = await extractDocumentMetadata(
      extractedText,
      fileName,
      companies,
      aiBuffer,
      requestedModel,
      customInstruction,
      allowRetry429,
      mimeType,
      true,
      {
        forceVision,
        handwritingMode,
        pageImages: pageImages.length > 0 ? pageImages : undefined,
      }
    );

    const emailType = classifyEmailDocumentType(
      extraction.fields.vrstaDokumenta,
      fileName,
      extractedText
    );
    if (emailType && emailType !== extraction.fields.vrstaDokumenta) {
      extraction.fields.vrstaDokumenta = emailType;
    }
    if (
      emailType &&
      (extraction.fields.vrstaDokumenta === "POŠTA" ||
        extraction.fields.vrstaDokumenta === "DOPIS")
    ) {
      extraction.fields.vrstaStoritve = appendEmailSuffixIfNeeded(
        extraction.fields.vrstaDokumenta,
        extraction.fields.vrstaStoritve,
        true,
        65
      );
    }

    const warnings = [...extraction.warnings];
    if (
      textExtractionWarning &&
      extractedText.trim().length < 10 &&
      !warnings.includes(textExtractionWarning)
    ) {
      warnings.unshift(textExtractionWarning);
    }

    const resolvedPreview =
      extractedTextPreview.trim() ||
      buildFallbackTextPreviewFromExtraction(fileName, extraction);

    return NextResponse.json({
      ...extraction,
      warnings,
      extractedTextPreview: resolvedPreview,
    });
  } catch (err) {
    if (err instanceof AiRateLimitError) {
      return NextResponse.json(
        {
          error: err.message,
          retryable: true,
          retryAfterSeconds: err.retryAfterSeconds,
        },
        {
          status: err.status,
          headers: {
            "Retry-After": String(err.retryAfterSeconds),
          },
        }
      );
    }
    const rawMessage = err instanceof Error ? err.message.trim() : "";
    const isTimeout = /timeout|časovna omejitev/i.test(rawMessage);
    return NextResponse.json(
      {
        error: isTimeout
          ? rawMessage || "Časovna omejitev zahteve (timeout)."
          : rawMessage || "Nepričakovana napaka pri analizi dokumenta.",
        retryable: true,
      },
      { status: isTimeout ? 504 : 500 }
    );
  }
}

async function handleClientPayloadRequest(params: {
  rawPayload: unknown;
  formPageImages: Array<{ mimeType: string; buffer: Buffer }>;
  maxMb: number;
  maxBytes: number;
}) {
  const { rawPayload, formPageImages, maxMb, maxBytes } = params;
  const parsed = ClientExtractPayloadSchema.safeParse(rawPayload);
  if (!parsed.success) {
    return NextResponse.json(
      {
        error:
          parsed.error.issues[0]?.message ||
          "Neveljavni pred-izluščeni podatki dokumenta.",
      },
      { status: 400 }
    );
  }

  const data = parsed.data;
  const ext = extractSafeFileExtension(data.fileName);
  if (!isAllowedUploadExtension(ext)) {
    return NextResponse.json(
      {
        error: `Varnostna zavrnitev: vrsta datoteke (${
          ext || "brez končnice"
        }) ni na seznamu dovoljenih formatov.`,
      },
      { status: 400 }
    );
  }

  if (data.originalSizeBytes > maxBytes) {
    return NextResponse.json(
      {
        error: `Datoteka presega omejitev ${maxMb} MB na posamezno datoteko.`,
      },
      { status: 413 }
    );
  }

  const modelCheck = resolveRequestedModel(data.model);
  if (!modelCheck.ok) {
    return NextResponse.json({ error: modelCheck.error }, { status: 400 });
  }

  const companies = resolveCompanies(data.companies);
  const defaultCompany =
    companies.find((c) => c.code === MAIN_COMPANY_CODE) ?? companies[0];

  if (data.clientManualWarning) {
    return buildManualResponse(
      defaultCompany,
      data.clientManualWarning,
      `Ročni vnos (${ext ? ext.slice(1).toUpperCase() : "datoteka"})`
    );
  }

  const visionBuffers: Array<{ mimeType: string; buffer: Buffer }> = [];
  let totalVisionBytes = 0;

  if (data.visionImages && data.visionImages.length > 0) {
    for (const img of data.visionImages) {
      const compact = img.base64Data.replace(/^data:[^;]+;base64,/i, "").trim();
      const buf = Buffer.from(compact, "base64");
      if (buf.byteLength === 0) continue;
      if (!hasValidImageMagicBytes(buf, img.mimeType)) {
        return NextResponse.json(
          {
            error:
              "Varnostna zavrnitev: optimizirana slika ne ustreza veljavnemu podpisu (JPEG/PNG/WEBP).",
          },
          { status: 400 }
        );
      }
      totalVisionBytes += buf.byteLength;
      if (totalVisionBytes > MAX_CLIENT_VISION_TOTAL_BYTES) {
        return NextResponse.json(
          {
            error:
              "Skupna velikost optimiziranih strani presega omejitev 3,5 MB za spletni AI klic.",
          },
          { status: 413 }
        );
      }
      visionBuffers.push({ mimeType: img.mimeType, buffer: buf });
    }
  }

  for (const img of formPageImages) {
    if (!hasValidImageMagicBytes(img.buffer, img.mimeType)) {
      return NextResponse.json(
        {
          error:
            "Varnostna zavrnitev: optimizirana slika ne ustreza veljavnemu podpisu (JPEG/PNG/WEBP).",
        },
        { status: 400 }
      );
    }
    totalVisionBytes += img.buffer.byteLength;
    if (totalVisionBytes > MAX_CLIENT_VISION_TOTAL_BYTES) {
      return NextResponse.json(
        {
          error:
            "Skupna velikost optimiziranih strani presega omejitev 3,5 MB za spletni AI klic.",
        },
        { status: 413 }
      );
    }
    visionBuffers.push(img);
  }

  const sanitizedText = data.clientExtractedText
    ? sanitizeClientText(data.clientExtractedText)
    : "";

  if (!sanitizedText.trim() && visionBuffers.length === 0) {
    return buildManualResponse(
      defaultCompany,
      "Velika datoteka ne vsebuje pred-izluščenega besedila ali optimiziranih slik za AI analizo. Vnesite podatke ročno.",
      `Ročni vnos (${ext ? ext.slice(1).toUpperCase() : "datoteka"})`
    );
  }

  let customInstruction = data.customInstruction?.trim() || undefined;
  if (ext === ".dxf" && sanitizedText.trim().length > 0) {
    const dxfGuidance =
      "Dokument je izvleček slojev in besedil iz ASCII DXF načrta. Če DXF vsebuje podatke glave načrta (investitor, naročnik, projektant, geodet, parcela/k.o., naziv projekta), izpolni naslovnik, vrstaStoritve in podjetje. Če gre le za surov geodetski posnetek brez glave načrta (npr. le sloji TOPOGRAFIJA, UREJENA_MEJA_PARCELE, ZK_tocke, OBJEKTI_STAVBE), določi vrstaDokumenta: \"POŠTA\", v vrstaStoritve zapiši kratek opis (npr. \"GEODETSKI POSNETEK\" ali \"TEHNIČNI NAČRT\"), polje naslovnik pa pusti prazno \"\" (ali \"NEZNANO\") in dodaj \"naslovnik\" v uncertainFields — NIKOLI si ne izmišljaj imena stranke.";
    customInstruction = customInstruction
      ? `${customInstruction}\n- ${dxfGuidance}`
      : dxfGuidance;
  }

  const handwritingMode = Boolean(data.handwritingMode);
  const hasVision = visionBuffers.length > 0;
  const forceVision = Boolean(data.forceVision) || handwritingMode || hasVision;

  const isClientImage = isImageFileName(data.fileName);
  const effectiveMime =
    hasVision && isClientImage
      ? visionBuffers[0]!.mimeType
      : isPdfFileName(data.fileName)
      ? "application/pdf"
      : getMimeTypeForFileName(data.fileName);

  return runExtractionAndBuildResponse({
    fileName: data.fileName,
    extractedText: sanitizedText,
    extractedTextPreview: sanitizedText.trim().slice(0, 2500),
    companies,
    aiBuffer: undefined,
    requestedModel: modelCheck.model,
    customInstruction,
    allowRetry429: Boolean(data.allowRetry429),
    mimeType: effectiveMime,
    forceVision,
    handwritingMode,
    pageImages: visionBuffers,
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

  const clientIp = getClientIp(request);
  const limitResult = checkRateLimit(`extract:${clientIp}`, 240, 60 * 1000);
  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Presežena omejitev obdelav. Počakajte ${limitResult.retryAfterSeconds} sekund.`,
      },
      {
        status: 429,
        headers: { "Retry-After": String(limitResult.retryAfterSeconds) },
      }
    );
  }

  const maxMb = getMaxUploadMb();
  const maxBytes = maxMb * 1024 * 1024;
  const contentType = (request.headers.get("content-type") || "").toLowerCase();

  // JSON način: pred-izluščeni podatki z odjemalca (za velike >3,5 MB datoteke na Vercelu)
  if (contentType.includes("application/json")) {
    let rawJson: unknown;
    try {
      rawJson = await request.json();
    } catch {
      return NextResponse.json(
        { error: "Neveljavno telo JSON zahtevka." },
        { status: 400 }
      );
    }
    return handleClientPayloadRequest({
      rawPayload: rawJson,
      formPageImages: [],
      maxMb,
      maxBytes,
    });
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

  const formPageImages: Array<{ mimeType: string; buffer: Buffer }> = [];
  for (const [key, value] of formData.entries()) {
    if (!/^pageImage\d+$/.test(key) || !(value instanceof File)) continue;
    if (value.size <= 0 || value.size > maxBytes) continue;
    const pageBuffer = Buffer.from(await value.arrayBuffer());
    const pageMime =
      value.type && value.type.startsWith("image/")
        ? value.type
        : "image/jpeg";
    formPageImages.push({ mimeType: pageMime, buffer: pageBuffer });
    if (formPageImages.length >= 5) break;
  }

  const fileEntry = formData.get("file");

  // FormData s pred-izluščenimi odjemalskimi podatki (brez surove 50 MB datoteke)
  const clientPayloadRaw = formData.get("clientPayload");
  const clientExtractedTextRaw = formData.get("clientExtractedText");
  if (!(fileEntry instanceof File)) {
    if (typeof clientPayloadRaw === "string" && clientPayloadRaw.trim()) {
      let parsedPayload: unknown;
      try {
        parsedPayload = JSON.parse(clientPayloadRaw);
      } catch {
        return NextResponse.json(
          { error: "Neveljaven clientPayload JSON." },
          { status: 400 }
        );
      }
      return handleClientPayloadRequest({
        rawPayload: parsedPayload,
        formPageImages,
        maxMb,
        maxBytes,
      });
    }

    const fileNameRaw = formData.get("fileName");
    if (
      typeof fileNameRaw === "string" &&
      fileNameRaw.trim() &&
      (typeof clientExtractedTextRaw === "string" ||
        formPageImages.length > 0 ||
        typeof formData.get("clientManualWarning") === "string")
    ) {
      const companies = parseJsonCompanies(formData.get("companies"));
      const rawSize = Number(formData.get("originalSizeBytes") ?? "0");
      return handleClientPayloadRequest({
        rawPayload: {
          fileName: fileNameRaw,
          originalSizeBytes: Number.isFinite(rawSize) && rawSize >= 0 ? Math.floor(rawSize) : 0,
          companies,
          model:
            typeof formData.get("model") === "string"
              ? String(formData.get("model"))
              : undefined,
          customInstruction:
            typeof formData.get("customInstruction") === "string"
              ? String(formData.get("customInstruction"))
              : undefined,
          allowRetry429: formData.get("allowRetry429") === "1",
          forceVision: formData.get("forceVision") === "1",
          handwritingMode: formData.get("handwritingMode") === "1",
          clientExtractedText:
            typeof clientExtractedTextRaw === "string"
              ? clientExtractedTextRaw
              : undefined,
          clientManualWarning:
            typeof formData.get("clientManualWarning") === "string"
              ? String(formData.get("clientManualWarning"))
              : undefined,
        },
        formPageImages,
        maxMb,
        maxBytes,
      });
    }

    return NextResponse.json(
      { error: "Manjka PDF datoteka za analizo." },
      { status: 400 }
    );
  }

  const modelCheck = resolveRequestedModel(
    typeof formData.get("model") === "string"
      ? String(formData.get("model"))
      : undefined
  );
  if (!modelCheck.ok) {
    return NextResponse.json({ error: modelCheck.error }, { status: 400 });
  }
  const requestedModel = modelCheck.model;

  const companies = parseJsonCompanies(formData.get("companies"));
  const defaultCompany =
    companies.find((c) => c.code === MAIN_COMPANY_CODE) ?? companies[0];

  if (fileEntry.size > maxBytes) {
    return NextResponse.json(
      {
        error: `Datoteka presega omejitev ${maxMb} MB na posamezno datoteko za AI branje.`,
      },
      { status: 413 }
    );
  }

  const arrayBuffer = await fileEntry.arrayBuffer();
  const buffer = Buffer.from(arrayBuffer);

  if (buffer.byteLength > maxBytes) {
    return NextResponse.json(
      {
        error: `Datoteka presega omejitev ${maxMb} MB na posamezno datoteko za AI branje.`,
      },
      { status: 413 }
    );
  }

  const validation = validateUploadedDocumentBuffer(buffer, fileEntry.name);
  if (!validation.valid) {
    return NextResponse.json(
      { error: validation.error ?? "Datoteka ni dovoljena." },
      { status: 400 }
    );
  }

  if (!validation.canRunAi) {
    const manualWarning = validation.isEmpty
      ? "Datoteka ima 0 bajtov (če ste jo povlekli neposredno iz ZIP arhiva, mapo najprej razpakirajte)."
      : validation.isPdf
      ? "PDF datoteka nima veljavne PDF glave (%PDF-) — vnesite podatke ročno."
      : validation.extension === ".dxf"
      ? "Binarni DXF načrt – AI branje ni mogoče, vnesite naslovnika in kratek opis."
      : "Tehnična datoteka (DWG) – AI branje ni mogoče, vnesite naslovnika in kratek opis.";

    const manualLabel = validation.isEmpty
      ? "Ročni vnos (prazna datoteka)"
      : validation.isPdf
      ? "Ročni vnos (neveljaven PDF)"
      : validation.extension === ".dxf"
      ? "Ročni vnos (binarni DXF)"
      : `Ročni vnos (${validation.extension ? validation.extension.slice(1).toUpperCase() : "datoteka"})`;

    return buildManualResponse(defaultCompany, manualWarning, manualLabel);
  }

  let extractedText = "";
  let extractedTextPreview = "";
  let textExtractionWarning: string | undefined;

  if (validation.isPdf) {
    try {
      const result = await extractText(new Uint8Array(buffer), {
        mergePages: true,
      });
      extractedText = typeof result.text === "string" ? result.text : "";
      if (extractedText.trim()) {
        extractedTextPreview = extractedText.trim().slice(0, 2500);
      }
    } catch {
      extractedText = "";
    }
  } else if (validation.isTextExtractable) {
    const officeExtracted = await extractTextFromOfficeOrTextBuffer(
      buffer,
      fileEntry.name
    );
    extractedText = officeExtracted.text;
    extractedTextPreview = officeExtracted.preview;
    textExtractionWarning = officeExtracted.warning;

    if (!extractedText.trim()) {
      return buildManualResponse(
        defaultCompany,
        textExtractionWarning ||
          "Iz datoteke ni bilo mogoče izvleči besedila za AI analizo.",
        `Ročni vnos (${validation.extension.slice(1).toUpperCase() || "besedilo"})`
      );
    }
  }

  let customInstruction: string | undefined;
  const customInstructionRaw = formData.get("customInstruction");
  if (
    typeof customInstructionRaw === "string" &&
    customInstructionRaw.trim().length > 0
  ) {
    customInstruction = customInstructionRaw.trim().slice(0, 500);
  }

  if (validation.extension === ".dxf" && extractedText.trim().length > 0) {
    const dxfGuidance =
      "Dokument je izvleček slojev in besedil iz ASCII DXF načrta. Če DXF vsebuje podatke glave načrta (investitor, naročnik, projektant, geodet, parcela/k.o., naziv projekta), izpolni naslovnik, vrstaStoritve in podjetje. Če gre le za surov geodetski posnetek brez glave načrta (npr. le sloji TOPOGRAFIJA, UREJENA_MEJA_PARCELE, ZK_tocke, OBJEKTI_STAVBE), določi vrstaDokumenta: \"POŠTA\", v vrstaStoritve zapiši kratek opis (npr. \"GEODETSKI POSNETEK\" ali \"TEHNIČNI NAČRT\"), polje naslovnik pa pusti prazno \"\" (ali \"NEZNANO\") in dodaj \"naslovnik\" v uncertainFields — NIKOLI si ne izmišljaj imena stranke.";
    customInstruction = customInstruction
      ? `${customInstruction}\n- ${dxfGuidance}`
      : dxfGuidance;
  }

  const allowRetry429 = formData.get("allowRetry429") === "1";
  const handwritingMode = formData.get("handwritingMode") === "1";
  const forceVision =
    formData.get("forceVision") === "1" ||
    handwritingMode ||
    validation.isImage ||
    (validation.isPdf && isSparseExtractedText(extractedText));

  const aiBuffer = validation.isPdf || validation.isImage ? buffer : undefined;

  return runExtractionAndBuildResponse({
    fileName: fileEntry.name,
    extractedText,
    extractedTextPreview,
    textExtractionWarning,
    companies,
    aiBuffer,
    requestedModel,
    customInstruction,
    allowRetry429,
    mimeType: getMimeTypeForFileName(fileEntry.name),
    forceVision,
    handwritingMode,
    pageImages: formPageImages.slice(0, 3),
  });
}
