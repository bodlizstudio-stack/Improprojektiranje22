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
  migrateCompaniesRegistry,
  type CompanyOption,
} from "@/lib/schemas/document";
import {
  getMimeTypeForFileName,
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

const CompaniesArraySchema = z.array(CompanyOptionSchema);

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
    `extract:${clientIp}`,
    240,
    60 * 1000
  );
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
      { error: "Manjka PDF datoteka za analizo." },
      { status: 400 }
    );
  }

  let requestedModel: AllowedGeminiModel | undefined;
  const modelRaw = formData.get("model");
  if (typeof modelRaw === "string" && modelRaw.trim().length > 0) {
    const candidate = modelRaw.trim();
    if (!isAllowedGeminiModel(candidate)) {
      return NextResponse.json(
        { error: "Izbrani AI model ni dovoljen." },
        { status: 400 }
      );
    }
    requestedModel = candidate;
  }

  let companies: CompanyOption[] = DEFAULT_COMPANIES;
  const companiesRaw = formData.get("companies");
  if (typeof companiesRaw === "string" && companiesRaw.trim().length > 0) {
    try {
      const parsedCompanies = CompaniesArraySchema.safeParse(
        JSON.parse(companiesRaw)
      );
      if (parsedCompanies.success && parsedCompanies.data.length > 0) {
        companies = migrateCompaniesRegistry(parsedCompanies.data).companies;
      }
    } catch {
      // Uporabi privzeti seznam podjetij
    }
  }

  const defaultCompany =
    companies.find((c) => c.code === MAIN_COMPANY_CODE) ?? companies[0];

  const maxMb = getMaxUploadMb();
  const maxBytes = maxMb * 1024 * 1024;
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

  let extractedText = "";
  let extractedTextPreview = "";
  let textExtractionWarning: string | undefined;

  if (validation.isPdf) {
    try {
      const result = await extractText(new Uint8Array(buffer), {
        mergePages: true,
      });
      extractedText = typeof result.text === "string" ? result.text : "";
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
        warnings: [
          textExtractionWarning ||
            "Iz datoteke ni bilo mogoče izvleči besedila za AI analizo.",
        ],
        provider: "manual",
        providerLabel: `Ročni vnos (${validation.extension.slice(1).toUpperCase() || "besedilo"})`,
        textExtracted: false,
        hasHandwriting: false,
        handwritingNote: null,
        uncertainFields: [],
      });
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

  const pageImages: Array<{ mimeType: string; buffer: Buffer }> = [];
  for (const [key, value] of formData.entries()) {
    if (!/^pageImage\d+$/.test(key) || !(value instanceof File)) continue;
    if (value.size <= 0 || value.size > maxBytes) continue;
    const pageBuffer = Buffer.from(await value.arrayBuffer());
    const pageMime =
      value.type && value.type.startsWith("image/")
        ? value.type
        : "image/jpeg";
    pageImages.push({ mimeType: pageMime, buffer: pageBuffer });
    if (pageImages.length >= 3) break;
  }

  try {
    const aiBuffer =
      validation.isPdf || validation.isImage ? buffer : undefined;
    const extraction = await extractDocumentMetadata(
      extractedText,
      fileEntry.name,
      companies,
      aiBuffer,
      requestedModel,
      customInstruction,
      allowRetry429,
      getMimeTypeForFileName(fileEntry.name),
      true,
      {
        forceVision,
        handwritingMode,
        pageImages: pageImages.length > 0 ? pageImages : undefined,
      }
    );

    const emailType = classifyEmailDocumentType(
      extraction.fields.vrstaDokumenta,
      fileEntry.name,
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

    return NextResponse.json({
      ...extraction,
      warnings,
      ...(extractedTextPreview ? { extractedTextPreview } : {}),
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
