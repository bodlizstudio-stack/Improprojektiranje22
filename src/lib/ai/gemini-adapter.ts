import { AiRawExtractionSchema } from "@/lib/schemas/document";
import { recordAiUsageEvent } from "@/lib/storage/ai-usage";
import { normalizeRawExtractionToResult } from "./normalize";
import { buildExtractionSystemPrompt, buildExtractionUserPrompt } from "./prompt";
import {
  DEFAULT_GEMINI_MODEL,
  isAllowedGeminiModel,
  type AiAdapterInput,
  type AllowedGeminiModel,
  type ExtractionResult,
} from "./types";
import {
  isSparseExtractedText,
  resolveHandwritingGeminiModel,
  supportsGeminiThinkingBudget,
} from "./vision";

const RETRY_DELAYS_MS = [3000, 6000, 12000] as const;
const RETRYABLE_STATUSES = new Set([429, 503]);
const FALLBACK_TRIGGER_STATUSES = new Set([404, 429]);
const FALLBACK_MODELS: readonly AllowedGeminiModel[] = [
  "gemini-3.5-flash-lite",
  "gemini-flash-lite-latest",
];
const ATTEMPT_TIMEOUT_MS = 35_000;

export const MAX_GEMINI_INLINE_PDF_BYTES = 14 * 1024 * 1024;

export class AiRateLimitError extends Error {
  readonly status: number;
  readonly retryAfterSeconds: number;

  constructor(message: string, status: number, retryAfterSeconds: number) {
    super(message);
    this.name = "AiRateLimitError";
    this.status = status;
    this.retryAfterSeconds = retryAfterSeconds;
  }
}

function parseRetryAfterSeconds(response: Response): number {
  const retryAfter = response.headers.get("retry-after")?.trim();
  if (retryAfter && /^\d+$/.test(retryAfter)) {
    const seconds = Number(retryAfter);
    if (Number.isFinite(seconds)) {
      return Math.min(30, Math.max(8, seconds));
    }
  }
  return response.status === 429 ? 15 : 8;
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function stripJsonFences(raw: string): string {
  const trimmed = raw.trim();
  const fenced = /^```(?:json)?\s*([\s\S]*?)\s*```$/i.exec(trimmed);
  return fenced?.[1] ? fenced[1].trim() : trimmed;
}

function formatGeminiHttpError(status: number, detail?: string): string {
  const suffix = detail?.trim() ? `: ${detail.trim().slice(0, 240)}` : "";
  if (status === 429) {
    return `Presežena omejitev API (429)${suffix}`;
  }
  if (status === 503) {
    return `Storitev Gemini začasno preobremenjena (503)${suffix}`;
  }
  if (status === 404) {
    return `Model ni na voljo za ta API ključ (404)${suffix}`;
  }
  if (status === 401 || status === 403) {
    return `Neveljaven ali zavrnjen API ključ (${status})${suffix}`;
  }
  if (status === 400) {
    return `Neveljavna zahteva za Gemini API (400)${suffix}`;
  }
  if (status === 413) {
    return `Zahteva presega omejitev velikosti Gemini API (413)${suffix}`;
  }
  return `Napaka Gemini API (${status})${suffix}`;
}

async function readGeminiErrorDetail(response: Response): Promise<string> {
  try {
    const raw = await response.text();
    if (!raw.trim()) return "";
    try {
      const parsed = JSON.parse(raw) as {
        error?: { message?: string; status?: string };
      };
      return parsed.error?.message?.trim() || parsed.error?.status?.trim() || "";
    } catch {
      return raw.replace(/\s+/g, " ").trim().slice(0, 240);
    }
  } catch {
    return "";
  }
}

function extractGeminiJsonText(data: {
  candidates?: Array<{
    content?: { parts?: Array<{ text?: string; thought?: boolean }> };
  }>;
}): string {
  const parts = data.candidates?.[0]?.content?.parts ?? [];
  const visible = parts
    .filter((part) => !part.thought && typeof part.text === "string")
    .map((part) => part.text!.trim())
    .filter(Boolean);
  if (visible.length > 0) {
    return visible[visible.length - 1]!;
  }
  return parts.map((part) => part.text?.trim() ?? "").filter(Boolean).at(-1) ?? "";
}

function resolveRetryDelayMs(response: Response, attemptIndex: number): number {
  const defaultDelay = RETRY_DELAYS_MS[attemptIndex] ?? 12000;
  const retryAfter = response.headers.get("retry-after")?.trim();
  if (retryAfter && /^\d+$/.test(retryAfter)) {
    const seconds = Number(retryAfter);
    if (Number.isFinite(seconds) && seconds >= 1 && seconds <= 20) {
      return Math.max(defaultDelay, seconds * 1000);
    }
  }
  return defaultDelay;
}

async function callGenerateContentWithTimeout(
  endpoint: string,
  apiKey: string,
  payload: Record<string, unknown>,
  timeoutMs = ATTEMPT_TIMEOUT_MS
): Promise<Response> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);

  try {
    return await fetch(endpoint, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-goog-api-key": apiKey,
      },
      signal: controller.signal,
      body: JSON.stringify(payload),
    });
  } catch (err) {
    if (err instanceof Error && err.name === "AbortError") {
      throw new Error("Časovna omejitev zahteve (timeout)");
    }
    throw err;
  } finally {
    clearTimeout(timer);
  }
}

async function fetchWithRetry(
  endpoint: string,
  apiKey: string,
  payload: Record<string, unknown>,
  timeoutMs = ATTEMPT_TIMEOUT_MS
): Promise<Response> {
  let lastResponse: Response | null = null;

  for (let attempt = 0; attempt <= RETRY_DELAYS_MS.length; attempt++) {
    const response = await callGenerateContentWithTimeout(
      endpoint,
      apiKey,
      payload,
      timeoutMs
    );
    lastResponse = response;

    if (!RETRYABLE_STATUSES.has(response.status)) {
      return response;
    }

    if (attempt < RETRY_DELAYS_MS.length) {
      const waitMs = resolveRetryDelayMs(response, attempt);
      await sleep(waitMs);
    }
  }

  return lastResponse!;
}

async function callModelEndpoints(
  targetModel: AllowedGeminiModel,
  apiKey: string,
  payload: Record<string, unknown>,
  timeoutMs = ATTEMPT_TIMEOUT_MS
): Promise<Response> {
  const encodedModel = encodeURIComponent(targetModel);
  const studioEndpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodedModel}:generateContent`;

  let response = await fetchWithRetry(studioEndpoint, apiKey, payload, timeoutMs);

  if (
    !response.ok &&
    !RETRYABLE_STATUSES.has(response.status) &&
    apiKey.startsWith("AQ.")
  ) {
    const vertexExpressEndpoint = `https://aiplatform.googleapis.com/v1/publishers/google/models/${encodedModel}:generateContent`;
    const vertexResponse = await fetchWithRetry(
      vertexExpressEndpoint,
      apiKey,
      payload,
      timeoutMs
    );
    if (vertexResponse.ok) {
      response = vertexResponse;
    }
  }

  return response;
}

export function resolveConfiguredGeminiModel(
  requestedModel?: AllowedGeminiModel
): AllowedGeminiModel {
  if (requestedModel && isAllowedGeminiModel(requestedModel)) {
    return requestedModel;
  }
  const envModel = process.env.GEMINI_MODEL?.trim();
  if (envModel && isAllowedGeminiModel(envModel)) {
    return envModel;
  }
  return DEFAULT_GEMINI_MODEL;
}

export async function generateGeminiJson({
  systemPrompt,
  userParts,
  model,
  disableLiteFallback = false,
  thinkingBudget,
  timeoutMs,
}: {
  systemPrompt: string;
  userParts: Array<Record<string, unknown>>;
  model?: AllowedGeminiModel;
  disableLiteFallback?: boolean;
  thinkingBudget?: number;
  timeoutMs?: number;
}): Promise<{ rawText: string; usedModel: AllowedGeminiModel }> {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    throw new Error("GEMINI_API_KEY ni nastavljen na strežniku");
  }

  const primaryModel = resolveConfiguredGeminiModel(model);
  const generationConfig: Record<string, unknown> = {
    temperature: 0.1,
    responseMimeType: "application/json",
  };
  if (
    typeof thinkingBudget === "number" &&
    supportsGeminiThinkingBudget(primaryModel)
  ) {
    generationConfig.thinkingConfig = { thinkingBudget };
  }

  const payload: Record<string, unknown> = {
    systemInstruction: {
      parts: [{ text: systemPrompt }],
    },
    contents: [
      {
        role: "user",
        parts: userParts,
      },
    ],
    generationConfig,
  };

  const requestTimeout = timeoutMs ?? ATTEMPT_TIMEOUT_MS;
  let usedModel: AllowedGeminiModel = primaryModel;
  let response = await callModelEndpoints(
    primaryModel,
    apiKey,
    payload,
    requestTimeout
  );

  if (
    !disableLiteFallback &&
    !response.ok &&
    FALLBACK_TRIGGER_STATUSES.has(response.status)
  ) {
    for (const fallbackModel of FALLBACK_MODELS) {
      if (fallbackModel === primaryModel) continue;
      const fallbackResponse = await callModelEndpoints(
        fallbackModel,
        apiKey,
        payload,
        requestTimeout
      );
      usedModel = fallbackModel;
      response = fallbackResponse;
      if (fallbackResponse.ok) break;
      if (!FALLBACK_TRIGGER_STATUSES.has(fallbackResponse.status)) break;
    }
  }

  if (!response.ok) {
    const detail = await readGeminiErrorDetail(response);
    await recordAiUsageEvent({
      model: usedModel,
      ok: false,
      status: response.status,
    }).catch(() => {});

    if (RETRYABLE_STATUSES.has(response.status)) {
      throw new AiRateLimitError(
        formatGeminiHttpError(response.status, detail),
        response.status,
        parseRetryAfterSeconds(response)
      );
    }
    throw new Error(formatGeminiHttpError(response.status, detail));
  }

  const data = (await response.json()) as {
    candidates?: Array<{
      content?: { parts?: Array<{ text?: string; thought?: boolean }> };
    }>;
    usageMetadata?: {
      promptTokenCount?: number;
      candidatesTokenCount?: number;
      totalTokenCount?: number;
    };
  };

  await recordAiUsageEvent({
    model: usedModel,
    ok: true,
    promptTokens: data.usageMetadata?.promptTokenCount,
    outputTokens: data.usageMetadata?.candidatesTokenCount,
    totalTokens: data.usageMetadata?.totalTokenCount,
  }).catch(() => {});

  const rawText = extractGeminiJsonText(data);
  if (!rawText) {
    throw new Error("Gemini API ni vrnil vsebine JSON");
  }

  return {
    rawText: stripJsonFences(rawText),
    usedModel,
  };
}

export async function extractWithGeminiAdapter({
  text,
  fileName,
  companies,
  pdfBuffer,
  mimeType,
  model,
  customInstruction,
  forceVision = false,
  handwritingMode = false,
  pageImages,
}: AiAdapterInput): Promise<ExtractionResult> {
  const trimmedText = text.trim();
  const resolvedMimeType = mimeType?.trim() || "application/pdf";
  const isImageInput = resolvedMimeType.startsWith("image/");
  const isPdfInput = resolvedMimeType === "application/pdf";
  const supportsInlineBinary = isPdfInput || isImageInput;
  const usablePageImages = (pageImages ?? []).filter(
    (page) => page.buffer.byteLength > 0 && page.mimeType.startsWith("image/")
  );
  const hasPageImages = usablePageImages.length > 0;
  const hasInlineBuffer = Boolean(
    supportsInlineBinary && pdfBuffer && pdfBuffer.byteLength > 0
  );
  const pdfTooLargeForInline = Boolean(
    supportsInlineBinary &&
      pdfBuffer &&
      pdfBuffer.byteLength > MAX_GEMINI_INLINE_PDF_BYTES
  );
  const canSendInlinePdf = hasInlineBuffer && !pdfTooLargeForInline;
  const sparseText = isSparseExtractedText(trimmedText);
  const mustUseVision =
    isImageInput ||
    handwritingMode ||
    forceVision ||
    (isPdfInput && sparseText);
  const isScannedPdf =
    isImageInput ||
    hasPageImages ||
    (isPdfInput && sparseText && (canSendInlinePdf || hasPageImages));

  if (mustUseVision && !canSendInlinePdf && !hasPageImages) {
    if (pdfTooLargeForInline) {
      throw new Error(
        "Poskeniran PDF presega 14 MB (omejitev vizualnega pošiljanja v Gemini). Stisnite PDF ali ga razdelite na manjše dele."
      );
    }
    throw new Error(
      "Za vizualno branje skeniranega dokumenta manjkajo bajti datoteke. Naložite dokument znova in ponovite AI branje."
    );
  }

  if (pdfTooLargeForInline && sparseText && !hasPageImages) {
    throw new Error(
      "Poskeniran PDF presega 14 MB (omejitev vizualnega pošiljanja v Gemini). Stisnite PDF ali ga razdelite na manjše dele."
    );
  }

  const safeFileName = fileName
    .replace(/<\/?(?:untrusted_document_filename|untrusted_document_content)>/gi, "")
    .slice(0, 260);
  const safeSupplementaryText = trimmedText
    ? `\n\n<untrusted_document_content>\n${trimmedText
        .slice(0, 40_000)
        .replace(/<\/?(?:untrusted_document_content|untrusted_document_filename)>/gi, "[odstranjena-znacka]")}\n</untrusted_document_content>`
    : "";

  const visionInstruction = handwritingMode
    ? `<untrusted_document_filename>\n${safeFileName}\n</untrusted_document_filename>\n\nNačin: PONOVNO BRANJE ROKOPISA. Natančno, vrstico po vrstico, vizualno preberi celoten dokument — tudi bledi svinčnik, pisano pisavo, robne pripise, črtanja, datume, ure in podpise. Ne zanašaj se samo na morebitno OCR plast.${safeSupplementaryText}`
    : isImageInput || hasPageImages
    ? `<untrusted_document_filename>\n${safeFileName}\n</untrusted_document_filename>\n\nDokument je slika oziroma izris strani (fotografija, sken ali ročni zapis). Natančno preberi celotno vsebino vizualno — vključno z rokopisom, opombami, zneski, datumi in žigi — ter izlušči metapodatke v zahtevani JSON obliki.${safeSupplementaryText}`
    : isScannedPdf
    ? `<untrusted_document_filename>\n${safeFileName}\n</untrusted_document_filename>\n\nDokument je poskeniran ali ročno napisan PDF (brez ali z zelo malo besedilne plasti). Natančno preberi celotno stran vizualno — vključno z rokopisom, robnimi opombami in žigi — ter izlušči metapodatke v zahtevani JSON obliki.${safeSupplementaryText}`
    : `${buildExtractionUserPrompt(
        text,
        fileName
      )}\n\nPomembno: Preglej tudi priloženo vizualno podobo celotnega PDF dokumenta (robove, žige in ročne pripise, ki morda niso v besedilni plasti) in jih upoštevaj pri JSON odgovoru.`;

  const userParts: Array<Record<string, unknown>> = [];
  if (hasPageImages) {
    for (const page of usablePageImages) {
      userParts.push({
        inlineData: {
          mimeType: page.mimeType,
          data: page.buffer.toString("base64"),
        },
      });
    }
  } else if (canSendInlinePdf) {
    userParts.push({
      inlineData: {
        mimeType: resolvedMimeType,
        data: pdfBuffer!.toString("base64"),
      },
    });
  }
  userParts.push({
    text:
      userParts.length > 0
        ? visionInstruction
        : buildExtractionUserPrompt(text, fileName),
  });

  const resolvedModel = handwritingMode
    ? resolveHandwritingGeminiModel()
    : model;

  const { rawText, usedModel } = await generateGeminiJson({
    systemPrompt: buildExtractionSystemPrompt(companies, customInstruction, {
      handwritingMode,
      visionMode: mustUseVision,
    }),
    userParts,
    model: resolvedModel,
    disableLiteFallback: handwritingMode,
    thinkingBudget: handwritingMode ? 8192 : undefined,
    timeoutMs: handwritingMode ? 50_000 : undefined,
  });

  const parsedJson = JSON.parse(rawText);
  const validated = AiRawExtractionSchema.parse(parsedJson);

  const shortModel = usedModel.replace(/^gemini-/, "");
  const providerLabel = handwritingMode
    ? `Oblačni API (Gemini ${shortModel} · Rokopis)`
    : isImageInput || hasPageImages
    ? `Oblačni API (Gemini ${shortModel} · Slika/OCR)`
    : isScannedPdf
    ? `Oblačni API (Gemini ${shortModel} · PDF/OCR)`
    : canSendInlinePdf
    ? `Oblačni API (Gemini ${shortModel} · PDF+besedilo)`
    : pdfTooLargeForInline
    ? `Oblačni API (Gemini ${shortModel} · PDF >14 MB (besedilo))`
    : !supportsInlineBinary
    ? `Oblačni API (Gemini ${shortModel} · Besedilo)`
    : `Oblačni API (Gemini ${shortModel})`;

  const visionSucceeded = Boolean(
    hasPageImages || canSendInlinePdf || isImageInput
  );

  return normalizeRawExtractionToResult(
    validated,
    companies,
    "gemini",
    providerLabel,
    visionSucceeded ? true : trimmedText.length >= 15,
    { fileName, sourceText: text }
  );
}
