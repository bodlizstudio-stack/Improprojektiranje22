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

function formatGeminiHttpError(status: number): string {
  if (status === 429) {
    return "Presežena omejitev API (429)";
  }
  if (status === 503) {
    return "Storitev Gemini začasno preobremenjena (503)";
  }
  if (status === 404) {
    return "Model ni na voljo za ta API ključ (404)";
  }
  if (status === 401 || status === 403) {
    return `Neveljaven ali zavrnjen API ključ (${status})`;
  }
  if (status === 400) {
    return "Neveljavna zahteva za Gemini API (400)";
  }
  return `Napaka Gemini API (${status})`;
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
  payload: Record<string, unknown>
): Promise<Response> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), ATTEMPT_TIMEOUT_MS);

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
  payload: Record<string, unknown>
): Promise<Response> {
  let lastResponse: Response | null = null;

  for (let attempt = 0; attempt <= RETRY_DELAYS_MS.length; attempt++) {
    const response = await callGenerateContentWithTimeout(
      endpoint,
      apiKey,
      payload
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
  payload: Record<string, unknown>
): Promise<Response> {
  const encodedModel = encodeURIComponent(targetModel);
  const studioEndpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodedModel}:generateContent`;

  let response = await fetchWithRetry(studioEndpoint, apiKey, payload);

  if (
    !response.ok &&
    !RETRYABLE_STATUSES.has(response.status) &&
    apiKey.startsWith("AQ.")
  ) {
    const vertexExpressEndpoint = `https://aiplatform.googleapis.com/v1/publishers/google/models/${encodedModel}:generateContent`;
    const vertexResponse = await fetchWithRetry(
      vertexExpressEndpoint,
      apiKey,
      payload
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
}: {
  systemPrompt: string;
  userParts: Array<Record<string, unknown>>;
  model?: AllowedGeminiModel;
}): Promise<{ rawText: string; usedModel: AllowedGeminiModel }> {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) {
    throw new Error("GEMINI_API_KEY ni nastavljen na strežniku");
  }

  const primaryModel = resolveConfiguredGeminiModel(model);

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
    generationConfig: {
      temperature: 0.1,
      responseMimeType: "application/json",
    },
  };

  let usedModel: AllowedGeminiModel = primaryModel;
  let response = await callModelEndpoints(primaryModel, apiKey, payload);

  if (!response.ok && FALLBACK_TRIGGER_STATUSES.has(response.status)) {
    for (const fallbackModel of FALLBACK_MODELS) {
      if (fallbackModel === primaryModel) continue;
      const fallbackResponse = await callModelEndpoints(
        fallbackModel,
        apiKey,
        payload
      );
      usedModel = fallbackModel;
      response = fallbackResponse;
      if (fallbackResponse.ok) break;
      if (!FALLBACK_TRIGGER_STATUSES.has(fallbackResponse.status)) break;
    }
  }

  if (!response.ok) {
    await recordAiUsageEvent({
      model: usedModel,
      ok: false,
      status: response.status,
    }).catch(() => {});

    if (RETRYABLE_STATUSES.has(response.status)) {
      throw new AiRateLimitError(
        formatGeminiHttpError(response.status),
        response.status,
        parseRetryAfterSeconds(response)
      );
    }
    throw new Error(formatGeminiHttpError(response.status));
  }

  const data = (await response.json()) as {
    candidates?: Array<{
      content?: { parts?: Array<{ text?: string }> };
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

  const rawText = data.candidates?.[0]?.content?.parts?.[0]?.text;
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
}: AiAdapterInput): Promise<ExtractionResult> {
  const trimmedText = text.trim();
  const resolvedMimeType = mimeType?.trim() || "application/pdf";
  const isImageInput = resolvedMimeType.startsWith("image/");
  const isPdfInput = resolvedMimeType === "application/pdf";
  const supportsInlineBinary = isPdfInput || isImageInput;
  const hasInlineBuffer = Boolean(
    supportsInlineBinary && pdfBuffer && pdfBuffer.byteLength > 0
  );
  const pdfTooLargeForInline = Boolean(
    supportsInlineBinary &&
      pdfBuffer &&
      pdfBuffer.byteLength > MAX_GEMINI_INLINE_PDF_BYTES
  );
  const canSendInlinePdf = hasInlineBuffer && !pdfTooLargeForInline;
  const isScannedPdf =
    isImageInput || (isPdfInput && trimmedText.length < 50 && canSendInlinePdf);

  if (pdfTooLargeForInline && trimmedText.length < 15) {
    const emptyResult = normalizeRawExtractionToResult(
      {},
      companies,
      "gemini",
      "Gemini (PDF >14 MB brez besedila)",
      false
    );
    emptyResult.warnings.unshift(
      "Poskeniran PDF presega 14 MB (omejitev vizualnega pošiljanja v Gemini); vnesite podatke ročno ali stisnite PDF."
    );
    return emptyResult;
  }

  const userParts: Array<Record<string, unknown>> = canSendInlinePdf
    ? [
        {
          inlineData: {
            mimeType: resolvedMimeType,
            data: pdfBuffer!.toString("base64"),
          },
        },
        {
          text: isImageInput
            ? `Ime datoteke: ${fileName}\n\nDokument je slika (fotografija ali sken dokumenta / ročnega zapiska). Natančno preberi celotno sliko vizualno — vključno z rokopisom, opombami, zneski, datumi in žigi — ter izlušči metapodatke v zahtevani JSON obliki.`
            : isScannedPdf
            ? `Ime datoteke: ${fileName}\n\nDokument je poskeniran ali ročno napisan PDF (brez ali z zelo malo besedilne plasti). Natančno preberi celotno stran vizualno — vključno z rokopisom, robnimi opombami in žigi — ter izlušči metapodatke v zahtevani JSON obliki.`
            : `${buildExtractionUserPrompt(
                text,
                fileName
              )}\n\nPomembno: Preglej tudi priloženo vizualno podobo celotnega PDF dokumenta (robove, žige in ročne pripise, ki morda niso v besedilni plasti) in jih upoštevaj pri JSON odgovoru.`,
        },
      ]
    : [{ text: buildExtractionUserPrompt(text, fileName) }];

  const { rawText, usedModel } = await generateGeminiJson({
    systemPrompt: buildExtractionSystemPrompt(companies, customInstruction),
    userParts,
    model,
  });

  const parsedJson = JSON.parse(rawText);
  const validated = AiRawExtractionSchema.parse(parsedJson);

  const shortModel = usedModel.replace(/^gemini-/, "");
  const providerLabel = isImageInput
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

  return normalizeRawExtractionToResult(
    validated,
    companies,
    "gemini",
    providerLabel,
    isScannedPdf ? true : trimmedText.length >= 15,
    { fileName, sourceText: text }
  );
}
