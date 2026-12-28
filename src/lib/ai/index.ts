import type { CompanyOption } from "@/lib/schemas/document";
import {
  AiRateLimitError,
  extractWithGeminiAdapter,
  resolveConfiguredGeminiModel,
} from "./gemini-adapter";
import { extractWithMockAdapter } from "./mock-adapter";
import { extractWithOllamaAdapter } from "./ollama-adapter";
import { extractWithOpenAiAdapter } from "./openai-adapter";
import type {
  AiProviderMode,
  AiRuntimeInfo,
  AllowedGeminiModel,
  ExtractMetadataOptions,
  ExtractionResult,
} from "./types";
import {
  hasGeminiApiKey,
  isSparseExtractedText,
  resolveHandwritingGeminiModel,
} from "./vision";

export function getAiRuntimeInfo(): AiRuntimeInfo {
  const raw = (process.env.AI_PROVIDER || "mock").trim().toLowerCase();
  const configuredMode: AiProviderMode =
    raw === "ollama" || raw === "gemini" || raw === "openai" ? raw : "mock";

  if (configuredMode === "gemini" && !process.env.GEMINI_API_KEY?.trim()) {
    return {
      mode: "mock",
      configuredMode,
      label: "Testni način",
      fallbackReason: "GEMINI_API_KEY ni nastavljen; aktiven je testni način.",
    };
  }

  if (configuredMode === "openai" && !process.env.OPENAI_API_KEY?.trim()) {
    return {
      mode: "mock",
      configuredMode,
      label: "Testni način",
      fallbackReason: "OPENAI_API_KEY ni nastavljen; aktiven je testni način.",
    };
  }

  switch (configuredMode) {
    case "ollama":
      return {
        mode: "ollama",
        configuredMode,
        model: process.env.OLLAMA_MODEL || "llama3.1:8b",
        label: "Lokalni način",
      };
    case "gemini": {
      const model = resolveConfiguredGeminiModel();
      return {
        mode: "gemini",
        configuredMode,
        model,
        label: `Gemini (${model.replace(/^gemini-/, "")})`,
      };
    }
    case "openai":
      return {
        mode: "openai",
        configuredMode,
        model: process.env.OPENAI_MODEL || "gpt-4o-mini",
        label: "API (OpenAI)",
      };
    default:
      return {
        mode: "mock",
        configuredMode: "mock",
        label: "Testni način",
      };
  }
}

export async function extractDocumentMetadata(
  text: string,
  fileName: string,
  companies: CompanyOption[],
  pdfBuffer?: Buffer,
  requestedModel?: AllowedGeminiModel,
  customInstruction?: string,
  propagateRateLimit = false,
  mimeType?: string,
  propagateApiErrors = false,
  options?: ExtractMetadataOptions
): Promise<ExtractionResult> {
  const runtime = getAiRuntimeInfo();
  const isImageInput = Boolean(mimeType?.startsWith("image/"));
  const handwritingMode = Boolean(options?.handwritingMode);
  const forceVision = Boolean(options?.forceVision) || handwritingMode;
  const pageImages = options?.pageImages;
  const sparseText = isSparseExtractedText(text);
  const hasVisualPayload = Boolean(
    (pdfBuffer && pdfBuffer.byteLength > 0) ||
      (pageImages && pageImages.length > 0)
  );
  const needsVision =
    isImageInput ||
    forceVision ||
    (hasVisualPayload && sparseText);
  const geminiKeyPresent = hasGeminiApiKey();
  const shouldUseGemini =
    runtime.mode === "gemini" || (geminiKeyPresent && needsVision);

  if (needsVision && !geminiKeyPresent) {
    // Brez ključa ne smemo vreči 500: čakalna vrsta mora nadaljevati, uporabnik pa
    // dobi jasen razlog in ročni vnos. Lažnega opozorila o nečitljivem PDF-ju ni.
    const fallback = extractWithMockAdapter({ text, fileName, companies });
    fallback.warnings = fallback.warnings.filter(
      (warning) => !warning.includes("izbrisljivega besedila")
    );
    fallback.warnings.unshift(
      "GEMINI_API_KEY ni nastavljen na strežniku. Skeniranih PDF-jev, slik in rokopisa ni mogoče vizualno prebrati. Vnesite podatke ročno."
    );
    fallback.provider = "manual";
    fallback.providerLabel = "Ročni vnos (manjka GEMINI_API_KEY)";
    return fallback;
  }

  if (!shouldUseGemini && runtime.mode !== "gemini" && !isImageInput && text.trim().length < 15) {
    return extractWithMockAdapter({ text, fileName, companies });
  }

  if (runtime.mode === "ollama" && !shouldUseGemini) {
    try {
      return await extractWithOllamaAdapter({
        text,
        fileName,
        companies,
        customInstruction,
      });
    } catch (err) {
      const reason =
        err instanceof Error && err.message ? ` (${err.message})` : "";
      const fallback = extractWithMockAdapter({ text, fileName, companies });
      fallback.warnings.unshift(
        `Lokalni strežnik Ollama ni uspel${reason}; uporabljen je bil testni način.`
      );
      return fallback;
    }
  }

  if (shouldUseGemini) {
    if (!geminiKeyPresent) {
      throw new Error("GEMINI_API_KEY ni nastavljen na strežniku");
    }
    const geminiModel = handwritingMode
      ? resolveHandwritingGeminiModel()
      : requestedModel;
    try {
      return await extractWithGeminiAdapter({
        text,
        fileName,
        companies,
        pdfBuffer,
        mimeType,
        model: geminiModel,
        customInstruction,
        forceVision: forceVision || needsVision,
        handwritingMode,
        pageImages,
      });
    } catch (err) {
      if (
        (propagateRateLimit || propagateApiErrors) &&
        err instanceof AiRateLimitError
      ) {
        throw err;
      }
      if (propagateApiErrors || needsVision) {
        throw err;
      }
      const reason =
        err instanceof Error && err.message
          ? err.message
          : "neznana napaka";
      const fallback = extractWithMockAdapter({ text, fileName, companies });
      fallback.warnings.unshift(
        `Gemini API ni uspel (${reason}); uporabljen je bil testni način.`
      );
      return fallback;
    }
  }

  if (runtime.mode === "openai") {
    try {
      return await extractWithOpenAiAdapter({
        text,
        fileName,
        companies,
        customInstruction,
      });
    } catch (err) {
      const reason =
        err instanceof Error && err.message ? ` (${err.message})` : "";
      const fallback = extractWithMockAdapter({ text, fileName, companies });
      fallback.warnings.unshift(
        `Strežniški klic OpenAI API ni uspel${reason}; uporabljen je bil testni način.`
      );
      return fallback;
    }
  }

  return extractWithMockAdapter({ text, fileName, companies });
}
