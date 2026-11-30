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
  ExtractionResult,
} from "./types";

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
  propagateApiErrors = false
): Promise<ExtractionResult> {
  const runtime = getAiRuntimeInfo();
  const isImageInput = Boolean(mimeType?.startsWith("image/"));

  if (runtime.mode !== "gemini" && !isImageInput && text.trim().length < 15) {
    return extractWithMockAdapter({ text, fileName, companies });
  }

  if (runtime.mode === "ollama") {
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

  if (runtime.mode === "gemini") {
    try {
      return await extractWithGeminiAdapter({
        text,
        fileName,
        companies,
        pdfBuffer,
        mimeType,
        model: requestedModel,
        customInstruction,
      });
    } catch (err) {
      if (
        (propagateRateLimit || propagateApiErrors) &&
        err instanceof AiRateLimitError
      ) {
        throw err;
      }
      if (propagateApiErrors) {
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
