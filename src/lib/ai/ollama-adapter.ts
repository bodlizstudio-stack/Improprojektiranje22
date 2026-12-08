import { AiRawExtractionSchema } from "@/lib/schemas/document";
import { normalizeRawExtractionToResult } from "./normalize";
import { buildExtractionSystemPrompt, buildExtractionUserPrompt } from "./prompt";
import type { AiAdapterInput, ExtractionResult } from "./types";

export async function extractWithOllamaAdapter({
  text,
  fileName,
  companies,
  customInstruction,
}: AiAdapterInput): Promise<ExtractionResult> {
  const baseUrl = (process.env.OLLAMA_BASE_URL || "http://localhost:11434").replace(
    /\/+$/,
    ""
  );
  const model = process.env.OLLAMA_MODEL || "llama3.1:8b";

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 45_000);

  try {
    const response = await fetch(`${baseUrl}/api/chat`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      signal: controller.signal,
      body: JSON.stringify({
        model,
        stream: false,
        format: "json",
        options: { temperature: 0.1 },
        messages: [
          {
            role: "system",
            content: buildExtractionSystemPrompt(companies, customInstruction),
          },
          { role: "user", content: buildExtractionUserPrompt(text, fileName) },
        ],
      }),
    });

    if (!response.ok) {
      throw new Error(`Strežnik Ollama je vrnil kodo ${response.status}.`);
    }

    const data = (await response.json()) as {
      message?: { content?: string };
    };
    const content = data.message?.content;
    if (!content) {
      throw new Error("Ollama ni vrnil vsebine JSON.");
    }

    const parsedJson = JSON.parse(content);
    const validated = AiRawExtractionSchema.parse(parsedJson);

    return normalizeRawExtractionToResult(
      validated,
      companies,
      "ollama",
      `Lokalni AI (${model})`,
      text.trim().length >= 15,
      { fileName, sourceText: text }
    );
  } finally {
    clearTimeout(timer);
  }
}
