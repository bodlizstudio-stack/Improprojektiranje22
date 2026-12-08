import { AiRawExtractionSchema } from "@/lib/schemas/document";
import { normalizeRawExtractionToResult } from "./normalize";
import { buildExtractionSystemPrompt, buildExtractionUserPrompt } from "./prompt";
import type { AiAdapterInput, ExtractionResult } from "./types";

export async function extractWithOpenAiAdapter({
  text,
  fileName,
  companies,
  customInstruction,
}: AiAdapterInput): Promise<ExtractionResult> {
  const apiKey = process.env.OPENAI_API_KEY?.trim();
  if (!apiKey) {
    throw new Error("OPENAI_API_KEY ni nastavljen na strežniku.");
  }
  const model = process.env.OPENAI_MODEL || "gpt-4o-mini";

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 35_000);

  try {
    const response = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${apiKey}`,
      },
      signal: controller.signal,
      body: JSON.stringify({
        model,
        temperature: 0.1,
        response_format: { type: "json_object" },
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
      throw new Error(`OpenAI API je vrnil napako (${response.status}).`);
    }

    const data = (await response.json()) as {
      choices?: Array<{ message?: { content?: string } }>;
    };

    const rawText = data.choices?.[0]?.message?.content;
    if (!rawText) {
      throw new Error("OpenAI API ni vrnil besedila.");
    }

    const parsedJson = JSON.parse(rawText);
    const validated = AiRawExtractionSchema.parse(parsedJson);

    return normalizeRawExtractionToResult(
      validated,
      companies,
      "openai",
      `Oblačni API (OpenAI)`,
      text.trim().length >= 15,
      { fileName, sourceText: text }
    );
  } finally {
    clearTimeout(timer);
  }
}
