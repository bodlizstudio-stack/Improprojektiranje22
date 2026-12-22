import {
  HANDWRITING_PRECISION_MODEL,
  isAllowedGeminiModel,
  type AllowedGeminiModel,
} from "./types";

/** Pod to mejo unpdf besedila štejemo PDF kot skeniranega (tudi z delnim OCR). */
export const SCANNED_TEXT_CHAR_THRESHOLD = 50;

export function isSparseExtractedText(text: string | null | undefined): boolean {
  return (text ?? "").trim().length < SCANNED_TEXT_CHAR_THRESHOLD;
}

export function isLiteGeminiModel(model: string | null | undefined): boolean {
  return Boolean(model && /lite/i.test(model));
}

export function hasGeminiApiKey(
  env: Record<string, string | undefined> = process.env
): boolean {
  return Boolean(env.GEMINI_API_KEY?.trim());
}

export function resolveHandwritingGeminiModel(
  env: Record<string, string | undefined> = process.env
): AllowedGeminiModel {
  const requested = env.GEMINI_HANDWRITING_MODEL?.trim();
  if (
    requested &&
    isAllowedGeminiModel(requested) &&
    !isLiteGeminiModel(requested)
  ) {
    return requested;
  }
  return HANDWRITING_PRECISION_MODEL;
}

export function supportsGeminiThinkingBudget(model: string): boolean {
  return /^gemini-2\.5-flash(?:-lite)?$/i.test(model);
}
