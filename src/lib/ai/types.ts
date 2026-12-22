import type {
  CompanyOption,
  PlacanoValue,
  ValutaDokumenta,
  VrstaDokumenta,
  ZalozenaValue,
} from "@/lib/schemas/document";

export type AiProviderMode = "mock" | "ollama" | "gemini" | "openai" | "manual";

export const ALLOWED_GEMINI_MODELS = [
  "gemini-3.5-flash-lite",
  "gemini-flash-lite-latest",
  "gemini-2.5-flash",
  "gemini-3.8-flash",
  "gemini-2.5-flash-lite",
  "gemini-2.0-flash",
] as const;

export type AllowedGeminiModel = (typeof ALLOWED_GEMINI_MODELS)[number];

export const DEFAULT_GEMINI_MODEL: AllowedGeminiModel =
  "gemini-3.5-flash-lite";

export const HANDWRITING_PRECISION_MODEL: AllowedGeminiModel =
  "gemini-2.5-flash";

export function isAllowedGeminiModel(
  value: string
): value is AllowedGeminiModel {
  return (ALLOWED_GEMINI_MODELS as readonly string[]).includes(value);
}

export type QueueSpeedMode = "auto" | "fast" | "free_safe";

export const DEFAULT_QUEUE_SPEED: QueueSpeedMode = "auto";

export const QUEUE_SPEED_MIGRATION_VERSION = 2;

export const QUEUE_DELAY_BY_SPEED: Record<QueueSpeedMode, number> = {
  auto: 600,
  fast: 500,
  free_safe: 13_000,
};

export type FieldConfidence = "high" | "medium" | "low";

export interface ExtractedFieldsDraft {
  datumPrejema: string;
  datumDokumenta: string;
  mesecObracuna: string;
  vrstaDokumenta: VrstaDokumenta;
  podjetje: string;
  sifraPodjetja: string;
  stInterneFakture: string;
  stDobaviteljeveFakture: string;
  naslovnik: string;
  vrstaStoritve: string;
  neto: number | null;
  ddv: number | null;
  bruto: number | null;
  valuta: ValutaDokumenta;
  placano: PlacanoValue;
  zalozenaSredstva: ZalozenaValue;
}

export type FieldConfidenceMap = Record<keyof ExtractedFieldsDraft, FieldConfidence>;

export interface ExtractionResult {
  fields: ExtractedFieldsDraft;
  confidence: FieldConfidenceMap;
  missingFields: Array<keyof ExtractedFieldsDraft>;
  warnings: string[];
  provider: AiProviderMode;
  providerLabel: string;
  textExtracted: boolean;
  extractedTextPreview?: string;
  hasHandwriting?: boolean;
  handwritingNote?: string | null;
  uncertainFields?: Array<keyof ExtractedFieldsDraft>;
}

export interface AiRuntimeInfo {
  mode: AiProviderMode;
  label: string;
  configuredMode: AiProviderMode;
  model?: string;
  fallbackReason?: string;
}

export interface VisionPageImage {
  mimeType: string;
  buffer: Buffer;
}

export interface AiAdapterInput {
  text: string;
  fileName: string;
  companies: CompanyOption[];
  pdfBuffer?: Buffer;
  mimeType?: string;
  model?: AllowedGeminiModel;
  customInstruction?: string;
  forceVision?: boolean;
  handwritingMode?: boolean;
  pageImages?: VisionPageImage[];
}

export interface ExtractMetadataOptions {
  forceVision?: boolean;
  handwritingMode?: boolean;
  pageImages?: VisionPageImage[];
}

export interface AiDailyUsage {
  date: string;
  requests: number;
  successfulRequests: number;
  rateLimits: number;
  errors: number;
  promptTokens: number;
  outputTokens: number;
  totalTokens: number;
  byModel: Record<string, { requests: number; tokens: number }>;
}

export interface AiUsageDayPoint {
  date: string;
  label: string;
  requests: number;
  totalTokens: number;
}

export interface AiUsageSnapshot {
  todayDate: string;
  activeModel: string;
  usedToday: number;
  dailyLimit: number;
  customDailyLimit: number | null;
  remainingToday: number;
  percentUsed: number;
  percentRemaining: number;
  promptTokensToday: number;
  outputTokensToday: number;
  totalTokensToday: number;
  rateLimitsToday: number;
  byModelToday: Record<string, { requests: number; tokens: number }>;
  last7Days: AiUsageDayPoint[];
  totalRequestsAllTime: number;
  totalTokensAllTime: number;
  updatedAt: string;
}
