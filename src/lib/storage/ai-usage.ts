import crypto from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";
import {
  DEFAULT_GEMINI_MODEL,
  type AiDailyUsage,
  type AiUsageDayPoint,
  type AiUsageSnapshot,
} from "@/lib/ai/types";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";

export type { AiDailyUsage, AiUsageDayPoint, AiUsageSnapshot };

export const DEFAULT_DAILY_LIMIT_BY_MODEL: Record<string, number> = {
  "gemini-3.5-flash-lite": 1000,
  "gemini-flash-lite-latest": 1000,
  "gemini-2.5-flash-lite": 1000,
  "gemini-2.5-flash": 250,
  "gemini-3.8-flash": 250,
  "gemini-2.0-flash": 1500,
};

interface AiUsageFile {
  version: 1;
  customDailyLimit: number | null;
  totalRequestsAllTime: number;
  totalTokensAllTime: number;
  updatedAt: string;
  days: Record<string, AiDailyUsage>;
}

let usageQueue: Promise<unknown> = Promise.resolve();
let memoryUsageFile: AiUsageFile | null = null;

function withUsageLock<T>(fn: () => Promise<T>): Promise<T> {
  const run = usageQueue.then(fn, fn);
  usageQueue = run.then(
    () => undefined,
    () => undefined
  );
  return run;
}

export function getAiUsageFilePath(customPath?: string): string {
  if (customPath) return path.resolve(customPath);
  const dataDir = process.env.LOCAL_DATA_DIR?.trim() || path.join(process.cwd(), "data");
  return path.join(path.resolve(dataDir), "ai-usage.json");
}

export function getLocalDateKey(date = new Date()): string {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

export function formatShortDayLabel(dateKey: string): string {
  const parts = dateKey.split("-");
  if (parts.length !== 3) return dateKey;
  return `${parts[2]}.${parts[1]}.`;
}

export function getDefaultDailyLimitForModel(model?: string): number {
  const key = model?.trim();
  if (key && key in DEFAULT_DAILY_LIMIT_BY_MODEL) {
    return DEFAULT_DAILY_LIMIT_BY_MODEL[key]!;
  }
  return 1000;
}

function createEmptyDay(date: string): AiDailyUsage {
  return {
    date,
    requests: 0,
    successfulRequests: 0,
    rateLimits: 0,
    errors: 0,
    promptTokens: 0,
    outputTokens: 0,
    totalTokens: 0,
    byModel: {},
  };
}

function createEmptyFile(): AiUsageFile {
  return {
    version: 1,
    customDailyLimit: null,
    totalRequestsAllTime: 0,
    totalTokensAllTime: 0,
    updatedAt: new Date().toISOString(),
    days: {},
  };
}

function pruneOldDays(days: Record<string, AiDailyUsage>, keepDays = 30): void {
  const sortedKeys = Object.keys(days).sort();
  if (sortedKeys.length <= keepDays) return;
  const toRemove = sortedKeys.slice(0, sortedKeys.length - keepDays);
  for (const key of toRemove) {
    delete days[key];
  }
}

async function readUsageFile(customPath?: string): Promise<AiUsageFile> {
  if (!customPath && isBrowserOnlyStorage()) {
    if (!memoryUsageFile) {
      memoryUsageFile = createEmptyFile();
    }
    return memoryUsageFile;
  }
  const filePath = getAiUsageFilePath(customPath);
  try {
    const raw = await fs.readFile(filePath, "utf8");
    const parsed = JSON.parse(raw) as Partial<AiUsageFile>;
    if (!parsed || typeof parsed !== "object") {
      return createEmptyFile();
    }
    return {
      version: 1,
      customDailyLimit:
        typeof parsed.customDailyLimit === "number" &&
        Number.isInteger(parsed.customDailyLimit) &&
        parsed.customDailyLimit >= 1
          ? parsed.customDailyLimit
          : null,
      totalRequestsAllTime:
        typeof parsed.totalRequestsAllTime === "number" &&
        Number.isFinite(parsed.totalRequestsAllTime)
          ? Math.max(0, Math.floor(parsed.totalRequestsAllTime))
          : 0,
      totalTokensAllTime:
        typeof parsed.totalTokensAllTime === "number" &&
        Number.isFinite(parsed.totalTokensAllTime)
          ? Math.max(0, Math.floor(parsed.totalTokensAllTime))
          : 0,
      updatedAt:
        typeof parsed.updatedAt === "string"
          ? parsed.updatedAt
          : new Date().toISOString(),
      days:
        parsed.days && typeof parsed.days === "object"
          ? (parsed.days as Record<string, AiDailyUsage>)
          : {},
    };
  } catch (err) {
    const code =
      err && typeof err === "object" && "code" in err
        ? String((err as { code?: unknown }).code)
        : "";
    if (code === "ENOENT") {
      return createEmptyFile();
    }
    return createEmptyFile();
  }
}

async function writeUsageFileAtomic(
  data: AiUsageFile,
  customPath?: string
): Promise<void> {
  if (!customPath && isBrowserOnlyStorage()) {
    memoryUsageFile = data;
    return;
  }
  const filePath = getAiUsageFilePath(customPath);
  const dir = path.dirname(filePath);
  await fs.mkdir(dir, { recursive: true });

  const tmpPath = `${filePath}.${crypto.randomUUID()}.tmp`;
  await fs.writeFile(tmpPath, JSON.stringify(data, null, 2), "utf8");

  try {
    await fs.rename(tmpPath, filePath);
  } catch (renameErr) {
    const code =
      renameErr && typeof renameErr === "object" && "code" in renameErr
        ? String((renameErr as { code?: unknown }).code)
        : "";
    if (code === "EPERM" || code === "EEXIST") {
      await fs.copyFile(tmpPath, filePath);
      await fs.unlink(tmpPath).catch(() => {});
    } else {
      await fs.unlink(tmpPath).catch(() => {});
      throw renameErr;
    }
  }
}

export async function recordAiUsageEvent(
  event: {
    model: string;
    ok: boolean;
    status?: number;
    promptTokens?: number;
    outputTokens?: number;
    totalTokens?: number;
  },
  customPath?: string
): Promise<void> {
  await withUsageLock(async () => {
    const file = await readUsageFile(customPath);
    const todayKey = getLocalDateKey();
    const day = file.days[todayKey] ?? createEmptyDay(todayKey);

    const prompt = Math.max(0, Math.floor(event.promptTokens ?? 0));
    const output = Math.max(0, Math.floor(event.outputTokens ?? 0));
    const total = Math.max(prompt + output, Math.floor(event.totalTokens ?? 0));

    day.requests += 1;
    if (event.ok) {
      day.successfulRequests += 1;
    } else if (event.status === 429) {
      day.rateLimits += 1;
    } else {
      day.errors += 1;
    }

    day.promptTokens += prompt;
    day.outputTokens += output;
    day.totalTokens += total;

    const modelKey = event.model?.trim() || DEFAULT_GEMINI_MODEL;
    const prevModel = day.byModel[modelKey] ?? { requests: 0, tokens: 0 };
    day.byModel[modelKey] = {
      requests: prevModel.requests + 1,
      tokens: prevModel.tokens + total,
    };

    file.days[todayKey] = day;
    pruneOldDays(file.days, 30);

    file.totalRequestsAllTime += 1;
    file.totalTokensAllTime += total;
    file.updatedAt = new Date().toISOString();

    await writeUsageFileAtomic(file, customPath);
  });
}

export async function getAiUsageSnapshot(
  activeModel?: string,
  customPath?: string
): Promise<AiUsageSnapshot> {
  const file = await readUsageFile(customPath);
  const resolvedModel = activeModel?.trim() || DEFAULT_GEMINI_MODEL;
  const todayDate = getLocalDateKey();
  const today = file.days[todayDate] ?? createEmptyDay(todayDate);

  const dailyLimit =
    file.customDailyLimit ?? getDefaultDailyLimitForModel(resolvedModel);
  const usedToday = today.requests;
  const remainingToday = Math.max(0, dailyLimit - usedToday);
  const percentUsed =
    dailyLimit > 0
      ? Math.min(100, Math.round((usedToday / dailyLimit) * 100))
      : 0;
  const percentRemaining = Math.max(0, 100 - percentUsed);

  const last7Days: AiUsageDayPoint[] = [];
  const now = new Date();
  for (let offset = 6; offset >= 0; offset -= 1) {
    const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() - offset);
    const key = getLocalDateKey(d);
    const record = file.days[key];
    last7Days.push({
      date: key,
      label: formatShortDayLabel(key),
      requests: record?.requests ?? 0,
      totalTokens: record?.totalTokens ?? 0,
    });
  }

  return {
    todayDate,
    activeModel: resolvedModel,
    usedToday,
    dailyLimit,
    customDailyLimit: file.customDailyLimit,
    remainingToday,
    percentUsed,
    percentRemaining,
    promptTokensToday: today.promptTokens,
    outputTokensToday: today.outputTokens,
    totalTokensToday: today.totalTokens,
    rateLimitsToday: today.rateLimits,
    byModelToday: today.byModel ?? {},
    last7Days,
    totalRequestsAllTime: file.totalRequestsAllTime,
    totalTokensAllTime: file.totalTokensAllTime,
    updatedAt: file.updatedAt,
  };
}

export async function updateAiUsageConfig(
  patch: {
    dailyRequestLimit?: number | null;
    resetToday?: boolean;
  },
  customPath?: string
): Promise<void> {
  await withUsageLock(async () => {
    const file = await readUsageFile(customPath);
    if (patch.dailyRequestLimit !== undefined) {
      if (patch.dailyRequestLimit === null) {
        file.customDailyLimit = null;
      } else if (
        Number.isInteger(patch.dailyRequestLimit) &&
        patch.dailyRequestLimit >= 1 &&
        patch.dailyRequestLimit <= 1_000_000
      ) {
        file.customDailyLimit = patch.dailyRequestLimit;
      }
    }
    if (patch.resetToday) {
      const todayKey = getLocalDateKey();
      file.days[todayKey] = createEmptyDay(todayKey);
    }
    file.updatedAt = new Date().toISOString();
    await writeUsageFileAtomic(file, customPath);
  });
}
