import crypto from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";
import {
  DEFAULT_GEMINI_MODEL,
  DEFAULT_QUEUE_SPEED,
  isAllowedGeminiModel,
  type AllowedGeminiModel,
  type QueueSpeedMode,
} from "@/lib/ai/types";
import {
  DEFAULT_COMPANIES,
  DEFAULT_FILENAME_RULE,
  FilenameRuleConfigSchema,
  sanitizeCompaniesRegistry,
  type CompanyOption,
  type FilenameRuleConfig,
} from "@/lib/schemas/document";
import {
  DEFAULT_STARTING_ID,
  type PersistentWorkspaceSettings,
} from "./browser-storage";
import { getLocalDataDir } from "./local-data-dir";
import { readLedger, setLocalLedgerNextId } from "./local-ledger";

let settingsQueue: Promise<unknown> = Promise.resolve();

function withSettingsLock<T>(fn: () => Promise<T>): Promise<T> {
  const run = settingsQueue.then(fn, fn);
  settingsQueue = run.then(
    () => undefined,
    () => undefined
  );
  return run;
}

export function getLocalSettingsFilePath(customPath?: string): string {
  if (customPath) return path.resolve(customPath);
  return path.join(getLocalDataDir(), "settings.json");
}

function createDefaults(): PersistentWorkspaceSettings {
  return {
    version: 1,
    nextId: DEFAULT_STARTING_ID,
    companies: DEFAULT_COMPANIES.map((c) => ({
      code: c.code,
      name: c.name,
      aliases: [...c.aliases],
    })),
    geminiModel: DEFAULT_GEMINI_MODEL,
    queueSpeed: DEFAULT_QUEUE_SPEED,
    namingRule: { ...DEFAULT_FILENAME_RULE },
    updatedAt: new Date().toISOString(),
  };
}

function normalizeServerSettings(
  raw: Partial<PersistentWorkspaceSettings> | null | undefined,
  fallback?: PersistentWorkspaceSettings
): PersistentWorkspaceSettings {
  const base = fallback ?? createDefaults();
  const nextId =
    typeof raw?.nextId === "number" &&
    Number.isInteger(raw.nextId) &&
    raw.nextId >= 1
      ? raw.nextId
      : base.nextId;
  const companies =
    Array.isArray(raw?.companies) && raw.companies.length > 0
      ? sanitizeCompaniesRegistry(raw.companies)
      : base.companies;
  const geminiModel: AllowedGeminiModel =
    typeof raw?.geminiModel === "string" &&
    isAllowedGeminiModel(raw.geminiModel)
      ? raw.geminiModel
      : base.geminiModel;
  const queueSpeed: QueueSpeedMode =
    raw?.queueSpeed === "auto" ||
    raw?.queueSpeed === "fast" ||
    raw?.queueSpeed === "free_safe"
      ? raw.queueSpeed
      : base.queueSpeed;
  let namingRule: FilenameRuleConfig = base.namingRule;
  if (raw?.namingRule) {
    const parsed = FilenameRuleConfigSchema.safeParse(raw.namingRule);
    if (parsed.success) {
      namingRule = parsed.data;
    }
  }
  return {
    version: 1,
    nextId,
    companies,
    geminiModel,
    queueSpeed,
    namingRule,
    updatedAt:
      typeof raw?.updatedAt === "string" && raw.updatedAt
        ? raw.updatedAt
        : new Date().toISOString(),
  };
}

async function writeSettingsAtomic(
  filePath: string,
  settings: PersistentWorkspaceSettings
): Promise<void> {
  const dir = path.dirname(filePath);
  await fs.mkdir(dir, { recursive: true });
  const tmpPath = path.join(
    dir,
    `.settings.${process.pid}.${crypto.randomUUID()}.tmp`
  );
  await fs.writeFile(tmpPath, JSON.stringify(settings, null, 2), "utf8");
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

export async function readLocalServerSettings(
  customSettingsPath?: string,
  customLedgerPath?: string
): Promise<{ exists: boolean; settings: PersistentWorkspaceSettings }> {
  const filePath = getLocalSettingsFilePath(customSettingsPath);
  let exists = false;
  let parsed: Partial<PersistentWorkspaceSettings> | null = null;

  try {
    const raw = await fs.readFile(filePath, "utf8");
    parsed = JSON.parse(raw) as Partial<PersistentWorkspaceSettings>;
    exists = true;
  } catch (err) {
    const code =
      err && typeof err === "object" && "code" in err
        ? String((err as { code?: unknown }).code)
        : "";
    if (code !== "ENOENT") {
      throw err;
    }
  }

  const normalized = normalizeServerSettings(parsed);
  try {
    const ledger = await readLedger(customLedgerPath);
    const maxDocId = ledger.documents.reduce(
      (max, doc) =>
        Number.isInteger(doc.docId) ? Math.max(max, doc.docId) : max,
      0
    );
    if (exists) {
      normalized.nextId =
        maxDocId >= 1
          ? Math.max(normalized.nextId, maxDocId + 1)
          : normalized.nextId;
    } else {
      normalized.nextId = Math.max(
        normalized.nextId,
        ledger.nextId,
        maxDocId >= 1 ? maxDocId + 1 : 0
      );
    }
  } catch {
    // Če evidenca še ni ustvarjena, obdrži vrednost iz settings.json
  }

  return { exists, settings: normalized };
}

export async function writeLocalServerSettings(
  patch: Partial<{
    nextId: number;
    companies: CompanyOption[];
    geminiModel: AllowedGeminiModel;
    queueSpeed: QueueSpeedMode;
    namingRule: FilenameRuleConfig;
  }>,
  customSettingsPath?: string,
  customLedgerPath?: string
): Promise<PersistentWorkspaceSettings> {
  return withSettingsLock(async () => {
    const filePath = getLocalSettingsFilePath(customSettingsPath);
    const { settings: current } = await readLocalServerSettings(
      customSettingsPath,
      customLedgerPath
    );
    const merged = normalizeServerSettings(
      {
        ...current,
        ...patch,
        updatedAt: new Date().toISOString(),
      },
      current
    );
    await writeSettingsAtomic(filePath, merged);
    if (
      typeof patch.nextId === "number" &&
      Number.isInteger(patch.nextId) &&
      patch.nextId >= 1
    ) {
      await setLocalLedgerNextId(patch.nextId, customLedgerPath);
    }
    return merged;
  });
}
