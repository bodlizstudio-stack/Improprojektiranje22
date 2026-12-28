import { NextRequest, NextResponse } from "next/server";
import { z } from "zod";
import { isAllowedGeminiModel, type AllowedGeminiModel } from "@/lib/ai/types";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import {
  CompanyOptionSchema,
  FilenameRuleConfigSchema,
} from "@/lib/schemas/document";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import {
  readLocalServerSettings,
  writeLocalServerSettings,
} from "@/lib/storage/local-settings";

export const runtime = "nodejs";

const SettingsPatchSchema = z.object({
  nextId: z.number().int().min(1).optional(),
  companies: z.array(CompanyOptionSchema).min(1).optional(),
  geminiModel: z.string().trim().optional(),
  queueSpeed: z.enum(["auto", "fast", "free_safe"]).optional(),
  namingRule: FilenameRuleConfigSchema.optional(),
});

export async function GET(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  if (isBrowserOnlyStorage()) {
    return NextResponse.json({
      storageMode: "browser",
      exists: false,
      settings: null,
    });
  }

  try {
    const { exists, settings } = await readLocalServerSettings();
    return NextResponse.json({
      storageMode: "local",
      exists,
      settings,
    });
  } catch {
    return NextResponse.json(
      { error: "Branje lokalnih nastavitev ni uspelo." },
      { status: 500 }
    );
  }
}

export async function PUT(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  if (isBrowserOnlyStorage()) {
    return NextResponse.json({
      ok: true,
      storageMode: "browser",
      persisted: false,
    });
  }

  let rawBody: unknown;
  try {
    rawBody = await request.json();
  } catch {
    return NextResponse.json(
      { error: "Neveljavna JSON zahteva za nastavitve." },
      { status: 400 }
    );
  }

  const parsed = SettingsPatchSchema.safeParse(rawBody);
  if (!parsed.success) {
    return NextResponse.json(
      {
        error:
          parsed.error.issues[0]?.message ??
          "Poslane nastavitve niso veljavne.",
      },
      { status: 400 }
    );
  }

  let geminiModel: AllowedGeminiModel | undefined;
  if (parsed.data.geminiModel !== undefined) {
    if (!isAllowedGeminiModel(parsed.data.geminiModel)) {
      return NextResponse.json(
        { error: "Izbrani AI model ni dovoljen." },
        { status: 400 }
      );
    }
    geminiModel = parsed.data.geminiModel;
  }

  try {
    const saved = await writeLocalServerSettings({
      nextId: parsed.data.nextId,
      companies: parsed.data.companies,
      geminiModel,
      queueSpeed: parsed.data.queueSpeed,
      namingRule: parsed.data.namingRule,
    });
    return NextResponse.json({
      ok: true,
      storageMode: "local",
      persisted: true,
      settings: saved,
    });
  } catch {
    return NextResponse.json(
      { error: "Shranjevanje lokalnih nastavitev ni uspelo." },
      { status: 500 }
    );
  }
}
