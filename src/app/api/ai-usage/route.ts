import { NextRequest, NextResponse } from "next/server";
import { isAllowedGeminiModel } from "@/lib/ai/types";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import {
  getAiUsageSnapshot,
  updateAiUsageConfig,
} from "@/lib/storage/ai-usage";

export const runtime = "nodejs";

export async function GET(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  const modelParam = request.nextUrl.searchParams.get("model")?.trim();
  const activeModel =
    modelParam && isAllowedGeminiModel(modelParam) ? modelParam : undefined;

  const usage = await getAiUsageSnapshot(activeModel);
  return NextResponse.json({ usage });
}

export async function PATCH(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json(
      { error: "Neveljavna JSON zahteva." },
      { status: 400 }
    );
  }

  if (!body || typeof body !== "object") {
    return NextResponse.json(
      { error: "Manjkajo podatki za posodobitev." },
      { status: 400 }
    );
  }

  const raw = body as Record<string, unknown>;
  let dailyRequestLimit: number | null | undefined;
  if ("dailyRequestLimit" in raw) {
    if (raw.dailyRequestLimit === null) {
      dailyRequestLimit = null;
    } else if (
      typeof raw.dailyRequestLimit === "number" &&
      Number.isInteger(raw.dailyRequestLimit) &&
      raw.dailyRequestLimit >= 1 &&
      raw.dailyRequestLimit <= 1_000_000
    ) {
      dailyRequestLimit = raw.dailyRequestLimit;
    } else {
      return NextResponse.json(
        {
          error:
            "Dnevna omejitev mora biti celo število med 1 in 1.000.000 ali null.",
        },
        { status: 400 }
      );
    }
  }

  const resetToday = raw.resetToday === true;
  await updateAiUsageConfig({ dailyRequestLimit, resetToday });

  const modelParam =
    typeof raw.model === "string" && isAllowedGeminiModel(raw.model.trim())
      ? raw.model.trim()
      : undefined;
  const usage = await getAiUsageSnapshot(modelParam);

  return NextResponse.json({ usage });
}
