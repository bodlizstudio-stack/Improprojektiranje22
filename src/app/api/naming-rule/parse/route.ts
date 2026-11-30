import { NextRequest, NextResponse } from "next/server";
import { z } from "zod";
import { parseNamingRuleWithAi } from "@/lib/ai/naming-rule";
import {
  isAllowedGeminiModel,
  type AllowedGeminiModel,
} from "@/lib/ai/types";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";

export const runtime = "nodejs";
export const maxDuration = 60;

const ParseNamingRuleRequestSchema = z.object({
  prompt: z
    .string()
    .trim()
    .min(2, "Vnesite opis pravila poimenovanja (vsaj 2 znaka).")
    .max(600, "Opis pravila je predolg (največ 600 znakov)."),
  model: z.string().trim().optional(),
});

export async function POST(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  const clientIp = getClientIp(request);
  const limitResult = checkRateLimit(`naming:${clientIp}`, 30, 60 * 1000);
  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Preveč zahtev. Počakajte ${limitResult.retryAfterSeconds} sekund.`,
      },
      {
        status: 429,
        headers: { "Retry-After": String(limitResult.retryAfterSeconds) },
      }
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

  const parsed = ParseNamingRuleRequestSchema.safeParse(body);
  if (!parsed.success) {
    const firstIssue =
      parsed.error.issues[0]?.message ?? "Neveljavni podatki za pravilo.";
    return NextResponse.json({ error: firstIssue }, { status: 400 });
  }

  let requestedModel: AllowedGeminiModel | undefined;
  if (parsed.data.model && parsed.data.model.length > 0) {
    if (!isAllowedGeminiModel(parsed.data.model)) {
      return NextResponse.json(
        { error: "Izbrani AI model ni dovoljen." },
        { status: 400 }
      );
    }
    requestedModel = parsed.data.model;
  }

  const result = await parseNamingRuleWithAi(
    parsed.data.prompt,
    requestedModel
  );
  return NextResponse.json(result);
}
