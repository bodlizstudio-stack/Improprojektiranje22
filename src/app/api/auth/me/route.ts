import { NextRequest, NextResponse } from "next/server";
import { getAiRuntimeInfo } from "@/lib/ai";
import { getRuntimeModeInfo, isBrowserOnlyStorage } from "@/lib/runtime-mode";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import { getAiUsageSnapshot } from "@/lib/storage/ai-usage";
import { getArchiveRuntimeInfo } from "@/lib/storage/local-archive";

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

  const ai = getAiRuntimeInfo();
  const aiUsage = await getAiUsageSnapshot(ai.model);
  const modeInfo = getRuntimeModeInfo();

  return NextResponse.json({
    authenticated: true,
    user: { email: session.sub },
    ...modeInfo,
    ai,
    aiUsage,
    archive: isBrowserOnlyStorage() ? null : getArchiveRuntimeInfo(),
  });
}
