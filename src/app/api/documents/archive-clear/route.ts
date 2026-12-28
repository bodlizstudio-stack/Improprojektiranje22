import { NextRequest, NextResponse } from "next/server";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
import { archiveAndClearLocalLedger } from "@/lib/storage/local-ledger";
import {
  readLocalServerSettings,
  writeLocalServerSettings,
} from "@/lib/storage/local-settings";

export const runtime = "nodejs";

export async function POST(request: NextRequest) {
  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  const limitResult = checkRateLimit(
    `archive-clear:${getClientIp(request)}`,
    5,
    15 * 60 * 1000
  );
  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Preveč zahtev za praznjenje evidence. Poskusite znova čez ${limitResult.retryAfterSeconds} sekund.`,
      },
      {
        status: 429,
        headers: { "Retry-After": String(limitResult.retryAfterSeconds) },
      }
    );
  }

  if (isBrowserOnlyStorage()) {
    return NextResponse.json(
      {
        error:
          "V spletnem načinu se evidenca čisti neposredno v brskalniku.",
      },
      { status: 400 }
    );
  }

  try {
    const { settings } = await readLocalServerSettings();
    const result = await archiveAndClearLocalLedger(
      undefined,
      undefined,
      settings.nextId
    );
    await writeLocalServerSettings({ nextId: result.nextId }).catch(() => {});
    return NextResponse.json({
      ok: true,
      clearedCount: result.clearedCount,
      nextId: result.nextId,
      backupFileName: result.backupFileName,
      backupRelPath: result.backupRelPath,
    });
  } catch {
    return NextResponse.json(
      {
        error: "Arhiviranje varnostne kopije in praznjenje evidence ni uspelo.",
      },
      { status: 500 }
    );
  }
}
