import { NextRequest, NextResponse } from "next/server";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import { archiveAndClearLocalLedger } from "@/lib/storage/local-ledger";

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
    const result = await archiveAndClearLocalLedger();
    return NextResponse.json({
      ok: true,
      clearedCount: result.clearedCount,
      nextId: result.nextId,
      backupFileName: result.backupFileName,
      backupRelPath: result.backupRelPath,
    });
  } catch (err) {
    const reason =
      err instanceof Error && err.message ? err.message : "neznana napaka";
    return NextResponse.json(
      {
        error: `Arhiviranje varnostne kopije in praznjenje evidence ni uspelo (${reason}).`,
      },
      { status: 500 }
    );
  }
}
