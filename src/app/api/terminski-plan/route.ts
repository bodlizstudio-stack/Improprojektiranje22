import { NextRequest, NextResponse } from "next/server";
import { extractText } from "unpdf";
import { z } from "zod";
import { AiRateLimitError } from "@/lib/ai/gemini-adapter";
import {
  generateTerminskiPlanItems,
  TerminskiPlanRequestSchema,
  type TerminskiPlanInputDoc,
} from "@/lib/ai/terminski-plan";
import { TERMINSKI_PLAN_TIPS } from "@/lib/excel-terminski-plan";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import { extractSafeFileExtension } from "@/lib/security/pdf-validator";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
import { isSameOriginMutationRequest } from "@/lib/security/request-origin";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import { extractTextFromOfficeOrTextBuffer } from "@/lib/security/text-extractor";
import {
  buildArchiveRelativePath,
  readPdfFromLocalArchive,
} from "@/lib/storage/local-archive";
import { listLocalDocuments } from "@/lib/storage/local-ledger";

export const runtime = "nodejs";
export const maxDuration = 60;

const TerminskiPlanResponseItemSchema = z.object({
  sourceDocId: z.number().int().min(1),
  opis: z.string().max(120),
  datum: z.string().max(20),
  ura: z.string().max(16),
  povzetek: z.string().max(300),
  tip: z.enum(TERMINSKI_PLAN_TIPS),
  podjetje: z.string().max(160),
  status: z.enum(["Odprto", "V teku", "Čaka stranko", "Opravljeno"]).optional(),
  sourceFilename: z.string().max(360),
});

const TerminskiPlanApiResponseSchema = z.object({
  ok: z.literal(true),
  items: z.array(TerminskiPlanResponseItemSchema),
  skippedCount: z.number().int().min(0),
  modelUsed: z.string(),
  provider: z.enum(["gemini", "mock"]),
  warning: z.string().optional(),
});

async function enrichDocumentsWithLocalText(
  docs: TerminskiPlanInputDoc[]
): Promise<TerminskiPlanInputDoc[]> {
  if (isBrowserOnlyStorage()) return docs;

  const needsText = docs.some((d) => !(d.extractedTextPreview ?? "").trim());
  if (!needsText) return docs;

  let recordsByDocId = new Map<
    number,
    {
      datumPrejema: string;
      generatedFileName: string;
      originalFileName: string;
      localArchiveRelPath: string | null;
    }
  >();

  try {
    const { documents } = await listLocalDocuments();
    recordsByDocId = new Map(
      documents.map((r) => [
        r.docId,
        {
          datumPrejema: r.datumPrejema,
          generatedFileName: r.generatedFileName,
          originalFileName: r.originalFileName,
          localArchiveRelPath: r.localArchiveRelPath,
        },
      ])
    );
  } catch {
    return docs;
  }

  return Promise.all(
    docs.map(async (doc) => {
      if ((doc.extractedTextPreview ?? "").trim().length > 0) {
        return doc;
      }

      const rec = recordsByDocId.get(doc.id);
      if (!rec) return doc;

      const relPath =
        rec.localArchiveRelPath ||
        buildArchiveRelativePath(rec.datumPrejema, rec.generatedFileName);
      const buffer = await readPdfFromLocalArchive(relPath).catch(() => null);
      if (!buffer || buffer.byteLength === 0) return doc;

      const ext = extractSafeFileExtension(
        rec.generatedFileName || rec.originalFileName
      );

      let preview = "";
      if (!ext || ext === ".pdf") {
        try {
          const parsed = await extractText(new Uint8Array(buffer), {
            mergePages: true,
          });
          preview =
            typeof parsed.text === "string"
              ? parsed.text.trim().slice(0, 2500)
              : "";
        } catch {
          preview = "";
        }
      } else {
        try {
          const extracted = await extractTextFromOfficeOrTextBuffer(
            buffer,
            rec.originalFileName || rec.generatedFileName
          );
          preview = (extracted.text || "").trim().slice(0, 2500);
        } catch {
          preview = "";
        }
      }

      if (!preview) return doc;
      return { ...doc, extractedTextPreview: preview };
    })
  );
}

export async function POST(request: NextRequest) {
  if (
    !isSameOriginMutationRequest({
      method: request.method,
      headers: request.headers,
      nextUrl: request.nextUrl,
      cookies: request.cookies,
      sessionCookieName: SESSION_COOKIE_NAME,
    })
  ) {
    return NextResponse.json(
      { error: "Varnostna zavrnitev: neveljaven izvor zahteve." },
      { status: 403 }
    );
  }

  const token = request.cookies.get(SESSION_COOKIE_NAME)?.value;
  const session = await verifySessionToken(token);
  if (!session) {
    return NextResponse.json(
      { error: "Nepooblaščen dostop." },
      { status: 401 }
    );
  }

  const clientIp = getClientIp(request);
  const limitResult = checkRateLimit(
    `terminski-plan:${clientIp}`,
    30,
    60 * 1000
  );
  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Presežena omejitev zahtev. Počakajte ${limitResult.retryAfterSeconds} sekund.`,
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

  const parsed = TerminskiPlanRequestSchema.safeParse(body);
  if (!parsed.success) {
    return NextResponse.json(
      {
        error:
          parsed.error.issues[0]?.message ??
          "Podatki dokumentov za terminski plan niso veljavni.",
      },
      { status: 400 }
    );
  }

  try {
    const enrichedDocs = await enrichDocumentsWithLocalText(
      parsed.data.documents
    );
    const generated = await generateTerminskiPlanItems(enrichedDocs, {
      mode: parsed.data.mode,
      requestedModel: parsed.data.model,
    });

    const responsePayload = TerminskiPlanApiResponseSchema.parse({
      ok: true,
      items: generated.items,
      skippedCount: generated.skippedCount,
      modelUsed: generated.modelUsed,
      provider: generated.provider,
      ...(generated.warning ? { warning: generated.warning } : {}),
    });

    return NextResponse.json(responsePayload, {
      status: 200,
      headers: {
        "Cache-Control": "no-store",
      },
    });
  } catch (err) {
    if (err instanceof AiRateLimitError) {
      return NextResponse.json(
        {
          error: err.message,
          retryable: true,
          retryAfterSeconds: err.retryAfterSeconds,
        },
        {
          status: err.status,
          headers: { "Retry-After": String(err.retryAfterSeconds) },
        }
      );
    }
    const rawMessage = err instanceof Error ? err.message.trim() : "";
    return NextResponse.json(
      {
        error: rawMessage || "Priprava terminskega plana z AI ni uspela.",
      },
      { status: 500 }
    );
  }
}
