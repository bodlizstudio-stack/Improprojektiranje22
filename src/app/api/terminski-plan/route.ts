import { NextRequest, NextResponse } from "next/server";
import { extractText } from "unpdf";
import { AiRateLimitError } from "@/lib/ai/gemini-adapter";
import {
  generateTerminskiPlanItems,
  TerminskiPlanRequestSchema,
  type TerminskiPlanInputDoc,
} from "@/lib/ai/terminski-plan";
import { buildTerminskiPlanWorkbook } from "@/lib/excel-terminski-plan";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import { extractSafeFileExtension } from "@/lib/security/pdf-validator";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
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
              ? parsed.text.trim().slice(0, 2000)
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
          preview = (extracted.text || "").trim().slice(0, 2000);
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
    20,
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
    const { items } = await generateTerminskiPlanItems(
      enrichedDocs,
      parsed.data.model
    );

    if (items.length === 0) {
      return NextResponse.json({
        ok: true,
        count: 0,
        empty: true,
        message:
          "Med potrjenimi dokumenti ni bilo zaznanih rokov ali nalog za terminski plan.",
      });
    }

    const workbook = buildTerminskiPlanWorkbook(items);
    const buffer = await workbook.xlsx.writeBuffer();
    const today = new Date().toISOString().slice(0, 10);

    return new NextResponse(Buffer.from(buffer), {
      status: 200,
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": `attachment; filename="INPRO_GROUP_terminski_plan_${today}.xlsx"`,
        "X-Terminski-Plan-Count": String(items.length),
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
        error:
          rawMessage || "Priprava terminskega plana z AI ni uspela.",
      },
      { status: 500 }
    );
  }
}
