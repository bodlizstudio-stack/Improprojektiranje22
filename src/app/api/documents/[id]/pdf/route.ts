import { NextRequest, NextResponse } from "next/server";
import { isBrowserOnlyStorage } from "@/lib/runtime-mode";
import { getMimeTypeForFileName } from "@/lib/security/pdf-validator";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";
import {
  buildArchiveRelativePath,
  readPdfFromLocalArchive,
} from "@/lib/storage/local-archive";
import {
  findLocalDocument,
  isValidDocumentIdentifier,
} from "@/lib/storage/local-ledger";

export const runtime = "nodejs";

function toAsciiFallbackFilename(fileName: string): string {
  const ascii = fileName
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-zA-Z0-9._-]+/g, "_");
  return ascii || "dokument.pdf";
}

export async function GET(
  request: NextRequest,
  context: { params: Promise<{ id: string }> }
) {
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
      { error: "Strežniški arhiv ni aktiven v spletnem načinu." },
      { status: 404 }
    );
  }

  const { id } = await context.params;
  if (!isValidDocumentIdentifier(id)) {
    return NextResponse.json(
      { error: "Neveljaven identifikator dokumenta." },
      { status: 400 }
    );
  }

  const record = await findLocalDocument(id);
  if (!record) {
    return NextResponse.json(
      { error: "Dokument ni najden." },
      { status: 404 }
    );
  }

  const localRelPath =
    record.localArchiveRelPath ||
    buildArchiveRelativePath(record.datumPrejema, record.generatedFileName);
  const pdfBuffer = await readPdfFromLocalArchive(localRelPath);

  if (!pdfBuffer) {
    return NextResponse.json(
      { error: "Datoteka ni na voljo v lokalnem arhivu." },
      { status: 404 }
    );
  }

  const asciiName = toAsciiFallbackFilename(record.generatedFileName);
  const encodedName = encodeURIComponent(record.generatedFileName);
  const dispositionType =
    request.nextUrl.searchParams.get("download") === "1"
      ? "attachment"
      : "inline";

  return new NextResponse(new Uint8Array(pdfBuffer), {
    status: 200,
    headers: {
      "Content-Type": getMimeTypeForFileName(
        record.generatedFileName || record.originalFileName
      ),
      "Content-Disposition": `${dispositionType}; filename="${asciiName}"; filename*=UTF-8''${encodedName}`,
      "X-Archive-Source": "local",
      "Cache-Control": "no-store",
    },
  });
}
