import JSZip from "jszip";
import {
  generateDocumentFilename,
  type FilenameRenderOptions,
  type ValutaDokumenta,
  type VrstaDokumenta,
} from "@/lib/schemas/document";
import { extractSafeFileExtension } from "@/lib/security/pdf-validator";

export interface ZipDocumentEntry {
  document: {
    id: number;
    vrstaDokumenta: VrstaDokumenta;
    stInterneFakture?: string;
    stDobaviteljeveFakture?: string;
    naslovnik: string;
    vrstaStoritve: string;
    bruto?: number | null;
    neto?: number | null;
    ddv?: number | null;
    valuta?: ValutaDokumenta | string | null;
    podjetje: string;
    sifraPodjetja?: string;
    datumPrejema: string;
    datumDokumenta?: string;
    datumA?: string;
    mesecObracuna?: string;
    placano?: string;
    zalozenaSredstva?: string;
    imeDatotekePoMeri?: string | null;
    fileExtension?: string | null;
  };
  originalFileName?: string | null;
  bytes: Uint8Array;
}

/**
 * Zagotovi unikatno ime datoteke znotraj ZIP arhiva (ob podvojitvi doda " (2)", " (3)" pred končnico).
 */
export function deduplicateZipFilename(
  fileName: string,
  used: Set<string>
): string {
  if (!used.has(fileName)) {
    used.add(fileName);
    return fileName;
  }
  const ext = extractSafeFileExtension(fileName);
  const stem = ext ? fileName.slice(0, -ext.length) : fileName;
  let counter = 2;
  let candidate = `${stem} (${counter})${ext}`;
  while (used.has(candidate)) {
    counter += 1;
    candidate = `${stem} (${counter})${ext}`;
  }
  used.add(candidate);
  return candidate;
}

/**
 * Sestavi JSZip arhiv s preimenovanimi datotekami (ohrani izvirne končnice in prepreči podvojena imena).
 */
export function buildRenamedZipArchive(
  entries: ZipDocumentEntry[],
  filenameOptions?: FilenameRenderOptions
): { zip: JSZip; fileNames: string[] } {
  const zip = new JSZip();
  const usedNames = new Set<string>();
  const fileNames: string[] = [];

  for (const entry of entries) {
    const resolvedExtension =
      entry.document.fileExtension?.trim() ||
      extractSafeFileExtension(entry.originalFileName) ||
      ".pdf";
    const generatedName = generateDocumentFilename(
      { ...entry.document, fileExtension: resolvedExtension },
      filenameOptions
    );
    const targetName = deduplicateZipFilename(generatedName, usedNames);
    zip.file(targetName, entry.bytes.slice());
    fileNames.push(targetName);
  }

  return { zip, fileNames };
}
