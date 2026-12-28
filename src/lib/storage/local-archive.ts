import fs from "node:fs/promises";
import path from "node:path";
import {
  parseSlovenianDateParts,
  sanitizeFilenameSegment,
} from "@/lib/schemas/document";
import { getLocalDataDir } from "./local-data-dir";

export interface ArchiveRuntimeInfo {
  configuredValue: string;
  resolvedPath: string;
  envVar: "DRIVE_ARCHIVE_DIR" | "LOCAL_ARCHIVE_DIR" | "default";
  driveArchiveActive: boolean;
  ledgerPath: string;
}

export function isDriveArchiveConfigured(): boolean {
  return Boolean(process.env.DRIVE_ARCHIVE_DIR?.trim());
}

export function getLocalArchiveRoot(): string {
  const configured =
    process.env.DRIVE_ARCHIVE_DIR?.trim() ||
    process.env.LOCAL_ARCHIVE_DIR?.trim() ||
    "./data/arhiv";
  return path.resolve(process.cwd(), configured);
}

export function getArchiveRuntimeInfo(): ArchiveRuntimeInfo {
  const driveVal = process.env.DRIVE_ARCHIVE_DIR?.trim();
  const localVal = process.env.LOCAL_ARCHIVE_DIR?.trim();
  const envVar: ArchiveRuntimeInfo["envVar"] = driveVal
    ? "DRIVE_ARCHIVE_DIR"
    : localVal
    ? "LOCAL_ARCHIVE_DIR"
    : "default";
  const configuredValue = driveVal || localVal || "./data/arhiv";
  const resolvedPath = getLocalArchiveRoot();
  const defaultLocalPath = path.resolve(process.cwd(), "./data/arhiv");
  const isCustomDriveDir = Boolean(
    driveVal && path.resolve(process.cwd(), driveVal) !== defaultLocalPath
  );
  const ledgerPath = path.join(getLocalDataDir(), "evidenca.json");

  return {
    configuredValue,
    resolvedPath,
    envVar,
    driveArchiveActive: isCustomDriveDir,
    ledgerPath,
  };
}

function getArchiveDateParts(datumPrejema: string): {
  year: string;
  yearMonth: string;
  fullDate: string;
} {
  const parts = parseSlovenianDateParts(datumPrejema);
  const now = new Date();
  const y = parts ? parts.year : now.getFullYear();
  const m = parts ? parts.month : now.getMonth() + 1;
  const d = parts ? parts.day : now.getDate();

  const year = String(y);
  const month = String(m).padStart(2, "0");
  const day = String(d).padStart(2, "0");

  return {
    year,
    yearMonth: `${year}-${month}`,
    fullDate: `${day}.${month}.${year}`,
  };
}

function sanitizeArchiveFilename(generatedFilename: string): string {
  const cleaned = sanitizeFilenameSegment(generatedFilename).replace(
    /^[.\-\s]+|[.\s]+$/g,
    ""
  );
  const baseName = path.basename(cleaned);
  if (!baseName) {
    return "dokument.pdf";
  }
  return /\.[a-z0-9]{1,12}$/i.test(baseName) ? baseName : `${baseName}.pdf`;
}

/**
 * Sestavi varno relativno pot v lokalnem arhivu po datumih:
 * `<LETO>/<LETO-MESEC>/<DD.MM.LLLL>/<ime>.pdf` (npr. `2026/2026-11/26.11.2026/...pdf`).
 */
export function buildArchiveRelativePath(
  datumPrejema: string,
  generatedFilename: string
): string {
  const { year, yearMonth, fullDate } = getArchiveDateParts(datumPrejema);
  const safeName = sanitizeArchiveFilename(generatedFilename);
  return `${year}/${yearMonth}/${fullDate}/${safeName}`;
}

/**
 * Preveri, da relativna pot ostane strogo znotraj korenske mape arhiva.
 */
export function resolveSafeArchivePath(relativePath: string): string {
  const root = getLocalArchiveRoot();
  const normalized = relativePath
    .replace(/\\/g, "/")
    .replace(/^\/+/, "")
    .trim();

  if (!normalized || normalized.includes("\0")) {
    throw new Error("Neveljavna pot v arhivu.");
  }

  const resolved = path.resolve(root, normalized);
  const relFromRoot = path.relative(root, resolved);
  if (
    !relFromRoot ||
    relFromRoot.startsWith("..") ||
    path.isAbsolute(relFromRoot)
  ) {
    throw new Error("Nedovoljen dostop zunaj mape arhiva.");
  }

  return resolved;
}

export async function savePdfToLocalArchive(
  datumPrejema: string,
  generatedFilename: string,
  buffer: Buffer
): Promise<
  | { ok: true; relativePath: string; absolutePath: string }
  | { ok: false; warning: string }
> {
  try {
    const relativePath = buildArchiveRelativePath(
      datumPrejema,
      generatedFilename
    );
    const absolutePath = resolveSafeArchivePath(relativePath);
    await fs.mkdir(path.dirname(absolutePath), { recursive: true });
    await fs.writeFile(absolutePath, buffer);
    return { ok: true, relativePath, absolutePath };
  } catch (err) {
    const reason =
      err instanceof Error && err.message ? err.message : "neznana napaka";
    return {
      ok: false,
      warning: `Arhiviranje v lokalno mapo ni uspelo (${reason}).`,
    };
  }
}

export async function movePdfInLocalArchive(
  oldRelativePath: string,
  newDatumPrejema: string,
  newGeneratedFilename: string
): Promise<{
  ok: boolean;
  relativePath: string;
  moved: boolean;
  warning?: string;
}> {
  const newRelativePath = buildArchiveRelativePath(
    newDatumPrejema,
    newGeneratedFilename
  );

  if (oldRelativePath === newRelativePath) {
    return { ok: true, relativePath: newRelativePath, moved: false };
  }

  try {
    const srcPath = resolveSafeArchivePath(oldRelativePath);
    const destPath = resolveSafeArchivePath(newRelativePath);

    try {
      await fs.access(srcPath);
    } catch {
      return { ok: true, relativePath: oldRelativePath, moved: false };
    }

    await fs.mkdir(path.dirname(destPath), { recursive: true });
    try {
      await fs.rename(srcPath, destPath);
    } catch (renameErr) {
      const code =
        renameErr && typeof renameErr === "object" && "code" in renameErr
          ? String((renameErr as { code?: unknown }).code)
          : "";
      if (code === "EXDEV" || code === "EPERM") {
        await fs.copyFile(srcPath, destPath);
        await fs.unlink(srcPath);
      } else {
        throw renameErr;
      }
    }

    return { ok: true, relativePath: newRelativePath, moved: true };
  } catch (err) {
    const reason =
      err instanceof Error && err.message ? err.message : "neznana napaka";
    return {
      ok: false,
      relativePath: oldRelativePath,
      moved: false,
      warning: `Preimenovanje PDF datoteke na disku ni uspelo (${reason}).`,
    };
  }
}

export async function readPdfFromLocalArchive(
  relativePath: string
): Promise<Buffer | null> {
  try {
    const absolutePath = resolveSafeArchivePath(relativePath);
    return await fs.readFile(absolutePath);
  } catch {
    return null;
  }
}

export async function deletePdfFromLocalArchive(
  relativePath: string
): Promise<{ deleted: boolean; warning?: string }> {
  try {
    const absolutePath = resolveSafeArchivePath(relativePath);
    await fs.unlink(absolutePath);
    return { deleted: true };
  } catch (err) {
    if (
      err &&
      typeof err === "object" &&
      "code" in err &&
      (err as { code?: string }).code === "ENOENT"
    ) {
      return { deleted: false };
    }
    const reason =
      err instanceof Error && err.message ? err.message : "neznana napaka";
    return {
      deleted: false,
      warning: `Brisanje iz arhivske mape ni uspelo (${reason}).`,
    };
  }
}
