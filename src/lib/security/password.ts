import crypto from "node:crypto";
import bcrypt from "bcryptjs";

const DEFAULT_PBKDF2_ITERATIONS = 100000;

/**
 * Ustvari PBKDF2-SHA256 zgoščeno vrednost gesla v obliki:
 * pbkdf2:<iteracije>:<solHex>:<izpeljanKljučHex>
 */
export function hashPasswordPbkdf2(plainPassword: string): string {
  const saltHex = crypto.randomBytes(16).toString("hex");
  const derivedHex = crypto
    .pbkdf2Sync(plainPassword, saltHex, DEFAULT_PBKDF2_ITERATIONS, 32, "sha256")
    .toString("hex");
  return `pbkdf2:${DEFAULT_PBKDF2_ITERATIONS}:${saltHex}:${derivedHex}`;
}

/**
 * Varno preveri geslo proti zgoščeni vrednosti (podpira tako PBKDF2 kot bcryptjs).
 */
export async function verifyPassword(
  plainPassword: string,
  storedHash: string
): Promise<boolean> {
  if (!plainPassword || !storedHash) return false;
  const trimmed = storedHash.trim();

  if (trimmed.startsWith("pbkdf2:")) {
    const parts = trimmed.split(":");
    if (parts.length !== 4) return false;
    const iterations = Number(parts[1]);
    const saltHex = parts[2];
    const expectedHex = parts[3];
    if (
      !Number.isInteger(iterations) ||
      iterations < 10000 ||
      !saltHex ||
      !expectedHex
    ) {
      return false;
    }

    const expectedBuf = Buffer.from(expectedHex, "hex");
    if (expectedBuf.length === 0) return false;

    const derivedBuf = crypto.pbkdf2Sync(
      plainPassword,
      saltHex,
      iterations,
      expectedBuf.length,
      "sha256"
    );

    if (derivedBuf.length !== expectedBuf.length) return false;
    return crypto.timingSafeEqual(derivedBuf, expectedBuf);
  }

  if (
    trimmed.startsWith("$2a$") ||
    trimmed.startsWith("$2b$") ||
    trimmed.startsWith("$2y$")
  ) {
    try {
      return await bcrypt.compare(plainPassword, trimmed);
    } catch {
      return false;
    }
  }

  return false;
}

/**
 * Časovno varna primerjava dostopne kode (prek SHA-256 povzetkov enake dolžine).
 */
export function verifyAccessCode(
  submittedCode: string,
  configuredCode: string
): boolean {
  const submitted = submittedCode.trim();
  const configured = configuredCode.trim();
  if (!submitted || !configured) return false;

  const submittedHash = crypto
    .createHash("sha256")
    .update(submitted, "utf8")
    .digest();
  const configuredHash = crypto
    .createHash("sha256")
    .update(configured, "utf8")
    .digest();

  return crypto.timingSafeEqual(submittedHash, configuredHash);
}
