export const SESSION_COOKIE_NAME = "inpro22_session";
export const SESSION_TTL_SECONDS = 60 * 60 * 8; // 8 ur

export interface SessionPayload {
  sub: string;
  iat: number;
  exp: number;
}

function getSessionSecretBytes(): Uint8Array {
  const secret = process.env.SESSION_SECRET?.trim() ?? "";
  const minLength =
    process.env.VERCEL === "1" || process.env.NODE_ENV === "production" ? 32 : 16;
  if (!secret || secret.length < minLength) {
    throw new Error(
      `Manjka ali je prekratek okoljski ključ SESSION_SECRET (najmanj ${minLength} znakov).`
    );
  }
  return new TextEncoder().encode(secret);
}

function toBase64Url(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]!);
  }
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}

function fromBase64Url(input: string): Uint8Array {
  const padded = input.replace(/-/g, "+").replace(/_/g, "/");
  const padLen = (4 - (padded.length % 4)) % 4;
  const base64 = padded + "=".repeat(padLen);
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function importHmacKey(): Promise<CryptoKey> {
  const secretBytes = getSessionSecretBytes();
  const keyData = secretBytes.buffer.slice(
    secretBytes.byteOffset,
    secretBytes.byteOffset + secretBytes.byteLength
  ) as ArrayBuffer;
  return crypto.subtle.importKey(
    "raw",
    keyData,
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign", "verify"]
  );
}

/**
 * Ustvari podpisan HMAC-SHA256 žeton seje (združljiv z Edge in Node.js okoljem).
 */
export async function createSessionToken(email: string): Promise<string> {
  const nowSeconds = Math.floor(Date.now() / 1000);
  const payload: SessionPayload = {
    sub: email,
    iat: nowSeconds,
    exp: nowSeconds + SESSION_TTL_SECONDS,
  };
  const payloadJson = JSON.stringify(payload);
  const payloadEncoded = toBase64Url(new TextEncoder().encode(payloadJson));
  const key = await importHmacKey();
  const signatureBuffer = await crypto.subtle.sign(
    "HMAC",
    key,
    new TextEncoder().encode(payloadEncoded)
  );
  const signatureEncoded = toBase64Url(new Uint8Array(signatureBuffer));
  return `${payloadEncoded}.${signatureEncoded}`;
}

export function isLocalAuthDisabled(): boolean {
  return (
    process.env.VERCEL !== "1" &&
    process.env.DISABLE_AUTH?.trim().toLowerCase() === "true"
  );
}

/**
 * Preveri podpis in veljavnost sejnega žetona. Ob napaki vrne null.
 */
export async function verifySessionToken(
  token: string | undefined | null
): Promise<SessionPayload | null> {
  if (isLocalAuthDisabled()) {
    const nowSeconds = Math.floor(Date.now() / 1000);
    return {
      sub: process.env.ADMIN_EMAIL?.trim().toLowerCase() || "lokalno@inpro22.si",
      iat: nowSeconds,
      exp: nowSeconds + SESSION_TTL_SECONDS,
    };
  }
  if (!token || typeof token !== "string") return null;
  const parts = token.split(".");
  if (parts.length !== 2) return null;
  const [payloadEncoded, signatureEncoded] = parts;
  if (!payloadEncoded || !signatureEncoded) return null;

  try {
    const key = await importHmacKey();
    const signatureBytes = fromBase64Url(signatureEncoded);
    const sigBuffer = signatureBytes.buffer.slice(
      signatureBytes.byteOffset,
      signatureBytes.byteOffset + signatureBytes.byteLength
    ) as ArrayBuffer;
    const isValid = await crypto.subtle.verify(
      "HMAC",
      key,
      sigBuffer,
      new TextEncoder().encode(payloadEncoded)
    );
    if (!isValid) return null;

    const payloadBytes = fromBase64Url(payloadEncoded);
    const payload = JSON.parse(
      new TextDecoder().decode(payloadBytes)
    ) as SessionPayload;

    if (
      !payload ||
      typeof payload.sub !== "string" ||
      typeof payload.exp !== "number"
    ) {
      return null;
    }

    const nowSeconds = Math.floor(Date.now() / 1000);
    if (payload.exp <= nowSeconds) {
      return null;
    }

    return payload;
  } catch {
    return null;
  }
}

export function isSecureRequest(request?: Request): boolean {
  if (process.env.VERCEL === "1") {
    return true;
  }
  if (request) {
    const forwardedProto = request.headers.get("x-forwarded-proto");
    if (forwardedProto) {
      return forwardedProto.split(",")[0]?.trim().toLowerCase() === "https";
    }
    try {
      return new URL(request.url).protocol === "https:";
    } catch {
      // Padec na preverjanje okolja
    }
  }
  return (
    process.env.NODE_ENV === "production" || process.env.VERCEL === "1"
  );
}

export function buildSessionCookieOptions(
  maxAge = SESSION_TTL_SECONDS,
  request?: Request
) {
  return {
    httpOnly: true,
    secure: isSecureRequest(request),
    sameSite: "lax" as const,
    path: "/",
    maxAge,
  };
}
