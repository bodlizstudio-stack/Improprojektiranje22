import { NextResponse } from "next/server";
import { z } from "zod";
import { verifyAccessCode, verifyPassword } from "@/lib/security/password";
import { checkRateLimit, getClientIp } from "@/lib/security/rate-limit";
import {
  buildSessionCookieOptions,
  createSessionToken,
  SESSION_COOKIE_NAME,
  SESSION_TTL_SECONDS,
} from "@/lib/security/session";

export const runtime = "nodejs";

const LoginSchema = z.object({
  email: z.string().trim().email("Vnesite veljaven e-poštni naslov."),
  password: z.string().min(1, "Vnesite geslo."),
});

const AccessCodeLoginSchema = z.object({
  code: z.string().min(1, "Vnesite dostopno kodo."),
});

export async function POST(request: Request) {
  const clientIp = getClientIp(request);
  const limitResult = checkRateLimit(
    `login:${clientIp}`,
    10,
    15 * 60 * 1000
  );

  if (!limitResult.allowed) {
    return NextResponse.json(
      {
        error: `Preveč neuspešnih poskusov prijave. Poskusite znova čez ${limitResult.retryAfterSeconds} sekund.`,
      },
      {
        status: 429,
        headers: {
          "Retry-After": String(limitResult.retryAfterSeconds),
        },
      }
    );
  }

  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json(
      { error: "Neveljavna oblika zahteve." },
      { status: 400 }
    );
  }

  const configuredAccessCode = process.env.ACCESS_CODE?.trim();

  if (configuredAccessCode) {
    const parsedCode = AccessCodeLoginSchema.safeParse(body);
    if (!parsedCode.success) {
      const firstIssue =
        parsedCode.error.issues[0]?.message ?? "Vnesite dostopno kodo.";
      return NextResponse.json({ error: firstIssue }, { status: 400 });
    }

    if (!verifyAccessCode(parsedCode.data.code, configuredAccessCode)) {
      return NextResponse.json(
        { error: "Napačna dostopna koda." },
        { status: 401 }
      );
    }

    const sessionSubject =
      process.env.ADMIN_EMAIL?.trim().toLowerCase() || "INPRO GROUP";
    const token = await createSessionToken(sessionSubject);
    const response = NextResponse.json({
      ok: true,
      user: { email: sessionSubject },
      authMode: "code" as const,
    });

    response.cookies.set(
      SESSION_COOKIE_NAME,
      token,
      buildSessionCookieOptions(SESSION_TTL_SECONDS, request)
    );

    return response;
  }

  const parsed = LoginSchema.safeParse(body);
  if (!parsed.success) {
    const firstIssue = parsed.error.issues[0]?.message ?? "Neveljavni podatki.";
    return NextResponse.json({ error: firstIssue }, { status: 400 });
  }

  const adminEmail = process.env.ADMIN_EMAIL?.trim().toLowerCase();
  const adminPasswordHash = process.env.ADMIN_PASSWORD_HASH?.trim();

  if (!adminEmail || !adminPasswordHash) {
    return NextResponse.json(
      {
        error:
          "Strežnik nima konfiguriranega skrbniškega računa (ADMIN_EMAIL / ADMIN_PASSWORD_HASH).",
      },
      { status: 500 }
    );
  }

  const emailMatches = parsed.data.email.toLowerCase() === adminEmail;
  const passwordMatches = await verifyPassword(
    parsed.data.password,
    adminPasswordHash
  );

  if (!emailMatches || !passwordMatches) {
    return NextResponse.json(
      { error: "Napačen e-poštni naslov ali geslo." },
      { status: 401 }
    );
  }

  const token = await createSessionToken(adminEmail);
  const response = NextResponse.json({
    ok: true,
    user: { email: adminEmail },
  });

  response.cookies.set(
    SESSION_COOKIE_NAME,
    token,
    buildSessionCookieOptions(SESSION_TTL_SECONDS, request)
  );

  return response;
}
