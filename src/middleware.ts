import { NextRequest, NextResponse } from "next/server";
import {
  isMutationMethod,
  isSameOriginMutationRequest,
} from "@/lib/security/request-origin";
import {
  SESSION_COOKIE_NAME,
  verifySessionToken,
} from "@/lib/security/session";

const PUBLIC_PATHS = new Set([
  "/login",
  "/api/auth/login",
  "/api/auth/mode",
  "/api/login",
]);

function isStaticAsset(pathname: string): boolean {
  return (
    pathname.startsWith("/_next/") ||
    pathname === "/favicon.ico" ||
    pathname === "/pdf.worker.min.mjs" ||
    pathname === "/manifest.json" ||
    pathname.startsWith("/icons/")
  );
}

export async function middleware(request: NextRequest) {
  const { pathname } = request.nextUrl;

  if (isStaticAsset(pathname)) {
    return NextResponse.next();
  }

  if (
    pathname.startsWith("/api/") &&
    isMutationMethod(request.method) &&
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
  const isAuthenticated = session !== null;

  if (PUBLIC_PATHS.has(pathname)) {
    if (isAuthenticated && pathname === "/login") {
      return NextResponse.redirect(new URL("/dashboard", request.url));
    }
    return NextResponse.next();
  }

  if (pathname.startsWith("/api/")) {
    if (!isAuthenticated) {
      return NextResponse.json(
        { error: "Nepooblaščen dostop. Prosimo, prijavite se." },
        { status: 401 }
      );
    }
    return NextResponse.next();
  }

  if (!isAuthenticated) {
    const loginUrl = new URL("/login", request.url);
    if (pathname !== "/" && pathname.startsWith("/")) {
      loginUrl.searchParams.set("redirect", pathname);
    }
    return NextResponse.redirect(loginUrl);
  }

  if (pathname === "/") {
    return NextResponse.redirect(new URL("/dashboard", request.url));
  }

  return NextResponse.next();
}

export const config = {
  matcher: ["/((?!_next/static|_next/image|favicon.ico).*)"],
};
