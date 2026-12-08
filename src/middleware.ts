import { NextRequest, NextResponse } from "next/server";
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

const MUTATION_METHODS = new Set(["POST", "PATCH", "PUT", "DELETE"]);

function isSameOriginMutationRequest(request: NextRequest): boolean {
  if (!MUTATION_METHODS.has(request.method.toUpperCase())) {
    return true;
  }

  const allowedHosts = new Set<string>();
  const forwardedHost = request.headers.get("x-forwarded-host")?.split(",")[0]?.trim().toLowerCase();
  const hostHeader = request.headers.get("host")?.trim().toLowerCase();
  const urlHost = request.nextUrl.host.trim().toLowerCase();

  if (forwardedHost) allowedHosts.add(forwardedHost);
  if (hostHeader) allowedHosts.add(hostHeader);
  if (urlHost) allowedHosts.add(urlHost);

  const secFetchSite = request.headers.get("sec-fetch-site")?.trim().toLowerCase();
  if (secFetchSite && secFetchSite !== "same-origin" && secFetchSite !== "none") {
    return false;
  }

  const originHeader = request.headers.get("origin")?.trim();
  if (originHeader) {
    try {
      const originHost = new URL(originHeader).host.toLowerCase();
      return allowedHosts.has(originHost);
    } catch {
      return false;
    }
  }

  const refererHeader = request.headers.get("referer")?.trim();
  if (refererHeader) {
    try {
      const refererHost = new URL(refererHeader).host.toLowerCase();
      return allowedHosts.has(refererHost);
    } catch {
      return false;
    }
  }

  if (!secFetchSite && request.cookies.has(SESSION_COOKIE_NAME)) {
    return false;
  }

  return true;
}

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
    MUTATION_METHODS.has(request.method.toUpperCase()) &&
    !isSameOriginMutationRequest(request)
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
