const MUTATION_METHODS = new Set(["POST", "PATCH", "PUT", "DELETE"]);

function normalizeHost(value: string | null | undefined): string {
  return (value ?? "").split(",")[0]?.trim().toLowerCase() ?? "";
}

export function isMutationMethod(method: string): boolean {
  return MUTATION_METHODS.has(method.toUpperCase());
}

/**
 * CSRF zaščita: mutacije sprejmemo samo z istega izvora.
 * Zaupanja vreden gostitelj je izključno Host / nextUrl.host.
 * Odjemalčev X-Forwarded-Host se ne uporablja, ker ga je mogoče ponarediti.
 */
export function isSameOriginMutationRequest(request: {
  method: string;
  headers: Headers;
  nextUrl?: { host: string };
  cookies?: { has: (name: string) => boolean };
  sessionCookieName?: string;
}): boolean {
  if (!isMutationMethod(request.method)) {
    return true;
  }

  const urlHost = normalizeHost(request.nextUrl?.host);
  const hostHeader = normalizeHost(request.headers.get("host"));
  const canonicalHost = urlHost || hostHeader;
  if (!canonicalHost) {
    return false;
  }

  if (hostHeader && urlHost && hostHeader !== urlHost) {
    return false;
  }

  // X-Forwarded-Host se namerno ne doda na seznam dovoljenih gostiteljev,
  // ker ga odjemalec lahko ponaredi in s tem obide CSRF preverjanje.
  const allowedHosts = new Set<string>([canonicalHost]);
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

  const sessionCookieName = request.sessionCookieName;
  if (
    !secFetchSite &&
    sessionCookieName &&
    request.cookies?.has(sessionCookieName)
  ) {
    return false;
  }

  return true;
}
