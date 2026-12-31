/**
 * Gateway subpath helpers for AgentBuff Office.
 *
 * Keeps standalone `:5174` untouched (`""` base) while scoping API fetches and
 * OIDC callbacks under `/office` when served through the unified gateway (`:8000/office`).
 */

export function getOfficeBasePath(): string {
  if (typeof window === "undefined") return "";
  const pathname = window.location.pathname || "/";
  return pathname === "/office" || pathname.startsWith("/office/") ? "/office" : "";
}

export function isOfficeGatewaySubpath(): boolean {
  return getOfficeBasePath() === "/office";
}

export function prefixOfficeApiUrl(input: string): string {
  const base = getOfficeBasePath();
  if (!base) return input;
  if (input === "/api" || input.startsWith("/api/")) {
    return `${base}${input}`;
  }
  return input;
}

export function stripOfficeApiPrefix(pathname: string): string {
  if (pathname.startsWith("/office/api/")) {
    return pathname.slice("/office".length);
  }
  if (pathname === "/office/api") {
    return "/api";
  }
  return pathname;
}

export function rewriteOfficeApiInput(input: RequestInfo | URL): RequestInfo | URL {
  const base = getOfficeBasePath();
  if (!base || typeof window === "undefined") return input;

  if (typeof input === "string") {
    return prefixOfficeApiUrl(input);
  }
  if (input instanceof URL) {
    if (input.origin === window.location.origin && (input.pathname === "/api" || input.pathname.startsWith("/api/"))) {
      const next = new URL(input.href);
      next.pathname = `${base}${input.pathname}`;
      return next;
    }
    return input;
  }
  try {
    const parsed = new URL(input.url, window.location.href);
    if (parsed.origin === window.location.origin && (parsed.pathname === "/api" || parsed.pathname.startsWith("/api/"))) {
      parsed.pathname = `${base}${parsed.pathname}`;
      return new Request(parsed.href, input);
    }
  } catch {
    // Keep original request when URL cannot be parsed.
  }
  return input;
}
