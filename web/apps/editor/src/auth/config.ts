/// <reference types="vite/client" />
import { getOfficeBasePath, prefixOfficeApiUrl } from "../runtime/officeBase.js";

export interface OidcPublicConfig {
  issuer: string;
  clientId: string;
  scope: string;
  coreConsoleUrl: string;
}

function normalizeOrigin(value: string): string {
  return value.trim().replace(/\/+$/, "");
}

export function defaultAuthConfig(): OidcPublicConfig {
  return {
    issuer: normalizeOrigin(import.meta.env.VITE_CORE_ISSUER || "http://127.0.0.1:18000"),
    clientId: (import.meta.env.VITE_OIDC_CLIENT_ID || "agentbuff-office").trim(),
    scope: "openid profile email directory.read",
    coreConsoleUrl: normalizeOrigin(
      import.meta.env.VITE_CORE_CONSOLE_URL || "http://127.0.0.1:5170",
    ),
  };
}

let cachedConfigPromise: Promise<OidcPublicConfig> | null = null;

export function loadRuntimeAuthConfig(): Promise<OidcPublicConfig> {
  if (cachedConfigPromise) return cachedConfigPromise;
  const fallback = defaultAuthConfig();
  cachedConfigPromise = fetch(prefixOfficeApiUrl("/api/auth/config"), {
    headers: { Accept: "application/json" },
    cache: "no-store",
  })
    .then(async (response) => {
      if (!response.ok) return fallback;
      const body = (await response.json()) as Partial<OidcPublicConfig>;
      return {
        issuer: typeof body.issuer === "string" && body.issuer.trim()
          ? normalizeOrigin(body.issuer)
          : fallback.issuer,
        clientId: typeof body.clientId === "string" && body.clientId.trim()
          ? body.clientId.trim()
          : fallback.clientId,
        scope: typeof body.scope === "string" && body.scope.trim()
          ? body.scope.trim()
          : fallback.scope,
        coreConsoleUrl: typeof body.coreConsoleUrl === "string" && body.coreConsoleUrl.trim()
          ? normalizeOrigin(body.coreConsoleUrl)
          : fallback.coreConsoleUrl,
      };
    })
    .catch(() => fallback);
  return cachedConfigPromise;
}

export function resetRuntimeAuthConfigCache(): void {
  cachedConfigPromise = null;
}

export function getRedirectUri(): string {
  return `${window.location.origin}${getOfficeBasePath()}/oauth/callback`;
}

export function getPostLogoutRedirectUri(): string {
  return `${window.location.origin}${getOfficeBasePath()}/login`;
}
