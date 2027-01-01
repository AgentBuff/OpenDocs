export interface CoreJwtClaims {
  iss?: string;
  sub?: string;
  exp?: number;
  iat?: number;
  nbf?: number;
  nonce?: string;
  preferred_username?: string;
  username?: string;
  name?: string;
  email?: string;
  tid?: string;
  tcode?: string;
  ttype?: string;
  oid?: string;
  apps?: string[];
  roles?: string[];
  [key: string]: unknown;
}

function decodeBase64UrlToJson<T>(segment: string): T | null {
  try {
    const base64 = segment.replace(/-/g, "+").replace(/_/g, "/");
    const padLength = (4 - (base64.length % 4)) % 4;
    const padded = base64 + "=".repeat(padLength);
    const binary = atob(padded);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    const text = new TextDecoder("utf-8").decode(bytes);
    return JSON.parse(text) as T;
  } catch {
    return null;
  }
}

export function decodeJwtPayload<T extends Record<string, unknown> = CoreJwtClaims>(
  token: string | null | undefined,
): T | null {
  if (!token) return null;
  const parts = token.split(".");
  if (parts.length < 2) return null;
  return decodeBase64UrlToJson<T>(parts[1]);
}

export function tokenDeadline(token: string | null | undefined): number {
  const exp = decodeJwtPayload(token)?.exp;
  if (typeof exp !== "number" || !Number.isSafeInteger(exp * 1000) || exp <= 0) return 0;
  return exp * 1000;
}

export function isTokenExpired(token: string | null | undefined, skewSeconds = 15): boolean {
  return tokenDeadline(token) <= Date.now() + skewSeconds * 1000;
}
