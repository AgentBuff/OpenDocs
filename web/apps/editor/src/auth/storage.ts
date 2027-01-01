import { decodeJwtPayload } from "./jwt.js";

export interface OidcTokenSet {
  accessToken: string;
  idToken?: string;
  tokenType: string;
  scope?: string;
  expiresIn?: number;
  obtainedAt: number;
  expiresAt?: number;
}

export interface PkceTransaction {
  state: string;
  nonce: string;
  codeVerifier: string;
  returnTo: string;
  createdAt: number;
}

export interface AuthenticatedActor {
  userId: string;
  username: string;
  displayName: string;
  email?: string;
  tenantId?: string;
  tenantCode?: string;
  tenantType?: string;
  orgId?: string;
  apps: string[];
  roles: string[];
}

const TOKEN_STORAGE_KEY = "agentbuff.office.oidc.tokens.v1";
const ACTOR_STORAGE_KEY = "agentbuff.office.oidc.actor.v1";
const PKCE_STORAGE_KEY = "agentbuff.office.oidc.pkce.v1";
const EXPIRED_KEY = "agentbuff.office.oidc.expired.v1";
const LOGGED_OUT_KEY = "agentbuff.office.oidc.logged_out.v1";
const PKCE_MAX_AGE_MS = 10 * 60 * 1000;

export function saveTokenSet(tokens: OidcTokenSet): void {
  try {
    window.localStorage.setItem(TOKEN_STORAGE_KEY, JSON.stringify(tokens));
    window.sessionStorage.removeItem(LOGGED_OUT_KEY);
    window.sessionStorage.removeItem(EXPIRED_KEY);
  } catch {
    // Ignore restricted storage environments.
  }
}

export function loadTokenSet(): OidcTokenSet | null {
  try {
    const raw = window.localStorage.getItem(TOKEN_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<OidcTokenSet>;
    if (typeof parsed?.accessToken !== "string" || !parsed.accessToken) return null;
    return {
      accessToken: parsed.accessToken,
      idToken: typeof parsed.idToken === "string" ? parsed.idToken : undefined,
      tokenType: typeof parsed.tokenType === "string" ? parsed.tokenType : "Bearer",
      scope: typeof parsed.scope === "string" ? parsed.scope : undefined,
      expiresIn: typeof parsed.expiresIn === "number" ? parsed.expiresIn : undefined,
      obtainedAt: typeof parsed.obtainedAt === "number" ? parsed.obtainedAt : Date.now(),
      expiresAt: typeof parsed.expiresAt === "number" ? parsed.expiresAt : undefined,
    };
  } catch {
    return null;
  }
}

export function clearTokenSet(): void {
  try {
    window.localStorage.removeItem(TOKEN_STORAGE_KEY);
    window.localStorage.removeItem(ACTOR_STORAGE_KEY);
  } catch {
    // Ignore restricted storage environments.
  }
}

export function saveActorSnapshot(actor: AuthenticatedActor): void {
  try {
    window.localStorage.setItem(ACTOR_STORAGE_KEY, JSON.stringify(actor));
  } catch {
    // Ignore restricted storage environments.
  }
}

export function loadActorSnapshot(): AuthenticatedActor | null {
  try {
    const raw = window.localStorage.getItem(ACTOR_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<AuthenticatedActor>;
    if (typeof parsed?.userId !== "string" || !parsed.userId) return null;
    return {
      userId: parsed.userId,
      username: typeof parsed.username === "string" ? parsed.username : parsed.userId,
      displayName: typeof parsed.displayName === "string" ? parsed.displayName : parsed.userId,
      email: typeof parsed.email === "string" ? parsed.email : undefined,
      tenantId: typeof parsed.tenantId === "string" ? parsed.tenantId : undefined,
      tenantCode: typeof parsed.tenantCode === "string" ? parsed.tenantCode : undefined,
      tenantType: typeof parsed.tenantType === "string" ? parsed.tenantType : undefined,
      orgId: typeof parsed.orgId === "string" ? parsed.orgId : undefined,
      apps: Array.isArray(parsed.apps) ? parsed.apps.filter((v): v is string => typeof v === "string") : [],
      roles: Array.isArray(parsed.roles) ? parsed.roles.filter((v): v is string => typeof v === "string") : [],
    };
  } catch {
    return null;
  }
}

export function getCurrentAccessToken(): string | null {
  return loadTokenSet()?.accessToken ?? null;
}

export function getCurrentActorId(): string {
  const cached = loadActorSnapshot();
  if (cached?.userId) return cached.userId;
  const sub = decodeJwtPayload(getCurrentAccessToken())?.sub;
  return typeof sub === "string" && sub.trim() ? sub.trim() : "anonymous";
}

export function savePkceTransaction(tx: PkceTransaction): void {
  try {
    window.sessionStorage.setItem(PKCE_STORAGE_KEY, JSON.stringify(tx));
  } catch {
    // Ignore restricted storage environments.
  }
}

export function loadPkceTransaction(): PkceTransaction | null {
  try {
    const raw = window.sessionStorage.getItem(PKCE_STORAGE_KEY);
    if (!raw) return null;
    const tx = JSON.parse(raw) as Partial<PkceTransaction>;
    if (
      typeof tx?.state !== "string" ||
      typeof tx?.nonce !== "string" ||
      typeof tx?.codeVerifier !== "string" ||
      typeof tx?.createdAt !== "number"
    ) {
      return null;
    }
    if (Date.now() - tx.createdAt > PKCE_MAX_AGE_MS) {
      clearPkceTransaction();
      return null;
    }
    return {
      state: tx.state,
      nonce: tx.nonce,
      codeVerifier: tx.codeVerifier,
      returnTo: typeof tx.returnTo === "string" && tx.returnTo.startsWith("/") ? tx.returnTo : "/",
      createdAt: tx.createdAt,
    };
  } catch {
    return null;
  }
}

export function clearPkceTransaction(): void {
  try {
    window.sessionStorage.removeItem(PKCE_STORAGE_KEY);
  } catch {
    // Ignore restricted storage environments.
  }
}

// Keep the reason for the lock across offline refreshes, without the token,
// account or file name. Explicit sign-out and a new login supersede it.
export function markSessionExpired(): void {
  clearTokenSet();
  try { window.sessionStorage.setItem(EXPIRED_KEY, "1"); } catch { /* The current screen stays locked. */ }
}

export function wasSessionExpired(): boolean {
  try { return window.sessionStorage.getItem(EXPIRED_KEY) === "1"; } catch { return false; }
}

export function markLoggedOut(): void {
  try {
    window.sessionStorage.removeItem(EXPIRED_KEY);
    window.sessionStorage.setItem(LOGGED_OUT_KEY, "1");
  } catch {
    // Ignore restricted storage environments.
  }
}

export function clearLoggedOutFlag(): void {
  try {
    window.sessionStorage.removeItem(LOGGED_OUT_KEY);
  } catch {
    // Ignore restricted storage environments.
  }
}

export function wasExplicitlyLoggedOut(): boolean {
  try {
    return window.sessionStorage.getItem(LOGGED_OUT_KEY) === "1";
  } catch {
    return false;
  }
}

export const AUTH_STORAGE_TOKEN_KEY = TOKEN_STORAGE_KEY;
