import {
  defaultAuthConfig,
  getPostLogoutRedirectUri,
  getRedirectUri,
  type OidcPublicConfig,
} from "./config.js";
import { getOfficeBasePath, prefixOfficeApiUrl } from "../runtime/officeBase.js";
import { decodeJwtPayload } from "./jwt.js";
import {
  generateCodeChallenge,
  generateCodeVerifier,
  generateNonce,
  generateState,
} from "./pkce.js";
import {
  clearLoggedOutFlag,
  clearPkceTransaction,
  clearTokenSet,
  loadPkceTransaction,
  loadTokenSet,
  markLoggedOut,
  saveActorSnapshot,
  savePkceTransaction,
  saveTokenSet,
  type AuthenticatedActor,
  type OidcTokenSet,
} from "./storage.js";

interface OAuthTokenResponse {
  access_token?: string;
  id_token?: string;
  token_type?: string;
  expires_in?: number;
  scope?: string;
  error?: string;
  error_description?: string;
}

export interface CallbackCompleteResult {
  tokens: OidcTokenSet;
  returnTo: string;
}

export type VerifyActorResult =
  | { ok: true; actor: AuthenticatedActor }
  | { ok: false; status: number; message: string };

const inflightCallbacks = new Map<string, Promise<CallbackCompleteResult>>();

export function sanitizeReturnTo(value: string | null | undefined): string {
  const home = getOfficeBasePath() || "/";
  if (!value || !value.startsWith("/") || value.startsWith("//")) return home;
  const base = getOfficeBasePath();
  if (
    value.startsWith("/oauth/callback") ||
    value.startsWith("/login") ||
    (base && (value.startsWith(`${base}/oauth/callback`) || value.startsWith(`${base}/login`)))
  ) {
    return home;
  }
  return value;
}

export function buildAuthorizeUrl(
  config: OidcPublicConfig,
  params: {
    codeChallenge: string;
    state: string;
    nonce: string;
    redirectUri?: string;
    prompt?: string;
  },
): string {
  const query = new URLSearchParams({
    response_type: "code",
    client_id: config.clientId,
    redirect_uri: params.redirectUri ?? getRedirectUri(),
    scope: config.scope,
    code_challenge: params.codeChallenge,
    code_challenge_method: "S256",
    state: params.state,
    nonce: params.nonce,
  });
  if (params.prompt) query.set("prompt", params.prompt);
  return `${config.issuer}/oauth2/authorize?${query.toString()}`;
}

export async function startOidcLogin(options?: {
  config?: OidcPublicConfig;
  returnTo?: string;
  prompt?: string;
}): Promise<void> {
  const config = options?.config ?? defaultAuthConfig();
  clearLoggedOutFlag();

  const codeVerifier = generateCodeVerifier();
  const codeChallenge = await generateCodeChallenge(codeVerifier);
  const state = generateState();
  const nonce = generateNonce();
  const returnTo = sanitizeReturnTo(options?.returnTo);

  savePkceTransaction({
    state,
    nonce,
    codeVerifier,
    returnTo,
    createdAt: Date.now(),
  });

  const url = buildAuthorizeUrl(config, {
    codeChallenge,
    state,
    nonce,
    prompt: options?.prompt,
  });
  window.location.assign(url);
}

async function exchangeAuthorizationCode(
  code: string,
  state: string | null,
  config: OidcPublicConfig,
): Promise<CallbackCompleteResult> {
  const tx = loadPkceTransaction();
  if (!tx) {
    throw new Error("登录状态已失效，请重新登录。");
  }
  if (!state || state !== tx.state) {
    clearPkceTransaction();
    throw new Error("登录 state 校验失败，请重新登录。");
  }

  const body = new URLSearchParams({
    grant_type: "authorization_code",
    client_id: config.clientId,
    code,
    redirect_uri: getRedirectUri(),
    code_verifier: tx.codeVerifier,
  });

  const response = await fetch(`${config.issuer}/oauth2/token`, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
      Accept: "application/json",
    },
    body: body.toString(),
  });

  const payload = (await response.json().catch(() => null)) as OAuthTokenResponse | null;
  // A peer logout or a newer login may have invalidated this exchange.
  // Do not publish old tokens or clear the replacement transaction.
  if (loadPkceTransaction()?.state !== tx.state) {
    throw new Error("登录状态已更改，请重新登录。");
  }
  if (!response.ok || !payload?.access_token) {
    clearPkceTransaction();
    const detail =
      payload?.error_description || payload?.error || `令牌端点返回 HTTP ${response.status}`;
    throw new Error(`授权码换取令牌失败：${detail}`);
  }

  if (payload.id_token) {
    const idClaims = decodeJwtPayload(payload.id_token);
    if (idClaims?.nonce && idClaims.nonce !== tx.nonce) {
      clearPkceTransaction();
      throw new Error("登录校验失败，请重新登录。");
    }
  }

  const now = Date.now();
  const accessClaims = decodeJwtPayload(payload.access_token);
  const expiresAt = accessClaims?.exp
    ? accessClaims.exp * 1000
    : payload.expires_in
      ? now + payload.expires_in * 1000
      : undefined;

  const tokens: OidcTokenSet = {
    accessToken: payload.access_token,
    idToken: payload.id_token,
    tokenType: payload.token_type || "Bearer",
    scope: payload.scope,
    expiresIn: payload.expires_in,
    obtainedAt: now,
    expiresAt,
  };

  saveTokenSet(tokens);
  clearPkceTransaction();
  return { tokens, returnTo: sanitizeReturnTo(tx.returnTo) };
}

/**
 * Handles `/oauth/callback?code=...&state=...` with StrictMode-safe in-flight deduplication
 * keyed by authorization `code` so single-use codes are never exchanged twice.
 */
export function completeOidcCallback(
  search: string,
  config: OidcPublicConfig = defaultAuthConfig(),
): Promise<CallbackCompleteResult> {
  const params = new URLSearchParams(search);
  const error = params.get("error");
  if (error) {
    const desc = params.get("error_description");
    clearPkceTransaction();
    return Promise.reject(new Error(desc ? `${error}: ${desc}` : `认证中心拒绝授权：${error}`));
  }

  const code = params.get("code");
  const state = params.get("state");
  if (!code) {
    return Promise.reject(new Error("缺少授权回调参数，请重新登录。"));
  }

  const existing = inflightCallbacks.get(code);
  if (existing) return existing;

  const promise = exchangeAuthorizationCode(code, state, config).finally(() => {
    window.setTimeout(() => inflightCallbacks.delete(code), 30_000);
  });
  inflightCallbacks.set(code, promise);
  return promise;
}

export async function verifyActorWithServer(accessToken?: string): Promise<VerifyActorResult> {
  const token = accessToken ?? loadTokenSet()?.accessToken;
  if (!token) {
    return { ok: false, status: 401, message: "尚未登录" };
  }
  const response = await fetch(prefixOfficeApiUrl("/api/auth/me"), {
    method: "GET",
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
    },
    cache: "no-store",
  });
  if (!response.ok) {
    const body = (await response.json().catch(() => null)) as { error?: string } | null;
    return {
      ok: false,
      status: response.status,
      message:
        body?.error ||
        (response.status === 403
          ? "当前租户尚未开通 AgentBuff Office 应用权限"
          : `身份校验失败（HTTP ${response.status}）`),
    };
  }
  const actor = (await response.json()) as AuthenticatedActor;
  if (!actor || typeof actor.userId !== "string" || !actor.userId) {
    return { ok: false, status: 500, message: "服务端返回了无效的用户身份信息" };
  }
  // A request from another tab may have completed a login in the meantime.
  if (loadTokenSet()?.accessToken === token) saveActorSnapshot(actor);
  return { ok: true, actor };
}

export function buildLogoutUrl(
  config: OidcPublicConfig,
  idTokenHint?: string | null,
  postLogoutRedirectUri = getPostLogoutRedirectUri(),
): string {
  if (!idTokenHint) return postLogoutRedirectUri;
  const params = new URLSearchParams({
    id_token_hint: idTokenHint,
    post_logout_redirect_uri: postLogoutRedirectUri,
  });
  return `${config.issuer}/connect/logout?${params.toString()}`;
}

export function startOidcLogout(
  config: OidcPublicConfig = defaultAuthConfig(),
  idTokenHint?: string | null,
): void {
  const hint = idTokenHint ?? loadTokenSet()?.idToken;
  clearTokenSet();
  clearPkceTransaction();
  markLoggedOut();
  window.location.assign(buildLogoutUrl(config, hint));
}

export function resetInflightCallbacksForTest(): void {
  inflightCallbacks.clear();
}
