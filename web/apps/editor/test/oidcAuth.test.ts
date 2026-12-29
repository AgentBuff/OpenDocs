// @vitest-environment jsdom
import React, { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { AUTH_REVOKED_EVENT } from "../src/auth/fetch.js";
import {
  AUTH_EXPIRED_EVENT,
  AuthProvider,
  authFetch,
  buildAuthorizeUrl,
  buildLogoutUrl,
  clearLoggedOutFlag,
  clearPkceTransaction,
  clearTokenSet,
  completeOidcCallback,
  generateCodeChallenge,
  getCurrentAccessToken,
  loadActorSnapshot,
  loadTokenSet,
  markLoggedOut,
  resetInflightCallbacksForTest,
  resetRuntimeAuthConfigCache,
  savePkceTransaction,
  saveTokenSet,
  verifyActorWithServer,
  type OidcPublicConfig,
} from "../src/auth/index.js";

const TEST_CONFIG: OidcPublicConfig = {
  issuer: "http://127.0.0.1:18000",
  clientId: "agentbuff-office",
  scope: "openid profile email directory.read",
  coreConsoleUrl: "http://127.0.0.1:5170",
};

function makeUnsignedJwt(payload: Record<string, unknown>): string {
  const encode = (obj: Record<string, unknown>) =>
    btoa(JSON.stringify(obj)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
  return `${encode({ alg: "RS256", typ: "JWT" })}.${encode(payload)}.test-sig`;
}

describe("AgentBuff Core OIDC Public PKCE auth", () => {
  beforeEach(() => {
    (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    clearTokenSet();
    clearPkceTransaction();
    clearLoggedOutFlag();
    resetInflightCallbacksForTest();
    resetRuntimeAuthConfigCache();
  });

  afterEach(() => {
    vi.restoreAllMocks();
    clearTokenSet();
    clearPkceTransaction();
    clearLoggedOutFlag();
    resetInflightCallbacksForTest();
    resetRuntimeAuthConfigCache();
  });

  it("does not cache a previous tenant when identity requests complete out of order", async () => {
    const tokens = { tokenType: "Bearer", obtainedAt: Date.now() };
    const actor = { userId: "same", displayName: "tester", username: "same", roles: [], apps: ["office"] };
    saveTokenSet({ ...tokens, accessToken: "a" });
    let finish!: (response: Response) => void;
    vi.spyOn(globalThis, "fetch")
      .mockImplementationOnce(() => new Promise(resolve => { finish = resolve; }))
      .mockResolvedValueOnce(Response.json({ ...actor, tenantId: "b" }));
    const previous = verifyActorWithServer();
    saveTokenSet({ ...tokens, accessToken: "b" });
    await verifyActorWithServer();
    finish(Response.json({ ...actor, tenantId: "a" }));
    await previous;
    expect(loadActorSnapshot()?.tenantId).toBe("b");
  });

  it("computes RFC 7636 Appendix B S256 code challenge accurately", async () => {
    // Official RFC 7636 Appendix B test vector:
    const verifier = "dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk";
    const challenge = await generateCodeChallenge(verifier);
    expect(challenge).toBe("E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM");
  });

  it("builds standard OAuth 2.1 Public PKCE authorize and RP-Initiated Logout URLs", () => {
    const authUrl = new URL(
      buildAuthorizeUrl(TEST_CONFIG, {
        codeChallenge: "challenge-123",
        state: "state-abc",
        nonce: "nonce-xyz",
        redirectUri: "http://127.0.0.1:5174/oauth/callback",
      }),
    );
    expect(authUrl.origin).toBe("http://127.0.0.1:18000");
    expect(authUrl.pathname).toBe("/oauth2/authorize");
    expect(authUrl.searchParams.get("response_type")).toBe("code");
    expect(authUrl.searchParams.get("client_id")).toBe("agentbuff-office");
    expect(authUrl.searchParams.get("code_challenge")).toBe("challenge-123");
    expect(authUrl.searchParams.get("code_challenge_method")).toBe("S256");
    expect(authUrl.searchParams.get("state")).toBe("state-abc");
    expect(authUrl.searchParams.get("nonce")).toBe("nonce-xyz");
    expect(authUrl.searchParams.get("scope")).toBe("openid profile email directory.read");

    const logoutUrl = new URL(
      buildLogoutUrl(TEST_CONFIG, "id-token-hint-value", "http://127.0.0.1:5174/login"),
    );
    expect(logoutUrl.origin).toBe("http://127.0.0.1:18000");
    expect(logoutUrl.pathname).toBe("/connect/logout");
    expect(logoutUrl.searchParams.get("id_token_hint")).toBe("id-token-hint-value");
    expect(logoutUrl.searchParams.get("post_logout_redirect_uri")).toBe(
      "http://127.0.0.1:5174/login",
    );
  });

  it("does not let a late code exchange restore a cleared session", async () => {
    savePkceTransaction({
      state: "before-logout", nonce: "pending", returnTo: "/", createdAt: Date.now(),
      codeVerifier: "verifier-secret-0123456789abcdefghijklmnopqrstuvwxyz",
    });
    let finish!: (r: Response) => void;
    vi.spyOn(globalThis, "fetch").mockImplementationOnce(
      () => new Promise<Response>(resolve => { finish = resolve; }),
    );
    const exchange = completeOidcCallback("?code=pending&state=before-logout", TEST_CONFIG);
    clearPkceTransaction();
    finish(Response.json({ access_token: "expired-session", token_type: "Bearer" }));
    await expect(exchange).rejects.toThrow("登录状态已更改");
    expect(loadTokenSet()).toBeNull();
  });

  it("deduplicates concurrent /oauth/callback exchanges (React StrictMode safe) and validates state/nonce", async () => {
    const accessToken = makeUnsignedJwt({
      sub: "1",
      preferred_username: "admin",
      tid: "2",
      tcode: "agentbuff",
      apps: ["office"],
      exp: Math.floor(Date.now() / 1000) + 3600,
    });
    const idToken = makeUnsignedJwt({
      sub: "1",
      nonce: "nonce-ok",
      exp: Math.floor(Date.now() / 1000) + 3600,
    });

    savePkceTransaction({
      state: "state-ok",
      nonce: "nonce-ok",
      codeVerifier: "verifier-secret-0123456789abcdefghijklmnopqrstuvwxyz",
      returnTo: "/?doc=doc-1",
      createdAt: Date.now(),
    });

    const fetchMock = vi.spyOn(globalThis, "fetch").mockResolvedValue(
      new Response(
        JSON.stringify({
          access_token: accessToken,
          id_token: idToken,
          token_type: "Bearer",
          expires_in: 3600,
        }),
        { status: 200, headers: { "Content-Type": "application/json" } },
      ),
    );

    const [first, second] = await Promise.all([
      completeOidcCallback("?code=single-use-code&state=state-ok", TEST_CONFIG),
      completeOidcCallback("?code=single-use-code&state=state-ok", TEST_CONFIG),
    ]);

    expect(fetchMock).toHaveBeenCalledTimes(1);
    const [url, init] = fetchMock.mock.calls[0];
    expect(url).toBe("http://127.0.0.1:18000/oauth2/token");
    expect(init?.method).toBe("POST");
    const body = new URLSearchParams(String(init?.body));
    expect(body.get("grant_type")).toBe("authorization_code");
    expect(body.get("client_id")).toBe("agentbuff-office");
    expect(body.get("code")).toBe("single-use-code");
    expect(body.get("code_verifier")).toBe("verifier-secret-0123456789abcdefghijklmnopqrstuvwxyz");
    expect(body.has("client_secret")).toBe(false);

    expect(first.returnTo).toBe("/?doc=doc-1");
    expect(second.tokens.accessToken).toBe(accessToken);
    expect(loadTokenSet()?.accessToken).toBe(accessToken);
  });

  it("rejects OAuth callback with mismatched state without hitting the token endpoint", async () => {
    savePkceTransaction({
      state: "expected-state",
      nonce: "n1",
      codeVerifier: "v1",
      returnTo: "/",
      createdAt: Date.now(),
    });
    const fetchMock = vi.spyOn(globalThis, "fetch");
    await expect(
      completeOidcCallback("?code=abc&state=wrong-state", TEST_CONFIG),
    ).rejects.toThrow(/state/i);
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("only clears the current account on an explicit Core revocation", async () => {
    const login = (accessToken: string) => saveTokenSet({ accessToken, tokenType: "Bearer", obtainedAt: Date.now() });
    const denied = (code: string) => Response.json({ code }, { status: 403 });
    const request = vi.spyOn(globalThis, "fetch");
    const revoked = vi.fn();
    window.addEventListener(AUTH_REVOKED_EVENT, revoked);
    try {
      login("first");
      request.mockResolvedValueOnce(denied("forbidden"));
      expect((await authFetch("/api/artifacts")).status).toBe(403);
      expect(getCurrentAccessToken()).toBe("first");
      request.mockResolvedValueOnce(denied("core_access_revoked"));
      const previous = authFetch("/api/artifacts");
      login("second");
      await previous;
      expect(getCurrentAccessToken()).toBe("second");
      expect(revoked).not.toHaveBeenCalled();
      request.mockResolvedValueOnce(denied("core_access_revoked"));
      const response = await authFetch("/api/artifacts");
      expect(await response.json()).toEqual({ code: "core_access_revoked" });
      expect(getCurrentAccessToken()).toBeNull();
      expect(revoked).toHaveBeenCalledOnce();
    } finally {
      window.removeEventListener(AUTH_REVOKED_EVENT, revoked);
    }
  });

  it("attaches Authorization Bearer header on /api/** requests and clears token on 401", async () => {
    saveTokenSet({
      accessToken: "rs256.jwt.token",
      tokenType: "Bearer",
      obtainedAt: Date.now(),
    });

    const fetchMock = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(
      new Response(JSON.stringify({ artifacts: [] }), {
        status: 200,
        headers: { "Content-Type": "application/json" },
      }),
    );

    const okResponse = await authFetch("/api/artifacts");
    expect(okResponse.status).toBe(200);
    const sentHeaders = new Headers(fetchMock.mock.calls[0][1]?.headers);
    expect(sentHeaders.get("Authorization")).toBe("Bearer rs256.jwt.token");

    // 401 triggers auth-expired event and clears stored token.
    const expiredEvents: Event[] = [];
    const listener = (e: Event) => expiredEvents.push(e);
    window.addEventListener(AUTH_EXPIRED_EVENT, listener);
    fetchMock.mockResolvedValueOnce(
      new Response(JSON.stringify({ error: "未认证", code: "unauthorized" }), {
        status: 401,
        headers: { "Content-Type": "application/json" },
      }),
    );
    try {
      const unauth = await authFetch("/api/artifacts");
      expect(unauth.status).toBe(401);
      expect(expiredEvents).toHaveLength(1);
      expect(getCurrentAccessToken()).toBeNull();
    } finally {
      window.removeEventListener(AUTH_EXPIRED_EVENT, listener);
    }
  });

  it("auto-redirects unauthenticated visitors straight to unified login without showing a splash card", async () => {
    const assignMock = vi.fn();
    const originalLocation = window.location;
    Object.defineProperty(window, "location", {
      configurable: true,
      value: {
        ...originalLocation,
        origin: "http://127.0.0.1:5174",
        pathname: "/",
        search: "",
        assign: assignMock,
      },
    });
    vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(Response.json(TEST_CONFIG));

    const container = document.createElement("div");
    document.body.appendChild(container);
    const root = createRoot(container);
    try {
      await act(async () => {
        root.render(React.createElement(AuthProvider, null, React.createElement("div", null, "app")));
      });
      await vi.waitFor(() => {
        expect(assignMock).toHaveBeenCalledTimes(1);
      });
      const redirected = new URL(String(assignMock.mock.calls[0][0]));
      expect(redirected.origin).toBe("http://127.0.0.1:18000");
      expect(redirected.pathname).toBe("/oauth2/authorize");
      expect(redirected.searchParams.get("client_id")).toBe("agentbuff-office");
      expect(redirected.searchParams.get("code_challenge_method")).toBe("S256");
      expect(container.querySelector('[data-testid="sso-login-button"]')).toBeNull();
    } finally {
      await act(async () => {
        root.unmount();
      });
      container.remove();
      Object.defineProperty(window, "location", {
        configurable: true,
        value: originalLocation,
      });
    }
  });

  it("renders a minimal clean card without protocol jargon or sibling system names after explicit logout", async () => {
    markLoggedOut();
    const assignMock = vi.fn();
    const originalLocation = window.location;
    Object.defineProperty(window, "location", {
      configurable: true,
      value: {
        ...originalLocation,
        origin: "http://127.0.0.1:5174",
        pathname: "/login",
        search: "",
        assign: assignMock,
      },
    });
    vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(Response.json(TEST_CONFIG));

    const container = document.createElement("div");
    document.body.appendChild(container);
    const root = createRoot(container);
    try {
      await act(async () => {
        root.render(React.createElement(AuthProvider, null, React.createElement("div", null, "app")));
      });
      await vi.waitFor(() => {
        expect(container.querySelector('[data-testid="sso-login-button"]')).not.toBeNull();
      });
      expect(assignMock).not.toHaveBeenCalled();
      const text = container.textContent ?? "";
      expect(text).toContain("AgentBuff Office");
      expect(text).toContain("已退出登录");
      expect(text).toContain("重新登录");
      expect(text).not.toMatch(/OIDC|PKCE|RS256|Issuer|Client:|Studio|Kiln|Frame|Gitea/i);
    } finally {
      await act(async () => {
        root.unmount();
      });
      container.remove();
      Object.defineProperty(window, "location", {
        configurable: true,
        value: originalLocation,
      });
    }
  });
});
