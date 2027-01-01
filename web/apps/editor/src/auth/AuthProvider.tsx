import { ExpiredSession } from "./ExpiredSession.js";
import { watchSessionDeadline } from "./sessionDeadline.js";
import { bindAccountStorage } from "./accountStorage.js";
import React, {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { useDismissableLayer } from "@open-office/ui";
import { BrandMark, ChevronDownIcon, SignOutIcon } from "../icons/index.js";
import {
  defaultAuthConfig,
  loadRuntimeAuthConfig,
  resetRuntimeAuthConfigCache,
  type OidcPublicConfig,
} from "./config.js";
import { authFetch, AUTH_EXPIRED_EVENT, AUTH_REVOKED_EVENT } from "./fetch.js";
import { canResumeDraft } from "./offlineOwner.js";
import { isTokenExpired } from "./jwt.js";
import {
  completeOidcCallback,
  sanitizeReturnTo,
  startOidcLogin,
  startOidcLogout,
  verifyActorWithServer,
} from "./oidc.js";
import {
  AUTH_STORAGE_TOKEN_KEY,
  clearLoggedOutFlag,
  clearPkceTransaction,
  clearTokenSet,
  markLoggedOut,
  markSessionExpired,
  wasSessionExpired,
  loadActorSnapshot,
  loadTokenSet,
  wasExplicitlyLoggedOut,
  type AuthenticatedActor,
} from "./storage.js";
import { getOfficeBasePath } from "../runtime/officeBase.js";
import "./auth.css";

export type AuthStatus =
  | "loading"
  | "callback"
  | "offline-owner"
  | "offline-unavailable"
  | "authenticated"
  | "unauthenticated"
  | "expired"
  | "forbidden";

export interface AuthContextValue {
  status: AuthStatus;
  actor: AuthenticatedActor | null;
  config: OidcPublicConfig;
  error: string | null;
  login: (returnTo?: string) => void;
  logout: () => void;
  retry: () => void;
}

const AuthContext = createContext<AuthContextValue | null>(null);

export function useAuth(): AuthContextValue {
  const ctx = useContext(AuthContext);
  if (!ctx) {
    throw new Error("useAuth must be used inside AuthProvider");
  }
  return ctx;
}

export function useOptionalAuth(): AuthContextValue | null {
  return useContext(AuthContext);
}

export function formatTenantLabel(actor: AuthenticatedActor): string {
  if (actor.tenantCode) return actor.tenantCode;
  if (actor.tenantType === "personal") return "个人空间";
  if (actor.tenantId) return `租户 #${actor.tenantId}`;
  return "默认工作区";
}

export function formatTenantTypeBadge(actor: AuthenticatedActor): string {
  if (actor.tenantType === "personal") return "个人";
  if (actor.tenantType === "enterprise") return "企业";
  return "工作区";
}

function isCallbackPathname(): boolean {
  const base = getOfficeBasePath();
  return (
    window.location.pathname === "/oauth/callback" ||
    (base !== "" && window.location.pathname === `${base}/oauth/callback`)
  );
}

function isLoginPathname(): boolean {
  const base = getOfficeBasePath();
  return (
    window.location.pathname === "/login" ||
    (base !== "" && window.location.pathname === `${base}/login`)
  );
}

function appRootPath(): string {
  return getOfficeBasePath() || "/";
}

export function AuthProvider({ children }: { children: React.ReactNode }) {
  const [config, setConfig] = useState<OidcPublicConfig>(() => defaultAuthConfig());
  const [status, setStatus] = useState<AuthStatus>(() =>
    isCallbackPathname() ? "callback" : "loading",
  );
  const [actor, setActor] = useState<AuthenticatedActor | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [redirecting, setRedirecting] = useState(false);
  const [bootstrapSeq, setBootstrapSeq] = useState(0);
  const [offlineAttempt, setOfflineAttempt] = useState(0);
  const reauthInProgress = useRef(false);

  const expire = useCallback(() => {
    markSessionExpired();
    reauthInProgress.current = false;
    setActor(null);
    setRedirecting(false);
    setError(null);
    setStatus("expired");
  }, []);

  const shouldStayOnLoginCard = useCallback(
    () =>
      wasExplicitlyLoggedOut() ||
      new URLSearchParams(window.location.search).has("logout"),
    [],
  );

  const beginAutoLogin = useCallback((runtimeConfig: OidcPublicConfig) => {
    if (reauthInProgress.current) return;
    reauthInProgress.current = true;
    setActor(null);
    setError(null);
    setRedirecting(true);
    setStatus("loading");
    const returnTo = sanitizeReturnTo(
      `${window.location.pathname}${window.location.search}`,
    );
    void startOidcLogin({ config: runtimeConfig, returnTo });
  }, []);

  const login = useCallback(
    (returnTo?: string) => {
      reauthInProgress.current = true;
      setRedirecting(true);
      const target =
        returnTo ??
        sanitizeReturnTo(`${window.location.pathname}${window.location.search}`);
      void startOidcLogin({ config, returnTo: target });
    },
    [config],
  );

  const logout = useCallback(() => {
    reauthInProgress.current = false;
    setRedirecting(false);
    setActor(null);
    setStatus("unauthenticated");
    startOidcLogout(config);
  }, [config]);

  const retry = useCallback(() => {
    reauthInProgress.current = false;
    setRedirecting(false);
    setError(null);
    setStatus(isCallbackPathname() ? "callback" : "loading");
    setBootstrapSeq((n) => n + 1);
  }, []);

  // Bootstrap runtime OIDC config and either complete `/oauth/callback` or validate stored token.
  useEffect(() => {
    let cancelled = false;

    const bootstrap = async () => {
      const runtimeConfig = await loadRuntimeAuthConfig();
      if (cancelled) return;
      setConfig(runtimeConfig);

      if (isCallbackPathname()) {
        setStatus("callback");
        setError(null);
        try {
          const { tokens, returnTo } = await completeOidcCallback(
            window.location.search,
            runtimeConfig,
          );
          if (cancelled) return;

          const verification = await verifyActorWithServer(tokens.accessToken);
          if (cancelled) return;
          if (loadTokenSet()?.accessToken !== tokens.accessToken) {
            throw new Error("登录状态已更改或无法保存，请重新登录。");
          }

          if (!verification.ok) {
            if (verification.status === 403) {
              setActor(null);
              setError(verification.message);
              setStatus("forbidden");
              window.history.replaceState(null, "", appRootPath());
              return;
            }
            clearTokenSet();
            setError(verification.message);
            setStatus("callback");
            return;
          }

          window.history.replaceState(null, "", returnTo);
          if (isTokenExpired(tokens.accessToken)) { expire(); return; }
          bindAccountStorage(verification.actor, tokens.accessToken);
          setActor(verification.actor);
          setError(null);
          setStatus("authenticated");
        } catch (err) {
          if (cancelled) return;
          setActor(null);
          setError(
            err instanceof Error ? err.message : "登录失败，请重新登录。",
          );
          setStatus("callback");
        }
        return;
      }

      const stored = loadTokenSet();
      if (stored && isTokenExpired(stored.accessToken)) { expire(); return; }
      if (!stored && wasSessionExpired() && !shouldStayOnLoginCard()) {
        setStatus("expired");
        return;
      }
      if (!stored) {
        clearTokenSet();
        setActor(null);
        if (shouldStayOnLoginCard()) {
          setStatus("unauthenticated");
        } else {
          beginAutoLogin(runtimeConfig);
        }
        return;
      }

      try {
        const verification = await verifyActorWithServer(stored.accessToken);
        if (cancelled || loadTokenSet()?.accessToken !== stored.accessToken) return;
        if (isTokenExpired(stored.accessToken, 0)) { expire(); return; }
        if (verification.ok) {
          if (isLoginPathname()) {
            window.history.replaceState(null, "", appRootPath());
          }
          reauthInProgress.current = false;
          setRedirecting(false);
          bindAccountStorage(verification.actor, stored.accessToken);
          setActor(verification.actor);
          setError(null);
          setStatus("authenticated");
        } else if (verification.status === 403) {
          setActor(null);
          setError(verification.message);
          setStatus("forbidden");
        } else {
          clearTokenSet();
          setActor(null);
          if (shouldStayOnLoginCard()) {
            setStatus("unauthenticated");
          } else {
            beginAutoLogin(runtimeConfig);
          }
        }
      } catch (reason) {
        if (cancelled || loadTokenSet()?.accessToken !== stored.accessToken) return;
        const canResume = reason instanceof TypeError && await canResumeDraft();
        if (cancelled || loadTokenSet()?.accessToken !== stored.accessToken) return;
        if (isTokenExpired(stored.accessToken)) { expire(); return; }
        if (canResume) {
          const saved = loadActorSnapshot();
          if (!saved) { beginAutoLogin(runtimeConfig); return; }
          bindAccountStorage(saved, stored.accessToken);
          setActor(saved);
          setError(null);
          setStatus("offline-owner");
          return;
        }
        if (reason instanceof TypeError && new URLSearchParams(location.search).has("doc")) {
          // A network outage is not a logout. Do not clear the account in other
          // tabs or redirect to an unreachable issuer when there is no copy.
          setActor(null);
          setStatus("offline-unavailable");
          setOfflineAttempt(n => n + 1);
          return;
        }
        clearTokenSet();
        setActor(null);
        if (shouldStayOnLoginCard()) {
          setStatus("unauthenticated");
        } else {
          beginAutoLogin(runtimeConfig);
        }
      }
    };

    void bootstrap();
    return () => {
      cancelled = true;
    };
  }, [bootstrapSeq, beginAutoLogin, shouldStayOnLoginCard, expire]);

  const retryAccess = useCallback(() => {
    resetRuntimeAuthConfigCache();
    retry();
  }, [retry]);

  useEffect(() => {
    if (status !== "offline-unavailable") return;
    const session = loadTokenSet()?.accessToken;
    if (!session) return;
    const stop = watchSessionDeadline(session, expire);
    // After a service-worker reload Chromium may never emit "online".
    // Retry in place without flashing a loading screen while disconnected.
    const probe = () => {
      if (!navigator.onLine || loadTokenSet()?.accessToken !== session) return;
      if (isTokenExpired(session, 0)) { expire(); return; }
      resetRuntimeAuthConfigCache();
      setBootstrapSeq(n => n + 1);
    };
    const timer = window.setTimeout(probe, 4000);
    window.addEventListener("online", retryAccess);
    return () => {
      stop();
      window.clearTimeout(timer);
      window.removeEventListener("online", retryAccess);
    };
  }, [status, offlineAttempt, expire, retryAccess]);

  // Idle workspace and settings views have no document event stream. Enforce
  // the same revocation handling even when there are no edits or navigations.
  useEffect(() => {
    if (status !== "authenticated" && status !== "offline-owner") return;
    const session = loadTokenSet()?.accessToken;
    if (!session) return;
    const stopDeadline = watchSessionDeadline(session, expire);
    let pending: AbortController | undefined;
    const check = async () => {
      if (session !== loadTokenSet()?.accessToken) return;
      if (isTokenExpired(session, 0)) { expire(); return; }
      if (pending) return;
      pending = new AbortController();
      const timeout = window.setTimeout(() => pending?.abort(), 5000);
      try {
        const response = await authFetch("/api/auth/me", { cache: "no-store", signal: pending.signal });
        if (status === "offline-owner" && response.ok && session === loadTokenSet()?.accessToken && !pending.signal.aborted) {
          const verified = await response.json() as AuthenticatedActor;
          if (pending.signal.aborted || session !== loadTokenSet()?.accessToken) return;
          if (isTokenExpired(session, 0)) { expire(); return; }
          if (!verified || verified.userId !== actor?.userId || verified.tenantId !== actor?.tenantId) {
            clearTokenSet();
            window.dispatchEvent(new Event(AUTH_REVOKED_EVENT));
            return;
          }
          setActor(verified);
          setStatus("authenticated");
        } else await response.body?.cancel();
      } catch {
        // Local connectivity loss alone is not evidence of account revocation.
      } finally {
        window.clearTimeout(timeout);
        pending = undefined;
      }
    };
    const interval = window.setInterval(check, 5000);
    window.addEventListener("online", check);
    window.addEventListener("pageshow", check);
    window.addEventListener("focus", check);
    return () => {
      stopDeadline();
      window.removeEventListener("focus", check);
      window.removeEventListener("online", check);
      window.removeEventListener("pageshow", check);
      window.clearInterval(interval);
      pending?.abort();
    };
  }, [status, actor, expire]);

  // Handle 401 responses from any `/api/**` call by redirecting straight to unified login
  // (auto-completes without password while `:18000` SSO session is still active).
  useEffect(() => {
    const onExpired = () => {
      beginAutoLogin(config);
    };
    const onRevoked = () => {
      setActor(null);
      setError("账号或租户权限已变更，请重新登录。");
      setStatus("forbidden");
      window.history.replaceState(null, "", appRootPath());
    };
    const onStorage = (event: StorageEvent) => {
      if (event.storageArea !== window.localStorage ||
          (event.key !== AUTH_STORAGE_TOKEN_KEY && event.key !== null)) return;
      // A peer may still be redirecting to /connect/logout. Starting another
      // authorization now can restore its session before Core clears the cookie.
      clearPkceTransaction();
      if (loadTokenSet()) clearLoggedOutFlag();
      else markLoggedOut();
      // Never leave the previous tenant's editor mounted with a new Bearer token.
      reauthInProgress.current = false;
      setRedirecting(false);
      setActor(null);
      setError(null);
      setStatus("loading");
      window.history.replaceState(null, "", appRootPath());
      setBootstrapSeq(n => n + 1);
    };
    window.addEventListener(AUTH_EXPIRED_EVENT, onExpired);
    window.addEventListener(AUTH_REVOKED_EVENT, onRevoked);
    window.addEventListener("storage", onStorage);
    return () => {
      window.removeEventListener(AUTH_EXPIRED_EVENT, onExpired);
      window.removeEventListener(AUTH_REVOKED_EVENT, onRevoked);
      window.removeEventListener("storage", onStorage);
    };
  }, [config, beginAutoLogin]);

  const value = useMemo<AuthContextValue>(
    () => ({ status, actor, config, error, login, logout, retry }),
    [status, actor, config, error, login, logout, retry],
  );

  return (
    <AuthContext.Provider value={value}>
      {status === "authenticated" || status === "offline-owner" ? (
        children
      ) : status === "expired" ? (
        <ExpiredSession />
      ) : status === "offline-unavailable" ? (
        <main className="oo-auth-page">
          <section className="oo-auth-card" aria-labelledby="oo-offline-title">
            <div className="oo-auth-brand">
              <BrandMark className="oo-auth-brand__mark" />
              <strong>AgentBuff Office</strong>
            </div>
            <div>
              <h1 className="oo-auth-expired-title" id="oo-offline-title">此文件需要联网打开</h1>
              <p className="oo-auth-message">当前无法核对访问权限。网络恢复后会自动重试。</p>
            </div>
            <button type="button" className="oo-auth-primary-btn" onClick={retryAccess}>重新核对</button>
          </section>
        </main>
      ) : status === "callback" ? (
        <OAuthCallbackScreen error={error} onRetryLogin={() => login(appRootPath())} />
      ) : status === "forbidden" ? (
        <ForbiddenScreen message={error} onLogout={logout} />
      ) : status === "loading" ? (
        <LoadingAuthScreen label={redirecting ? "正在跳转登录…" : "正在加载…"} />
      ) : (
        <SsoLoginScreen loggedOut={shouldStayOnLoginCard()} onLogin={() => login(appRootPath())} />
      )}
    </AuthContext.Provider>
  );
}

function LoadingAuthScreen({ label }: { label: string }) {
  return (
    <main className="oo-auth-page" aria-busy="true">
      <div className="oo-auth-loading" role="status">
        <span className="oo-auth-spinner" aria-hidden="true" />
        <span>{label}</span>
      </div>
    </main>
  );
}

function SsoLoginScreen({
  loggedOut,
  onLogin,
}: {
  loggedOut: boolean;
  onLogin: () => void;
}) {
  return (
    <main className="oo-auth-page">
      <section className="oo-auth-card" aria-labelledby="oo-sso-title">
        <div className="oo-auth-brand">
          <BrandMark className="oo-auth-brand__mark" />
          <strong id="oo-sso-title">AgentBuff Office</strong>
        </div>

        <p className="oo-auth-message">
          {loggedOut ? "已退出登录" : "请登录以继续"}
        </p>

        <div className="oo-auth-actions">
          <button
            type="button"
            className="oo-auth-primary-btn"
            onClick={onLogin}
            data-testid="sso-login-button"
          >
            {loggedOut ? "重新登录" : "登录"}
          </button>
        </div>
      </section>
    </main>
  );
}

function OAuthCallbackScreen({
  error,
  onRetryLogin,
}: {
  error: string | null;
  onRetryLogin: () => void;
}) {
  if (!error) {
    return <LoadingAuthScreen label="正在登录…" />;
  }

  return (
    <main className="oo-auth-page">
      <section className="oo-auth-card" aria-labelledby="oo-callback-title">
        <div className="oo-auth-brand">
          <BrandMark className="oo-auth-brand__mark" />
          <strong id="oo-callback-title">AgentBuff Office</strong>
        </div>

        <div className="oo-auth-error" role="alert">
          {error}
        </div>

        <div className="oo-auth-actions">
          <button
            type="button"
            className="oo-auth-primary-btn"
            onClick={onRetryLogin}
            data-testid="sso-login-button"
          >
            重新登录
          </button>
        </div>
      </section>
    </main>
  );
}

function ForbiddenScreen({
  message,
  onLogout,
}: {
  message: string | null;
  onLogout: () => void;
}) {
  return (
    <main className="oo-auth-page">
      <section className="oo-auth-card" aria-labelledby="oo-forbidden-title">
        <div className="oo-auth-brand">
          <BrandMark className="oo-auth-brand__mark" />
          <strong id="oo-forbidden-title">AgentBuff Office</strong>
        </div>

        <p className="oo-auth-message">
          {message || "当前账号暂无访问权限。"}
        </p>

        <div className="oo-auth-actions">
          <button
            type="button"
            className="oo-auth-primary-btn"
            onClick={onLogout}
            data-testid="sso-login-button"
          >
            切换账号
          </button>
        </div>
      </section>
    </main>
  );
}

/**
 * Compact verified Core user + active tenant pill + Core Console link + Sign-out
 * menu for document/spreadsheet/presentation/mindmap/whiteboard editor headers.
 */
export function EditorAccountBadge() {
  const auth = useOptionalAuth();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);

  useDismissableLayer({
    enabled: open,
    rootRef,
    onDismiss: () => setOpen(false),
  });

  if (!auth?.actor) return null;
  const { actor, config, logout } = auth;
  const tenantLabel = formatTenantLabel(actor);
  const initial = Array.from(actor.displayName || actor.username || "U")[0] ?? "U";

  return (
    <div className="oo-editor-identity" ref={rootRef}>
      <button
        type="button"
        className={`oo-editor-identity__trigger${open ? " is-open" : ""}`}
        aria-expanded={open}
        aria-haspopup="dialog"
        aria-label={`当前账号 ${actor.displayName}，租户 ${tenantLabel}`}
        title={`${actor.displayName} · ${tenantLabel}`}
        onClick={() => setOpen((v) => !v)}
      >
        <span className="oo-editor-identity__avatar" aria-hidden="true">
          {initial}
        </span>
        <span className="oo-editor-identity__name">{actor.displayName}</span>
        <span className="oo-editor-identity__tenant">{tenantLabel}</span>
        <ChevronDownIcon className="oo-editor-identity__caret" />
      </button>

      {open && (
        <div className="oo-editor-identity__popover" role="dialog" aria-label="账号与租户信息">
          <div className="oo-editor-identity__head">
            <span className="oo-editor-identity__avatar oo-editor-identity__avatar--lg" aria-hidden="true">
              {initial}
            </span>
            <div className="oo-editor-identity__info">
              <strong>{actor.displayName}</strong>
              <small>@{actor.username}{actor.email ? ` · ${actor.email}` : ""}</small>
            </div>
          </div>

          <div className="oo-editor-identity__tenant-card">
            <span className="oo-editor-identity__tenant-type">
              {formatTenantTypeBadge(actor)}
            </span>
            <span className="oo-editor-identity__tenant-code">{tenantLabel}</span>
          </div>

          <div className="oo-editor-identity__menu">
            <a
              className="oo-editor-identity__item"
              href={config.coreConsoleUrl}
              target="_blank"
              rel="noopener noreferrer"
              onClick={() => setOpen(false)}
            >
              <span>AgentBuff Core 控制台</span>
              <span aria-hidden="true">↗</span>
            </a>
            <button
              type="button"
              className="oo-editor-identity__item oo-editor-identity__item--danger"
              onClick={() => {
                setOpen(false);
                logout();
              }}
            >
              <SignOutIcon />
              <span>退出登录</span>
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
