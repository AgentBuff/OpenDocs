import { useEffect, useRef, useState } from "react";
import { BrandMark } from "../icons/index.js";
import { fetchRuntimeAuthConfig, type OidcPublicConfig } from "./config.js";
import { startOidcLogin } from "./oidc.js";
import { getCurrentAccessToken } from "./storage.js";

export function ExpiredSession() {
  const [config, setConfig] = useState<OidcPublicConfig>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState(false);
  const alive = useRef(false);
  useEffect(() => {
    alive.current = true;
    let timer: number | undefined;
    let pending: AbortController | undefined;
    // navigator.onLine may be true in a tab restored from the offline shell.
    // Verify the actual Office endpoint before sending the user away for SSO.
    const check = async () => {
      window.clearTimeout(timer);
      pending?.abort();
      const request = new AbortController();
      pending = request;
      const timeout = window.setTimeout(() => request.abort(), 5000);
      let result: OidcPublicConfig | undefined;
      try {
        if (navigator.onLine) result = await fetchRuntimeAuthConfig(request.signal);
      } catch {
        // Keep the editor locked until the login configuration is reachable.
      } finally {
        window.clearTimeout(timeout);
        if (pending === request) {
          pending = undefined;
          setConfig(result);
          if (!result && navigator.onLine) timer = window.setTimeout(check, 5000);
        }
      }
    };
    void check();
    const events = ["online", "offline", "pageshow", "focus"] as const;
    for (const type of events) window.addEventListener(type, check);
    return () => {
      alive.current = false;
      window.clearTimeout(timer);
      pending?.abort();
      pending = undefined;
      for (const type of events) window.removeEventListener(type, check);
    };
  }, []);
  const retry = async () => {
    if (!config || busy || !navigator.onLine || getCurrentAccessToken()) return;
    setBusy(true);
    setError(false);
    try {
      await startOidcLogin({ config, returnTo: location.pathname + location.search });
    } catch {
      if (alive.current) { setError(true); setBusy(false); }
    }
  };
  return <main className="oo-auth-page">
    <section className="oo-auth-card" aria-labelledby="oo-expired-title">
      <div className="oo-auth-brand">
        <BrandMark className="oo-auth-brand__mark" />
        <strong>AgentBuff Office</strong>
      </div>
      <div>
        <h1 className="oo-auth-expired-title" id="oo-expired-title">登录已过期</h1>
        <p className="oo-auth-message">{config ? "请使用原账号重新登录，以恢复已保存在本机的草稿。" : "暂时无法连接登录服务。连接恢复后，请使用原账号重新登录。"}</p>
      </div>
      {config && error && <p role="alert" className="oo-auth-error">无法连接登录服务，请稍后重试。</p>}
      <button type="button" className="oo-auth-primary-btn" disabled={!config || busy} onClick={retry}>
        {busy ? "正在连接…" : "重新登录"}
      </button>
    </section>
  </main>;
}
