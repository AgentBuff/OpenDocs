import { accountChanged, accountExpired } from "./accountStorage.js";
import { inspectDirectoryResponse } from "../runtime/directoryAccess.js";
import { rewriteOfficeApiInput, stripOfficeApiPrefix } from "../runtime/officeBase.js";
import { embedded, studioFetch } from "../studioBridge.js";
import { startFileDownload } from "../interaction/fileDownload.js";
import { clearTokenSet, getCurrentAccessToken } from "./storage.js";

export const AUTH_EXPIRED_EVENT = "office-auth-expired";
export const AUTH_REVOKED_EVENT = "office-auth-revoked";

const PUBLIC_API_PATHS = new Set([
  "/api/health",
  "/api/capabilities",
  "/api/auth/config",
]);

function resolveUrl(input: RequestInfo | URL): URL | null {
  try {
    const base = typeof window !== "undefined" ? window.location.href : "http://127.0.0.1:5174/";
    return new URL(input instanceof Request ? input.url : String(input), base);
  } catch {
    return null;
  }
}

function isSameOriginApi(url: URL | null): boolean {
  if (!url) return false;
  if (typeof window !== "undefined" && url.origin !== window.location.origin) return false;
  const normalized = stripOfficeApiPrefix(url.pathname);
  return normalized.startsWith("/api/");
}

function notifyAuthExpired(): void {
  clearTokenSet();
  if (typeof window !== "undefined") {
    window.dispatchEvent(new Event(AUTH_EXPIRED_EVENT));
  }
}

/**
 * Canonical authenticated fetch wrapper for all AgentBuff Office `/api/**` calls.
 * Automatically attaches `Authorization: Bearer <accessToken>` on same-origin
 * API requests and dispatches `office-auth-expired` on `401 Unauthorized`.
 */
export async function authFetch(input: RequestInfo | URL, init?: RequestInit): Promise<Response> {
  if (embedded) {
    return studioFetch(input, init);
  }
  const rewrittenInput = rewriteOfficeApiInput(input);
  const url = resolveUrl(rewrittenInput);
  let response: Response;

  if (isSameOriginApi(url)) {
    const token = getCurrentAccessToken();
    // Another tab may have switched accounts before the storage event reaches
    // this editor. Never dispatch its pending work with the replacement login.
    const normalizedPath = stripOfficeApiPrefix(url!.pathname);
    if (accountExpired(token) && !PUBLIC_API_PATHS.has(normalizedPath)) {
      throw new Error("登录已过期，请重新登录。");
    }
    if (accountChanged(token) && normalizedPath.startsWith("/api/artifacts")) {
      throw new Error("登录账号已更改，请重新打开文件。");
    }
    if (token) {
      const headers = new Headers(rewrittenInput instanceof Request ? rewrittenInput.headers : undefined);
      if (init?.headers) {
        new Headers(init.headers).forEach((value, key) => headers.set(key, value));
      }
      if (!headers.has("authorization")) {
        headers.set("Authorization", `Bearer ${token}`);
      }
      response = await fetch(rewrittenInput, { ...init, headers });
    } else {
      response = await fetch(rewrittenInput, init);
    }
    // A delayed response for a previous session must not sign out the new account.
    if (response.status === 401 && token === getCurrentAccessToken() && url && !PUBLIC_API_PATHS.has(normalizedPath)) {
      notifyAuthExpired();
    }
    if (response.status === 403 && token && response.headers.get("content-type")?.includes("application/json")) {
      const reason = await response.clone().json().catch(() => null);
      if (reason?.code === "core_access_revoked" && token === getCurrentAccessToken()) {
        clearTokenSet();
        if (typeof window !== "undefined") window.dispatchEvent(new Event(AUTH_REVOKED_EVENT));
      }
    }
  } else {
    response = await fetch(rewrittenInput, init);
  }

  return response.status === 503 ? inspectDirectoryResponse(response) : response;
}

function parseContentDispositionFilename(headerValue: string | null): string | null {
  if (!headerValue) return null;
  const utf8Match = /filename\*\s*=\s*UTF-8''([^;]+)/i.exec(headerValue);
  if (utf8Match?.[1]) {
    try {
      return decodeURIComponent(utf8Match[1].trim());
    } catch {
      // Fall through to plain filename.
    }
  }
  const plainMatch = /filename\s*=\s*"?([^";]+)"?/i.exec(headerValue);
  return plainMatch?.[1]?.trim() || null;
}

/**
 * Downloads an authenticated `/api/artifacts/.../export/...` file using Bearer JWT auth
 * instead of unauthenticated `<a href>` browser navigation.
 */
export async function downloadAuthenticatedFile(
  url: string,
  fallbackFileName: string,
): Promise<Response> {
  const response = await authFetch(url, { cache: "no-store" });
  if (!response.ok) {
    throw new Error(`下载失败（HTTP ${response.status}）`);
  }
  const blob = await response.blob();
  const objectUrl = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = objectUrl;
  anchor.download =
    parseContentDispositionFilename(response.headers.get("content-disposition")) ||
    fallbackFileName;
  try {
    startFileDownload(anchor);
  } finally {
    window.setTimeout(() => URL.revokeObjectURL(objectUrl), 30_000);
  }
  return response;
}

export interface EventStreamHandle extends EventTarget {
  readonly url: string;
  close(): void;
}

/**
 * Minimal EventSource-compatible SSE client backed by `authFetch` so event streams
 * authenticate cleanly via `Authorization: Bearer <jwt>` without placing tokens in URLs.
 */
export function openAuthenticatedEventStream(url: string): EventStreamHandle {
  const target = new EventTarget();
  let closed = false;
  let controller: AbortController | null = null;
  let reconnectTimer: ReturnType<typeof setTimeout> | undefined;
  let retryDelay = 1000;

  const scheduleReconnect = () => {
    if (closed) return;
    target.dispatchEvent(new Event("error"));
    reconnectTimer = setTimeout(() => {
      reconnectTimer = undefined;
      void connect();
    }, retryDelay);
    retryDelay = Math.min(retryDelay * 2, 15_000);
  };

  const dispatchFrame = (eventName: string, dataLines: string[], lastEventId: string) => {
    if (dataLines.length === 0) return;
    const data = dataLines.join("\n");
    target.dispatchEvent(
      new MessageEvent(eventName || "message", {
        data,
        lastEventId,
      }),
    );
  };

  const connect = async () => {
    if (closed) return;
    if (!getCurrentAccessToken()) {
      target.dispatchEvent(new Event("error"));
      return;
    }
    controller = new AbortController();
    try {
      const response = await authFetch(url, {
        headers: { Accept: "text/event-stream" },
        cache: "no-store",
        signal: controller.signal,
      });
      if (!response.ok || !response.body) {
        if (response.status === 401 || response.status === 403) {
          closed = true;
          target.dispatchEvent(new Event("error"));
          return;
        }
        scheduleReconnect();
        return;
      }
      retryDelay = 1000;
      const reader = response.body.getReader();
      const decoder = new TextDecoder("utf-8");
      let buffer = "";
      let eventName = "";
      let lastEventId = "";
      let dataLines: string[] = [];

      while (!closed) {
        const { done, value } = await reader.read();
        if (done) break;
        buffer += decoder.decode(value, { stream: true });
        let newlineIndex = buffer.indexOf("\n");
        while (newlineIndex !== -1) {
          let line = buffer.slice(0, newlineIndex);
          buffer = buffer.slice(newlineIndex + 1);
          if (line.endsWith("\r")) line = line.slice(0, -1);

          if (line === "") {
            dispatchFrame(eventName, dataLines, lastEventId);
            eventName = "";
            dataLines = [];
          } else if (!line.startsWith(":")) {
            const colon = line.indexOf(":");
            const field = colon === -1 ? line : line.slice(0, colon);
            let fieldValue = colon === -1 ? "" : line.slice(colon + 1);
            if (fieldValue.startsWith(" ")) fieldValue = fieldValue.slice(1);
            if (field === "event") eventName = fieldValue;
            else if (field === "data") dataLines.push(fieldValue);
            else if (field === "id") lastEventId = fieldValue;
          }
          newlineIndex = buffer.indexOf("\n");
        }
      }
      if (!closed) scheduleReconnect();
    } catch {
      if (!closed) scheduleReconnect();
    }
  };

  void connect();

  return Object.assign(target, {
    url,
    close() {
      closed = true;
      if (reconnectTimer !== undefined) clearTimeout(reconnectTimer);
      controller?.abort();
    },
  });
}
