/// <reference types="vite/client" />
import { inspectDirectoryResponse } from "./runtime/directoryAccess.js";
import { stripOfficeApiPrefix } from "./runtime/officeBase.js";

// Studio retains its login token. The private MessageChannel port dies with this iframe.
export const embedded =
  typeof window !== "undefined" &&
  new URLSearchParams(window.location.search).get("studio") === "1";

const DEFAULT_STUDIO_ORIGINS = [
  "http://127.0.0.1:5175",
  "http://localhost:5175",
  "http://127.0.0.1:8000",
  "http://localhost:8000",
] as const;

function parseOrigin(raw: string): string | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  try {
    const url = new URL(trimmed);
    if (url.protocol !== "http:" && url.protocol !== "https:") return null;
    return url.origin;
  } catch {
    return null;
  }
}

/**
 * Resolve the allowlist of parent Studio origins for embedded split-pane mode.
 * Supports comma-separated `VITE_STUDIO_ORIGIN` alongside local standalone Studio
 * (`:5175`) and same-origin Gateway (`:8000`) deployments.
 */
export function resolveAllowedStudioOrigins(
  configured: string | undefined = import.meta.env.VITE_STUDIO_ORIGIN,
): string[] {
  const allowed = new Set<string>();
  if (configured) {
    for (const part of configured.split(",")) {
      const origin = parseOrigin(part);
      if (origin) allowed.add(origin);
    }
  }
  for (const fallback of DEFAULT_STUDIO_ORIGINS) {
    allowed.add(fallback);
  }
  if (typeof window !== "undefined" && window.location.origin) {
    const currentOrigin = parseOrigin(window.location.origin);
    if (
      currentOrigin &&
      (window.location.pathname.startsWith("/office") ||
        currentOrigin.endsWith(":8000") ||
        !configured)
    ) {
      allowed.add(currentOrigin);
    }
  }
  return Array.from(allowed);
}

/** Only offer the file library of the configured parent, never a URL from a request or query. */
export function studioLibraryUrl(
  origin: string | undefined = import.meta.env.VITE_STUDIO_ORIGIN,
): string | null {
  const primary = origin?.split(",")[0];
  const parsed = primary ? parseOrigin(primary) : null;
  if (!parsed) return null;
  return new URL("/material", parsed).href;
}

export interface StudioConnection {
  id: string;
  title: string;
  chat: boolean;
  format: "docx" | "xlsx" | "pptx" | "mindmap.json" | "whiteboard.json";
  port: MessagePort;
  origin: string;
}

let connected: StudioConnection | undefined;

export function getStudioConnection(): StudioConnection | undefined {
  return connected;
}

export function isolateBrowserStorage() {
  // Never restore content belonging to a previous account or persist new drafts on a shared device.
  for (const name of ["localStorage", "sessionStorage"]) {
    const values = new Map<string, string>();
    const memory: Storage = {
      get length() {
        return values.size;
      },
      key: (i) => Array.from(values.keys())[i] ?? null,
      getItem: (key) => values.get(key) ?? null,
      setItem: (key, value) => {
        values.set(key, String(value));
      },
      removeItem: (key) => {
        values.delete(key);
      },
      clear: () => values.clear(),
    };
    Object.defineProperty(window, name, { value: memory, configurable: true });
  }
}

export function connectStudio(render: (value: StudioConnection) => void) {
  const allowedOrigins = resolveAllowedStudioOrigins();
  const allowedSet = new Set(allowedOrigins);
  if (allowedSet.size === 0 || window.parent === window) {
    throw new Error("请通过 Studio 打开文档，并检查 VITE_STUDIO_ORIGIN");
  }
  isolateBrowserStorage();
  const receive = (event: MessageEvent) => {
    if (
      !allowedSet.has(event.origin) ||
      event.source !== window.parent ||
      event.data?.type !== "studio.open" ||
      !event.ports[0] ||
      !/^[a-f0-9-]{36}$/.test(event.data.id)
    ) {
      return;
    }
    window.removeEventListener("message", receive);
    const format = event.data.format ?? "docx";
    if (
      format !== "docx" &&
      format !== "xlsx" &&
      format !== "pptx" &&
      format !== "mindmap.json" &&
      format !== "whiteboard.json"
    ) {
      return;
    }
    connected = {
      format,
      id: event.data.id,
      title: String(event.data.title),
      chat: !!event.data.chat,
      port: event.ports[0],
      origin: event.origin,
    };
    render(connected);
  };
  window.addEventListener("message", receive);

  // Prefer the verified referrer origin when available; otherwise notify each allowed origin
  // explicitly without using wildcard "*".
  const referrerOrigin = typeof document !== "undefined" ? parseOrigin(document.referrer) : null;
  const targets =
    referrerOrigin && allowedSet.has(referrerOrigin) ? [referrerOrigin] : allowedOrigins;
  for (const targetOrigin of targets) {
    try {
      window.parent.postMessage({ type: "docs.ready" }, targetOrigin);
    } catch {
      // Ignore mismatched target origins during multi-origin discovery.
    }
  }
}

export async function studioFetch(input: RequestInfo | URL, init?: RequestInit): Promise<Response> {
  const response = await sendStudioRequest(input, init);
  return response.status === 503 ? inspectDirectoryResponse(response) : response;
}

async function sendStudioRequest(input: RequestInfo | URL, init?: RequestInit): Promise<Response> {
  if (!embedded) return fetch(input, init);
  const request = new Request(input, init);
  const url = new URL(request.url);
  const normalizedPath = stripOfficeApiPrefix(url.pathname);
  const root = "/api/artifacts/" + connected?.id;
  const catalog = normalizedPath === "/api/capabilities" && !url.search && request.method === "GET";
  if (
    !connected ||
    url.origin !== location.origin ||
    (!catalog && !(normalizedPath === root || normalizedPath.startsWith(root + "/")))
  ) {
    return Response.json({ error: "请在 Studio 文件库中使用此功能" }, { status: 403 });
  }
  const port = connected.port;
  const body = request.body ? await request.arrayBuffer() : null;
  request.signal.throwIfAborted();
  return new Promise((resolve, reject) => {
    const { port1, port2 } = new MessageChannel();
    const close = () => {
      clearTimeout(timer);
      port1.close();
      request.signal.removeEventListener("abort", abort);
    };
    const abort = () => {
      close();
      reject(request.signal.reason);
    };
    const timer = setTimeout(() => {
      close();
      reject(new TypeError("Failed to fetch"));
    }, 55000);
    request.signal.addEventListener("abort", abort, { once: true });
    port1.onmessage = ({ data }) => {
      close();
      if (data.error) reject(new TypeError("Failed to fetch"));
      else
        resolve(
          new Response(data.status === 204 ? null : data.bytes, {
            status: data.status,
            headers: { "content-type": data.contentType },
          }),
        );
    };
    port.postMessage(
      {
        type: "request",
        method: request.method,
        path: catalog ? "/capabilities" : normalizedPath.slice(root.length) + url.search,
        contentType: request.headers.get("content-type"),
        match: request.headers.get("if-match"),
        transaction: request.headers.get("x-transaction-id"),
        body,
      },
      body ? [port2, body] : [port2],
    );
  });
}
