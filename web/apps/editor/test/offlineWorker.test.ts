import { readFileSync } from "node:fs";
import { runInNewContext } from "node:vm";
import { describe, expect, it, vi } from "vitest";

function worker(quota = false, gateway = false, dev = false) {
  const entries = new Map<string, Response>();
  const name = gateway ? "open-office-gateway-shell-test" : dev ? "open-office-shell-dev-test" : "open-office-shell-test";
  const versions = new Map<string, Map<string, Response>>([[name, entries]]);
  const caches = {
    keys: vi.fn(async () => [...versions.keys()]),
    open: vi.fn(async (name: string) => {
      if (!versions.has(name)) versions.set(name, new Map());
      const data = versions.get(name)!;
      return {
        keys: async () => Array.from(data.keys(), url => ({ url })),
        match: async (key: string) => data.get(key)?.clone(),
        put: async (key: string, response: Response) => { if (quota) throw new Error("full"); data.set(key, response.clone()); },
        delete: async (key: string | { url: string }) => data.delete(typeof key === "string" ? key : key.url),
      };
    }),
  };
  const listeners = new Map<string, (event: any) => void>();
  const fetch = vi.fn(async () => new Response("fresh"));
  const template = readFileSync(new URL("../offline-worker.template.js", import.meta.url), "utf8")
    .replace("__OO_CACHE_NAME__", dev ? "open-office-shell-dev-test" : "open-office-shell-test").replace("__OO_SHELL_ASSETS__", JSON.stringify(["/", "/assets/app.js"]));
  runInNewContext(template, { URL, fetch, caches, AbortController, setTimeout, clearTimeout, self: { registration: { scope: gateway ? "https://office.test/office/" : "https://office.test/" }, clients: { claim: async () => undefined }, location: { origin: "https://office.test" }, addEventListener: (name: string, fn: (event: any) => void) => listeners.set(name, fn) } });
  function request(path: string, mode = "cors", cache = "default"): Promise<Response> | undefined {
    let response: Promise<Response> | undefined;
    listeners.get("fetch")!({ request: { url: new URL(path, "https://office.test").href, method: "GET", mode, cache }, respondWith: (value: Promise<Response>) => { response = value; } });
    return response;
  }
  async function warm(urls: string[]) {
    let work: Promise<void> | undefined;
    let result: unknown;
    listeners.get("message")!({ data: { type: "warm", urls }, ports: [{ postMessage: (value: unknown) => { result = value; } }], waitUntil: (value: Promise<void>) => { work = value; } });
    await work;
    return result;
  }
  async function activate() {
    let work: Promise<void> | undefined;
    listeners.get("activate")!({ waitUntil: (value: Promise<void>) => { work = value; } });
    await work;
  }
  return { request, warm, activate, entries, versions, fetch, caches };
}
describe("offline app shell transport", () => {
  it("only warms Office build resources on the gateway and keeps navigation URLs out of cache", async () => {
    const w = worker(false, true);
    const excluded = ["/", "/studio/", "/office/api/artifacts/a/assets/f", "/office/api/health", "/api/artifacts",
      "/office/?doc=private", "/assets/other.js", "/office/assets/app.js?token=private", "https://elsewhere.test/assets/app.js"];
    await w.warm(excluded);
    for (const path of excluded) expect(w.request(path)).toBeUndefined();
    expect(w.request("/office/api/artifacts/a/snapshot", "navigate")).toBeUndefined();
    expect(w.fetch).not.toHaveBeenCalled();
    await w.warm(["/office/", "/assets/app.js", "/office/fonts/text.woff2"]);
    w.fetch.mockResolvedValueOnce(new Response("personalized"));
    expect(await (await w.request("/office/?doc=private", "navigate"))!.text()).toBe("personalized");
    expect([...w.entries.keys()]).toEqual(["https://office.test/office/", "https://office.test/office/assets/app.js", "https://office.test/office/fonts/text.woff2"]);
    w.fetch.mockRejectedValue(new TypeError("offline"));
    expect(await (await w.request("/office/?doc=other", "navigate"))!.text()).toBe("fresh");
    expect(await (await w.request("/assets/app.js"))!.text()).toBe("fresh");
    expect(await (await w.request("/office/assets/app.js"))!.text()).toBe("fresh");
    w.versions.set("open-office-shell-standalone", new Map([["https://office.test/office/fonts/foreign.woff2", new Response("other")]]));
    await expect(w.request("/fonts/foreign.woff2")).rejects.toThrow("offline");
  });
  it("ignores protected requests and warm-ups, purging only private entries from old versions", async () => {
    for (const dev of [false, true]) {
      const w = worker(false, false, dev);
      const paths = ["/api/artifacts/a/assets/f", "/office/api/artifacts/a/assets/f", "/oauth/callback?code=private"];
      const old = new Map<string, Response>(paths.map(path => ["https://office.test" + path, new Response("private")] as const));
      old.set("https://office.test/fonts/old.woff2", new Response("bundle"));
      w.versions.set("open-office-shell-old", old);
      w.versions.set("sibling-app", new Map(old));
      await w.warm(paths);
      for (const path of paths) expect(w.request(path)).toBeUndefined();
      expect(w.fetch).not.toHaveBeenCalled();
      await w.activate();
      expect([...old.keys()]).toEqual(["https://office.test/fonts/old.woff2"]);
      expect(w.versions.get("sibling-app")!.size).toBe(4);
    }
  });
  it("does not persist a private response even on a static resource URL", async () => {
    const w = worker();
    w.fetch.mockResolvedValue(new Response("private", { headers: { "Cache-Control": "private, no-store" } }));
    expect(await (await w.request("/assets/app.js"))!.text()).toBe("private");
    expect(w.entries.size).toBe(0);
  });
  it("never captures snapshots, collaboration metadata or writes", () => {
    const w = worker();
    expect(w.request("/api/artifacts/a/snapshot")).toBeUndefined();
    expect(w.request("/api/artifacts/a/reviews")).toBeUndefined();
    expect(w.request("/api/artifacts/a/assets/f", "navigate")).toBeUndefined();
    expect(w.request("/api/artifacts/a/assets/f", "cors", "no-store")).toBeUndefined();
    expect(w.request("/api/artifacts?scope=linkable")).toBeUndefined();
    expect(w.fetch).not.toHaveBeenCalled();
  });
  it("keeps a successful response usable when cache quota is exhausted", async () => {
    const w = worker(true);
    expect(await (await w.request("/assets/app.js"))!.text()).toBe("fresh");
    expect(await w.warm(["/assets/app.js"])).toEqual({ ready: false });
  });
  it("serves the navigation shell and viewed immutable resources offline", async () => {
    const w = worker(false, false, true);
    await w.warm(["/"]);
    await w.request("/?doc=a", "navigate");
    await w.request("/src/app.js?t=1");
    w.fetch.mockRejectedValue(new TypeError("offline"));
    expect(await (await w.request("/?doc=a", "navigate"))!.text()).toBe("fresh");
    expect(await (await w.request("/src/app.js?t=2"))!.text()).toBe("fresh");
    await expect(w.request("/assets/not-cached.js")).rejects.toThrow("offline");
  });
  it.each([401, 403, 404])("invalidates a cached asset on HTTP %i", async status => {
    const w = worker();
    w.versions.set("open-office-shell-old", new Map([["https://office.test/fonts/old.woff2", new Response("old image")]]));
    await w.request("/fonts/old.woff2");
    w.fetch.mockResolvedValue(new Response("denied", { status }));
    expect((await w.request("/fonts/old.woff2"))!.status).toBe(status);
    w.fetch.mockRejectedValue(new TypeError("offline"));
    await expect(w.request("/fonts/old.woff2")).rejects.toThrow("offline");
  });
  it("retains old bundles used by open windows through activation, offline reads and missing deployment URLs", async () => {
    const w = worker();
    const path = "/assets/old-hash.wasm";
    w.versions.set("open-office-shell-old", new Map([[`https://office.test${path}`, new Response("old binding")]]));
    await w.activate();
    expect(w.versions.has("open-office-shell-old")).toBe(true);
    w.fetch.mockRejectedValue(new TypeError("offline"));
    expect(await (await w.request(path))!.text()).toBe("old binding");
    w.fetch.mockResolvedValue(new Response("gone", { status: 404 }));
    expect(await (await w.request(path))!.text()).toBe("old binding");
    expect(await w.warm([path])).toEqual({ ready: true });
    expect(w.versions.get("open-office-shell-old")!.size).toBe(1);
  });
  it("does not replace a permission response with cache contents if cache enumeration fails", async () => {
    const w = worker(); await w.request("/fonts/old.woff2");
    w.caches.keys.mockRejectedValue(new Error("storage unavailable"));
    w.fetch.mockResolvedValue(new Response("denied", { status: 403 }));
    expect((await w.request("/fonts/old.woff2"))!.status).toBe(403);
  });
  it("invalidates all versions when a warm-up detects a revoked asset", async () => {
    const w = worker(); const path = "/fonts/old.woff2";
    w.versions.set("open-office-shell-old", new Map([[`https://office.test${path}`, new Response("old image")]]));
    w.fetch.mockResolvedValue(new Response("denied", { status: 403 }));
    expect(await w.warm([path])).toEqual({ ready: false });
    w.fetch.mockRejectedValue(new TypeError("offline"));
    await expect(w.request(path)).rejects.toThrow("offline");
  });
  it("reports malformed warm URLs as unavailable without rejecting the acknowledgement", async () => {
    const w = worker();
    expect(await w.warm(["http://["])).toEqual({ ready: false });
  });
  it("only fills missing shell resources across repeated batches while normal reads stay network-first", async () => {
    const w = worker(false, false, true);
    const resources = Array.from({ length: 40 }, (_, i) => `/fonts/subset-${i}.woff2`);
    expect(await w.warm(["/", "/src/main.tsx", ...resources])).toEqual({ ready: true });
    expect(w.fetch).toHaveBeenCalledTimes(42);
    for (let i = 0; i < 5; i++) expect(await w.warm(["/", "/src/main.tsx", ...resources])).toEqual({ ready: true });
    expect(w.fetch).toHaveBeenCalledTimes(42);
    w.fetch.mockResolvedValue(new Response("updated online module"));
    expect(await (await w.request("/src/main.tsx"))!.text()).toBe("updated online module");
    expect(w.fetch).toHaveBeenCalledTimes(43);
  });
  it("coalesces overlapping warm requests for the same cache key", async () => {
    const w = worker(false, false, true); let release!: (response: Response) => void;
    w.fetch.mockImplementation(() => new Promise<Response>(resolve => { release = resolve; }));
    const first = w.warm(["/src/main.tsx?t=1"]), second = w.warm(["/src/main.tsx?t=2"]);
    await vi.waitFor(() => expect(w.fetch).toHaveBeenCalledTimes(1));
    release(new Response("module"));
    expect(await Promise.all([first, second])).toEqual([{ ready: true }, { ready: true }]);
    expect(w.fetch).toHaveBeenCalledTimes(1);
  });
  it("does not let a late warm response revive an asset after access was revoked", async () => {
    const w = worker(); const path = "/fonts/old.woff2";
    let release!: (response: Response) => void;
    w.fetch.mockImplementationOnce(() => new Promise<Response>(resolve => { release = resolve; }));
    const warming = w.warm([path]);
    await vi.waitFor(() => expect(w.fetch).toHaveBeenCalledTimes(1));
    w.fetch.mockResolvedValue(new Response("denied", { status: 403 }));
    expect((await w.request(path))!.status).toBe(403);
    release(new Response("late protected image"));
    expect(await warming).toEqual({ ready: false });
    w.fetch.mockRejectedValue(new TypeError("offline"));
    await expect(w.request(path)).rejects.toThrow("offline");
  });
  it("releases a timed-out warm request so reconnect can retry and ignores its late response", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const w = worker(false, false, true); let release!: (response: Response) => void;
      w.fetch.mockImplementationOnce(() => new Promise<Response>(resolve => { release = resolve; }));
      const first = w.warm(["/src/app.js"]);
      await vi.advanceTimersByTimeAsync(25_000);
      expect(await first).toEqual({ ready: false });
      w.fetch.mockResolvedValue(new Response("reconnected"));
      expect(await w.warm(["/src/app.js"])).toEqual({ ready: true });
      release(new Response("obsolete late response"));
      await Promise.resolve();
      w.fetch.mockRejectedValue(new TypeError("offline"));
      expect(await (await w.request("/src/app.js"))!.text()).toBe("reconnected");
    } finally { vi.useRealTimers(); }
  });
  it("times out a stalled response body after headers and permits a fresh warm-up", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const w = worker(); let body!: ReadableStreamDefaultController<Uint8Array>;
      w.fetch.mockResolvedValueOnce(new Response(new ReadableStream<Uint8Array>({ start(controller) { body = controller; } })));
      const first = w.warm(["/fonts/font.woff2"]);
      await vi.advanceTimersByTimeAsync(25_000);
      expect(await first).toEqual({ ready: false });
      w.fetch.mockResolvedValue(new Response("complete new font"));
      expect(await w.warm(["/fonts/font.woff2"])).toEqual({ ready: true });
      body.enqueue(new TextEncoder().encode("obsolete font")); body.close();
      await Promise.resolve();
      w.fetch.mockRejectedValue(new TypeError("offline"));
      expect(await (await w.request("/fonts/font.woff2"))!.text()).toBe("complete new font");
    } finally { vi.useRealTimers(); }
  });
});
