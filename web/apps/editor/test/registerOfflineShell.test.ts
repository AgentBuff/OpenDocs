// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

type WarmMessage = { urls: string[]; acknowledge(ready?: boolean): void };
let messages: WarmMessage[];
let resources: { name: string }[];
let resourceComplete: (name: string) => void;
let imageChanged: () => void;
let documentEvents: Map<string, EventListener>;
let windowEvents: Map<string, EventListener>;
let serviceWorkerEvents: Map<string, EventListener>;

beforeEach(() => {
  vi.stubEnv("MODE", "development"); vi.resetModules(); vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
  messages = []; resources = []; documentEvents = new Map(); windowEvents = new Map(); serviceWorkerEvents = new Map();
  document.body.innerHTML = ""; delete document.documentElement.dataset.offlineShell;
  vi.stubGlobal("isSecureContext", true);
  const worker = { state: "activated", postMessage: (data: { urls: string[] }, ports: { reply(value: unknown): void }[]) => {
    messages.push({ urls: data.urls, acknowledge: (ready = true) => ports[0].reply({ ready }) });
  } };
  const registration = { active: worker };
  vi.stubGlobal("navigator", { serviceWorker: { controller: null, ready: Promise.resolve(registration), register: vi.fn(async () => registration), addEventListener: (type: string, listener: EventListener) => serviceWorkerEvents.set(type, listener) } });
  vi.stubGlobal("MessageChannel", class {
    port1 = { onmessage: null as ((event: { data: unknown }) => void) | null, close: vi.fn() };
    port2 = { reply: (data: unknown) => this.port1.onmessage?.({ data }) };
  });
  vi.stubGlobal("performance", { now: performance.now.bind(performance), getEntriesByType: () => resources });
  vi.stubGlobal("PerformanceObserver", class {
    constructor(callback: (entries: { getEntries(): { name: string }[] }) => void) {
      resourceComplete = name => { resources.push({ name }); callback({ getEntries: () => [{ name }] }); };
    }
    observe() {}
  });
  vi.stubGlobal("MutationObserver", class {
    constructor(callback: (records: Partial<MutationRecord>[]) => void) {
      imageChanged = () => callback([{ type: "childList", addedNodes: [document.querySelector("img")!] as unknown as NodeList, removedNodes: [] as unknown as NodeList }]);
    }
    observe() {}
  });
  vi.spyOn(document, "addEventListener").mockImplementation((type, listener) => documentEvents.set(type, listener as EventListener));
  vi.spyOn(window, "addEventListener").mockImplementation((type, listener) => windowEvents.set(type, listener as EventListener));
});
afterEach(() => { vi.clearAllTimers(); vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); vi.unstubAllEnvs(); });
const warm = () => vi.advanceTimersByTimeAsync(0);
const status = () => document.documentElement.dataset.offlineShell;

describe("offline shell readiness", () => {
  it("waits for the first canonical engine and includes its completed dev WASM request", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    let finish!: () => void;
    const engine = trackOfflineEngineLoad(new Promise<void>(resolve => { finish = resolve; }));
    await registerOfflineShell(); await warm();
    messages[0].acknowledge(); expect(status()).toBe("preparing");
    const wasm = new URL("/packages/document-engine/wasm/oo_document_wasm_bg.wasm", location.origin).href;
    resourceComplete(wasm); finish(); await engine; await warm();
    expect(messages.at(-1)!.urls).toContain(wasm);
    expect(status()).toBe("preparing");
    messages.at(-1)!.acknowledge(); expect(status()).toBe("ready");
  });
  it("ignores a stale batch when a requested resource finishes during warming", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    await trackOfflineEngineLoad(Promise.resolve()); await registerOfflineShell(); await warm();
    resourceComplete(new URL("/assets/late.css", location.origin).href);
    resources = []; // ResourceTiming's bounded buffer may have discarded this entry.
    messages[0].acknowledge(); expect(status()).toBe("preparing");
    await warm(); expect(messages[1].urls).toContain(new URL("/assets/late.css", location.origin).href);
    messages[1].acknowledge(); expect(status()).toBe("ready");
    messages[0].acknowledge(false); expect(status()).toBe("ready");
  });
  it("waits for a displayed image and warms it after loading", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    await trackOfflineEngineLoad(Promise.resolve()); await registerOfflineShell(); await warm();
    const image = document.createElement("img"); image.src = "/assets/preview.png";
    Object.defineProperty(image, "complete", { configurable: true, value: false });
    document.body.append(image); imageChanged(); await warm();
    messages.at(-1)!.acknowledge(); expect(status()).toBe("preparing");
    Object.defineProperty(image, "complete", { value: true }); Object.defineProperty(image, "naturalWidth", { value: 20 });
    resourceComplete(image.src); documentEvents.get("load")!({ target: image } as unknown as Event); await warm();
    expect(messages.at(-1)!.urls).toContain(image.src);
    messages.at(-1)!.acknowledge(); expect(status()).toBe("ready");
  });
  it("does not advertise readiness after an engine or warm-up failure", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    await expect(trackOfflineEngineLoad(Promise.reject(new Error("binding unavailable")))).rejects.toThrow("binding unavailable");
    await registerOfflineShell(); await warm(); messages[0].acknowledge(); expect(status()).toBe("unavailable");
  });
  it("ignores repeated resource timings after the same URL has been confirmed", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    const font = new URL("/fonts/subset.woff2", location.origin).href;
    resources = [{ name: font }];
    await trackOfflineEngineLoad(Promise.resolve()); await registerOfflineShell(); await warm();
    messages[0].acknowledge(); expect(status()).toBe("ready");
    for (let i = 0; i < 200; i++) resourceComplete(font);
    await warm();
    expect(messages).toHaveLength(1); expect(status()).toBe("ready");
  });
  it("coalesces a burst of font completions into one subsequent batch of only new URLs", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    await trackOfflineEngineLoad(Promise.resolve()); await registerOfflineShell(); await warm();
    const fonts = Array.from({ length: 200 }, (_, index) => new URL(`/fonts/subset-${index}.woff2`, location.origin).href);
    for (const font of fonts) { resourceComplete(font); await warm(); }
    expect(messages).toHaveLength(1);
    messages[0].acknowledge(); await warm();
    expect(messages).toHaveLength(2); expect(messages[1].urls).toEqual(fonts);
    messages[1].acknowledge(); expect(status()).toBe("ready");
    await warm(); expect(messages).toHaveLength(2);
  });
  it("retries after a timed-out warm-up on reconnect and ignores its late acknowledgement", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    await trackOfflineEngineLoad(Promise.resolve()); await registerOfflineShell(); await warm();
    await vi.advanceTimersByTimeAsync(30_000);
    expect(status()).toBe("unavailable"); expect(messages).toHaveLength(1);
    windowEvents.get("online")!(new Event("online")); await warm();
    expect(messages).toHaveLength(2); expect(status()).toBe("preparing");
    messages[0].acknowledge(); expect(status()).toBe("preparing");
    messages[1].acknowledge(); expect(status()).toBe("ready");
  });
  it("does not confirm resources acknowledged by a replaced controller", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    const binding = new URL("/assets/engine-hash.wasm", location.origin).href;
    resources = [{ name: binding }];
    await trackOfflineEngineLoad(Promise.resolve()); await registerOfflineShell(); await warm();
    serviceWorkerEvents.get("controllerchange")!(new Event("controllerchange")); await warm();
    expect(messages).toHaveLength(1);
    messages[0].acknowledge(); await warm();
    expect(messages).toHaveLength(2); expect(messages[1].urls).toContain(binding);
    expect(status()).toBe("preparing"); messages[1].acknowledge(); expect(status()).toBe("ready");
  });
  it("never warms protected resources, including during reconnect and late acknowledgement", async () => {
    const { registerOfflineShell, trackOfflineEngineLoad } = await import("../src/offline/registerOfflineShell.js");
    const asset = new URL("/api/artifacts/a/assets/image", location.origin).href;
    resources = [{ name: asset }];
    await trackOfflineEngineLoad(Promise.resolve()); await registerOfflineShell(); await warm();
    expect(messages[0].urls).not.toContain(asset);
    windowEvents.get("online")!(new Event("online")); await warm();
    expect(messages).toHaveLength(1);
    messages[0].acknowledge(); await warm();
    expect(messages).toHaveLength(2); expect(messages[1].urls).not.toContain(asset);
    messages[1].acknowledge(false); expect(status()).toBe("unavailable");
  });
});
