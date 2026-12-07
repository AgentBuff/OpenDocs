// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ArtifactCapabilities } from "../src/hooks/useArtifactCapabilities.js";

const catalog = {
  protocolVersion: 1, contractVersion: 1,
  transport: { snapshotEndpoint: "/api/artifacts/{artifactId}/snapshot", transactionEndpoint: "/api/artifacts/{artifactId}/transactions", revisionHeader: "If-Match", idempotencyHeader: "x-transaction-id" },
  artifacts: [{ kind: "spreadsheet", namespace: "spreadsheet", features: { edit: "stable", history: "stable", projection: "stable", import: "stable", export: "stable", assets: "stable", presence: "stable" }, commands: [{ typeId: "spreadsheet.history", scope: "artifact", requiresRevision: true, supportsIdempotency: true }] }],
};
const fetcher = vi.fn<typeof fetch>();
let useArtifactCapabilities: typeof import("../src/hooks/useArtifactCapabilities.js").useArtifactCapabilities;
let current: ArtifactCapabilities;
function Harness() { current = useArtifactCapabilities("spreadsheet"); return <button disabled={!current.availableCapabilities.has("spreadsheet.history")}>重做</button>; }

describe("artifact capability recovery", () => {
  let container: HTMLDivElement, root: Root;
  beforeAll(async () => {
    vi.stubGlobal("fetch", fetcher);
    ({ useArtifactCapabilities } = await import("../src/hooks/useArtifactCapabilities.js"));
  });
  beforeEach(() => {
    vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
    const values = new Map<string, string>();
    vi.stubGlobal("localStorage", { getItem: (key: string) => values.get(key) ?? null, setItem: (key: string, value: string) => values.set(key, value), removeItem: (key: string) => values.delete(key) });
    fetcher.mockReset(); fetcher.mockResolvedValue(new Response(JSON.stringify(catalog), { status: 200 }));
    container = document.createElement("div"); document.body.append(container); root = createRoot(container);
  });
  afterEach(() => { act(() => root.unmount()); container.remove(); });
  afterAll(() => vi.unstubAllGlobals());
  const render = () => act(async () => { root.render(<Harness />); });
  const remount = async () => { act(() => root.unmount()); root = createRoot(container); await render(); };

  it("keeps previously advertised history available after an offline reload", async () => {
    await render();
    expect(current.capabilitiesLoaded).toBe(true);
    expect(current.availableCapabilities.has("spreadsheet.history")).toBe(true);
    fetcher.mockRejectedValue(new TypeError("Failed to fetch"));
    await remount();
    expect(current.capabilitiesError).toBeNull();
    expect(current.availableCapabilities.has("spreadsheet.history")).toBe(true);
    expect(container.querySelector("button")?.disabled).toBe(false);
  });
  it("clears the cached catalog and keeps controls disabled after HTTP 403", async () => {
    await render();
    fetcher.mockResolvedValue(new Response(JSON.stringify({ error: "forbidden" }), { status: 403 }));
    await remount();
    expect(current.capabilitiesLoaded).toBe(true);
    expect(current.capabilitiesError).toBeTruthy();
    expect(current.availableCapabilities.size).toBe(0);
    expect(container.querySelector("button")?.disabled).toBe(true);
    expect(localStorage.getItem("open-office:offline-read:v1:capabilities")).toBeNull();
  });
});
