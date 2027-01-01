// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  getOfficeBasePath,
  isOfficeGatewaySubpath,
  prefixOfficeApiUrl,
  rewriteOfficeApiInput,
  stripOfficeApiPrefix,
} from "../src/runtime/officeBase.js";
import { resolveAllowedStudioOrigins } from "../src/studioBridge.js";
import { parseAbUri } from "@agentbuff/shell";
import { buildOfficeAgentContext, clearLegacyOfficeSelection } from "../src/runtime/agentContext.js";

describe("Office gateway subpath & API prefixing", () => {
  afterEach(() => {
    window.history.replaceState(null, "", "/");
  });

  it("keeps root paths unchanged on standalone port", () => {
    window.history.replaceState(null, "", "/?doc=123");
    expect(getOfficeBasePath()).toBe("");
    expect(isOfficeGatewaySubpath()).toBe(false);
    expect(prefixOfficeApiUrl("/api/artifacts")).toBe("/api/artifacts");
  });

  it("prefixes /api requests with /office when mounted under /office", () => {
    window.history.replaceState(null, "", "/office/?doc=123");
    expect(getOfficeBasePath()).toBe("/office");
    expect(isOfficeGatewaySubpath()).toBe(true);
    expect(prefixOfficeApiUrl("/api/artifacts")).toBe("/office/api/artifacts");
    expect(rewriteOfficeApiInput("/api/auth/me")).toBe("/office/api/auth/me");
    expect(stripOfficeApiPrefix("/office/api/artifacts/1")).toBe("/api/artifacts/1");
  });

  it("limits the gateway worker to the Office path and keeps document URLs", async () => {
    vi.resetModules();
    window.history.replaceState(null, "", "/office?doc=123#A1");
    delete document.documentElement.dataset.offlineShell;
    const register = vi.fn().mockRejectedValue(new Error('registration denied'));
    vi.stubGlobal("isSecureContext", true);
    vi.stubGlobal("navigator", { serviceWorker: { register } });
    const { registerOfflineShell } = await import("../src/offline/registerOfflineShell.js");
    await registerOfflineShell();
    expect(register).toHaveBeenCalledWith("/office/oo-offline-worker.js", { scope: "/office/", updateViaCache: "none" });
    expect(location.pathname + location.search + location.hash).toBe("/office/?doc=123#A1");
    expect(document.documentElement.dataset.offlineShell).toBe("unavailable");
    vi.unstubAllGlobals();
  });
});

describe("Mainline Studio origin allowlist", () => {
  it("accepts standalone Studio :5175, same-origin gateway :8000, and custom configured origins", () => {
    const origins = resolveAllowedStudioOrigins("http://127.0.0.1:5175,https://studio.example.com");
    expect(origins).toContain("http://127.0.0.1:5175");
    expect(origins).toContain("http://127.0.0.1:8000");
    expect(origins).toContain("https://studio.example.com");
  });
});

describe("Multi-format AgentContextBridge URIs", () => {
  it("builds canonical ab:// URIs across all 5 Office formats", () => {
    const cases = [
      { format: "doc" as const, anchor: "para-3", expected: "ab://acme/office/doc/id-1#para-3" },
      { format: "sheet" as const, anchor: "B2:D12", expected: "ab://acme/office/sheet/id-2#B2%3AD12" },
      { format: "deck" as const, anchor: "slide-4", expected: "ab://acme/office/deck/id-3#slide-4" },
      { format: "mindmap" as const, anchor: "node-n9", expected: "ab://acme/office/mindmap/id-4#node-n9" },
      { format: "whiteboard" as const, anchor: "obj-sticky1", expected: "ab://acme/office/whiteboard/id-5#obj-sticky1" },
    ];
    for (const [idx, item] of cases.entries()) {
      const payload = buildOfficeAgentContext({
        tenant: "acme",
        format: item.format,
        artifactId: `id-${idx + 1}`,
        anchor: item.anchor,
        title: `Test ${item.format}`,
        selectionText: "sample",
      });
      expect(payload.uri).toBe(item.expected);
      const parsed = parseAbUri(payload.uri);
      expect(parsed?.tenant).toBe("acme");
      expect(parsed?.app).toBe("office");
      expect(parsed?.kind).toBe(item.format);
      expect(parsed?.anchor).toBe(item.anchor);
      expect(payload.app).toBe("office");
      expect(payload.kind).toBe(item.format);
    }
  });
});

it("removes only old Office handoffs from shared storage", () => {
  const key = "agentbuff.pending_agent_context";
  try {
    localStorage.setItem(key, JSON.stringify({ app: "office", selectionText: "DEMO-2027" }));
    clearLegacyOfficeSelection();
    expect(localStorage.getItem(key)).toBeNull();
    const other = JSON.stringify({ app: "frame", title: "Frame" });
    localStorage.setItem(key, other);
    clearLegacyOfficeSelection();
    expect(localStorage.getItem(key)).toBe(other);
  } finally {
    localStorage.removeItem(key);
  }
});
