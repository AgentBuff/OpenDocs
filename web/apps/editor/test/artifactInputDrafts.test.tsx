// @vitest-environment jsdom
import { accountStorage } from "../src/auth/accountStorage.js";
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { artifactInputDraftKeys, useArtifactInputDraft } from "../src/runtime/artifactInputDrafts.js";

const valid = (value: unknown): value is string => typeof value === "string";
let current: ReturnType<typeof useArtifactInputDraft<string>>;
function Harness({ name = "a", initial = "saved", owner = "tab" }: { name?: string; initial?: string; owner?: string }) {
  current = useArtifactInputDraft(name, initial, valid, { artifactId: "artifact", ownerId: owner });
  return <span>{current.value}</span>;
}
describe("durable input-only drafts", () => {
  let container: HTMLDivElement, root: Root;
  beforeEach(() => {
    vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
    const values = new Map<string, string>();
    vi.stubGlobal("localStorage", { get length() { return values.size; }, key: (i: number) => [...values.keys()][i] ?? null, getItem: (key: string) => values.get(key) ?? null, setItem: (key: string, value: string) => values.set(key, value), removeItem: (key: string) => values.delete(key), clear: () => values.clear() });
    container = document.createElement("div"); document.body.append(container); root = createRoot(container);
  });
  afterEach(() => { act(() => root.unmount()); container.remove(); vi.restoreAllMocks(); vi.unstubAllGlobals(); });
  const render = (props: Parameters<typeof Harness>[0] = {}) => act(() => root.render(<Harness {...props} />));
  it("persists each input before blur and restores it after remount", () => {
    render(); act(() => current.update("unblurred input"));
    expect(artifactInputDraftKeys("artifact", "tab")).toEqual(["a"]);
    act(() => root.unmount()); root = createRoot(container); render();
    expect(current.value).toBe("unblurred input"); expect(current.conflicted).toBe(false);
  });
  it("retains the original baseline and asks for a choice after remote text changes", () => {
    render(); act(() => current.update("mine")); render({ initial: "remote" });
    expect(current.value).toBe("mine"); expect(current.conflicted).toBe(true);
    act(() => current.acceptRemoteBaseline()); expect(current.conflicted).toBe(false);
    render({ initial: "another remote" }); expect(current.conflicted).toBe(true);
    act(() => current.clear()); expect(current.value).toBe("another remote");
  });
  it("does not clear typing made after an earlier save started", () => {
    render(); act(() => current.update("first")); const saved = current;
    act(() => current.update("second")); act(() => saved.clearIf("first"));
    expect(current.value).toBe("second"); expect(artifactInputDraftKeys("artifact", "tab")).toEqual(["a"]);
  });
  it("an old object's completed save cannot erase the selected object's draft", () => {
    render(); act(() => current.update("same text")); const old = current;
    render({ name: "b" }); act(() => current.update("same text")); act(() => old.clearIf("same text"));
    expect(current.value).toBe("same text"); expect(current.draft).not.toBeNull();
    expect(artifactInputDraftKeys("artifact", "tab")).toEqual(["b"]);
  });
  it("isolates live tab owners and returns canonical text when switching objects", () => {
    render(); act(() => current.update("tab one")); render({ owner: "tab-two" });
    expect(current.value).toBe("saved"); act(() => current.update("tab two"));
    render(); expect(current.value).toBe("tab one"); render({ name: "b", initial: "B" }); expect(current.value).toBe("B");
  });
  it("preserves malformed recovery bytes and protects unsaved input when storage fails", () => {
    const key = "open-office:input-draft:v1:artifact:tab:a"; accountStorage().setItem(key, "broken"); render();
    expect(current.warning).toContain("原始记录已保留"); expect(accountStorage().getItem(key)).toBe("broken");
    vi.spyOn(localStorage, "setItem").mockImplementation(() => { throw new Error("quota"); });
    act(() => current.update("not durable")); expect(current.value).toBe("not durable");
    expect(current.warning).toContain("无法保存");
    const event = new Event("beforeunload", { cancelable: true }); window.dispatchEvent(event); expect(event.defaultPrevented).toBe(true);
  });
});
