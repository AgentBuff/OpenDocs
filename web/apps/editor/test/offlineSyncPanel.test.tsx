// @vitest-environment jsdom
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import type { OfflineArtifactSession, OfflineArtifactState } from "../src/runtime/offlineArtifactSession.js";
import { OfflineSyncPanel } from "../src/chrome/OfflineSyncPanel.js";

function render(patch: Partial<OfflineArtifactState>) {
  const state: OfflineArtifactState = {
    snapshot: {} as SnapshotEnvelope, committedSnapshot: null, loading: false, saving: false,
    offline: false, pendingCount: 0, error: null, conflicts: null, recoveryWarning: null,
    ownerId: "test", canUndo: false, canRedo: false, canUndoPending: false, canRedoPending: false,
    ...patch,
  };
  const session = { readState: () => state } as unknown as OfflineArtifactSession;
  const node = document.createElement("div");
  node.innerHTML = renderToStaticMarkup(<OfflineSyncPanel session={session} />);
  return node;
}

describe("editing errors and offline synchronization feedback", () => {
  it("does not offer a network retry for a rejected validation input with no queued transaction", () => {
    const node = render({ error: "请输入 0 到 10 的整数" });
    expect(node.querySelector('[role="alert"]')?.getAttribute("aria-label")).toBe("编辑错误");
    expect(node.textContent).toContain("请输入 0 到 10 的整数");
    expect(node.querySelector("button")).toBeNull();
  });
  it("retains retry for a queued transaction after a transport failure", () => {
    const node = render({ error: "更改已保存在本机", pendingCount: 1, offline: true });
    expect(node.querySelector('[aria-label="离线同步"]')).not.toBeNull();
    expect(node.textContent).toContain("1 项更改已保存在本机");
    expect(node.querySelector("button")?.textContent).toBe("重试同步");
  });
  it("retains recovery for an offline cached view even without pending writes", () => {
    const node = render({ offline: true });
    expect(node.textContent).toContain("正在显示本机副本");
    expect(node.querySelector("button")?.textContent).toBe("重试同步");
  });
  it("never promises a durable copy on storage failure or hides the warning", () => {
    const node = render({ offline: true, pendingCount: 2, recoveryWarning: "请保持页面打开" });
    expect(node.textContent).toContain("2 项更改等待同步");
    expect(node.textContent).toContain("请保持页面打开");
    expect(node.textContent).not.toMatch(/保存在本机|收起同步提示|下载本地草稿/);
  });
  it("stays silent during normal fast online edits so canvases never flash or jump", () => {
    const savingNode = render({ pendingCount: 1, saving: true, offline: false, error: null });
    expect(savingNode.innerHTML).toBe("");
    const queuedNode = render({ pendingCount: 1, saving: false, offline: false, error: null });
    expect(queuedNode.innerHTML).toBe("");
  });
});
