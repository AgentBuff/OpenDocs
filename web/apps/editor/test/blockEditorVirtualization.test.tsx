// @vitest-environment jsdom
import { computeDocumentStats } from "../src/runtime/wordStats.js";
import { act, type ReactNode } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type SnapshotEnvelope } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../src/hooks/useBlockSession.js";
import { BlockProjectionStore } from "../src/store/blockProjectionStore.js";
import { BlockEditor } from "../src/blockEditor.js";
import { InteractionStore } from "../src/interaction/interactionStore.js";

vi.mock("../src/blocks/editorRegistry.js", () => ({ createEditorBlockRegistry: () => ({}) }));
vi.mock("../src/blocks/BlockNode.js", () => ({
  BlockNode: ({ blockId }: { blockId: string }) => <div data-block-id={blockId} />,
}));
vi.mock("../src/interaction/OverlayCoordinator.js", () => ({ OverlayCoordinator: ({ children }: { children: ReactNode }) => children }));

describe("BlockEditor virtualization lifecycle", () => {
  let container: HTMLDivElement;
  let root: Root;
  const observers: Observer[] = [];

  class Observer {
    readonly observed: Element[] = [];
    disconnected = false;
    constructor(readonly callback: IntersectionObserverCallback) { observers.push(this); }
    observe(element: Element) { this.observed.push(element); }
    disconnect() { this.disconnected = true; }
    publish(visibleIds: string[]) {
      this.callback(this.observed.map((target) => ({
        target, isIntersecting: visibleIds.includes((target as HTMLElement).dataset.virtualBlockId!),
      } as IntersectionObserverEntry)), this as unknown as IntersectionObserver);
    }
  }

  beforeEach(() => {
    observers.length = 0;
    vi.stubGlobal("IntersectionObserver", Observer);
    vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
    container = document.createElement("div");
    document.body.append(container);
    root = createRoot(container);
  });

  afterEach(() => {
    act(() => root.unmount());
    container.remove();
    vi.unstubAllGlobals();
  });

  function render(session: BlockSessionApi) {
    act(() => root.render(<main className="editor__surface--blocks"><BlockEditor session={session} /></main>));
  }

  it("waits for loading DOM to mount before installing visibility observers", () => {
    const session = largeSession();
    render(session);
    expect(container.querySelectorAll("[data-block-id]")).toHaveLength(0);
    expect(observers).toHaveLength(0);
    // The same root reference is already published during loading. Loading completion
    // must install an observer instead of leaving the fallback's 1000 mounted blocks.
    render({ ...session, state: { ...session.state, loading: false } });
    expect(observers).toHaveLength(1);
    expect(observers[0].observed).toHaveLength(1000);
    expect(container.querySelectorAll("[data-block-id]").length).toBeLessThan(80);
    act(() => observers[0].publish(["p-1", "p-2"]));
    expect(container.querySelectorAll("[data-block-id]")).toHaveLength(2);
  });

  it("observes every inserted slot even if the structure arrives before the session revision", async () => {
    const session = largeSession();
    const ready = { ...session, state: { ...session.state, loading: false } };
    ready.printProjection = () => ({
      revision: 1, footnotes: [], endnotes: [], generatedReferences: [],
      sections: [{
        sectionId: null, rootBlockIds: [...session.projection.getStructureSnapshot().root],
        pageSetup: null, header: null, footer: null, pageNumbering: null,
      }],
    });
    render(ready);
    const snapshot = structuredClone(session.snapshot!);
    if (snapshot.artifact.payload.kind !== "document") throw new Error("Expected document");
    const model = snapshot.artifact.payload.data;
    model.root.splice(1, 0, "inserted", "suffix");
    model.blocks.push(...["inserted", "suffix"].map(id => ({ ...model.blocks[0], id })));
    snapshot.artifact.revision++;
    await act(async () => { session.projection.replaceSnapshot(snapshot); });
    const current = observers[observers.length - 1];
    expect(current.observed).toHaveLength(1002);
    act(() => current.publish(["inserted", "suffix"]));
    expect(container.querySelector('[data-block-id="suffix"]')).not.toBeNull();
  });

  it("reinstalls observers after a history reload with the same roots and keeps the active block mounted", () => {
    const session = largeSession();
    const ready = { ...session, state: { ...session.state, loading: false, activeBlockId: "p-1" } };
    render(ready);
    act(() => observers[0].publish(["p-950"]));
    expect(container.querySelector('[data-block-id="p-1"]')).not.toBeNull();
    expect(container.querySelector('[data-block-id="p-950"]')).not.toBeNull();
    render({ ...ready, state: { ...ready.state, loading: true } });
    expect(observers[0].disconnected).toBe(true);
    render(ready);
    expect(observers).toHaveLength(2);
    act(() => observers[1].publish(["p-900"]));
    expect(container.querySelectorAll("[data-block-id]")).toHaveLength(2);
    expect(container.querySelector('[data-block-id="p-1"]')).not.toBeNull();
    expect(container.querySelector('[data-block-id="p-900"]')).not.toBeNull();
  });

  it("mounts the entire document for printing and restores the visible viewport afterwards", () => {
    const session = largeSession();
    render({ ...session, state: { ...session.state, loading: false } });
    act(() => observers[0].publish(["p-950"]));
    act(() => { window.dispatchEvent(new Event("beforeprint")); });
    expect(container.querySelectorAll("[data-block-id]")).toHaveLength(1000);
    act(() => { window.dispatchEvent(new Event("afterprint")); });
    expect(container.querySelectorAll("[data-block-id]").length).toBeLessThan(80);
  });

  it("restores history focus in the mounted, unlocked DOM commit", () => {
    const session = largeSession();
    const restore = vi.fn((stage: HTMLElement) => {
      expect(stage.isConnected).toBe(true);
      expect(stage.querySelector('[data-block-id="p-1"]')).not.toBeNull();
    });
    session.restoreHistoryFocus = restore;
    render(session);
    expect(restore).not.toHaveBeenCalled();
    render({ ...session, state: { ...session.state, loading: false, editingLocked: true } });
    expect(restore).not.toHaveBeenCalled();
    render({ ...session, state: { ...session.state, loading: false, editingLocked: false } });
    expect(restore).toHaveBeenCalledOnce();
  });

  it("keeps document selection explicit while scrolling without mounting the full document", () => {
    const session = largeSession();
    const interaction = new InteractionStore();
    act(() => root.render(<main className="editor__surface--blocks"><BlockEditor session={{ ...session, state: { ...session.state, loading: false } }} interaction={interaction} /></main>));
    act(() => interaction.select({ kind: "document" }));
    expect(container.querySelector(".block-editor__stage")?.getAttribute("data-document-selected")).toBe("true");
    expect(container.querySelectorAll("[data-block-id]").length).toBeLessThan(80);
    act(() => observers[0].publish(["p-999"]));
    expect(interaction.getSnapshot()).toEqual({ kind: "document" });
    expect(container.querySelectorAll("[data-block-id]")).toHaveLength(1);
  });
});

function largeSession(): BlockSessionApi {
  const blocks = Array.from({ length: 1000 }, (_, index) => ({
    id: `p-${index + 1}`, kind: { type: "paragraph" },
    presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
    content: { text: `Block ${index}`, runs: [] }, children: [], data: { type: "none" },
  } satisfies DocumentBlock));
  const snapshot: SnapshotEnvelope = {
    protocolVersion: 1,
    artifact: {
      format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION,
      artifactId: "large", revision: 1, kind: "document",
      payload: { kind: "document", data: { root: blocks.map((block) => block.id), blocks, pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } },
    },
  };
  return {
    snapshot, projection: new BlockProjectionStore(snapshot), printProjection: () => null, restoreHistoryFocus: vi.fn(),
    state: { loading: true, activeBlockId: null, error: null, dirty: false, saving: false, revision: 1, stats: computeDocumentStats(snapshot.artifact.payload.kind === "document" ? snapshot.artifact.payload.data : null), blockCount: 1000, canUndo: false, canRedo: false, editingLocked: false, conflicts: null, recoveryWarning: null },
  } as unknown as BlockSessionApi;
}
