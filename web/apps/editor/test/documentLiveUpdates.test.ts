import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { LoadedDocument } from "../src/runtime/loader.js";
import * as authFetchMod from "../src/auth/fetch.js";
import { subscribeDocumentRevisions } from "../src/runtime/documentLiveUpdates.js";

let stream: MockStream;
class MockStream extends EventTarget implements authFetchMod.EventStreamHandle {
  close = vi.fn();
  constructor(readonly url: string) {
    super();
    stream = this;
  }
  notify(revision: number, changedEntities: string[], structureChanged = false, artifactId = "doc") {
    this.dispatchEvent(
      new MessageEvent("revision", {
        data: JSON.stringify({ kind: "revision", revision, changedEntities, structureChanged, artifactId }),
      }),
    );
  }
}

const load = (revision: number) =>
  ({ snapshot: { artifact: { kind: "document", artifactId: "doc", revision } } }) as LoadedDocument;

function setup() {
  let revision = 1;
  const read = vi.fn(async () => load(2));
  const ready = vi.fn(() => true);
  const apply = vi.fn((loaded: LoadedDocument) => {
    revision = loaded.snapshot.artifact.revision;
  });
  const close = subscribeDocumentRevisions("doc", { currentRevision: () => revision, read, ready, apply });
  return { read, ready, apply, close };
}

beforeEach(() => {
  vi.useFakeTimers();
  vi.spyOn(authFetchMod, "openAuthenticatedEventStream").mockImplementation((url) => new MockStream(url));
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.useRealTimers();
});

describe("live document revisions", () => {
  it("loads canonical data once for overlapping notices and reconciles the complete projection for structural changes", async () => {
    const { read, apply, close } = setup();
    expect(stream.url).toContain("sinceRevision=1");
    stream.notify(7, ["ignored"], false, "other");
    stream.notify(1, ["old"]);
    expect(read).not.toHaveBeenCalled();
    read.mockResolvedValueOnce(load(2)).mockResolvedValueOnce(load(3));
    stream.notify(2, ["a"]);
    stream.notify(3, ["b"], true);
    await vi.advanceTimersByTimeAsync(500);
    expect(apply).toHaveBeenCalledTimes(1);
    expect(apply).toHaveBeenCalledWith(load(3), null);
    stream.notify(3, ["duplicate"]);
    expect(read).toHaveBeenCalledTimes(2);
    close();
    expect(stream.close).toHaveBeenCalledOnce();
  });

  it("preserves pending input before and during a remote read, then applies accumulated invalidations", async () => {
    const { read, ready, apply, close } = setup();
    ready.mockReturnValue(false);
    stream.notify(2, ["a"]);
    stream.notify(3, ["b"]);
    expect(read).not.toHaveBeenCalled();
    ready.mockReturnValue(true);
    let finish!: (value: LoadedDocument) => void;
    read.mockReturnValueOnce(new Promise((resolve) => { finish = resolve; })).mockResolvedValue(load(3));
    await vi.advanceTimersByTimeAsync(250);
    ready.mockReturnValue(false);
    finish(load(3));
    await vi.advanceTimersByTimeAsync(500);
    expect(apply).not.toHaveBeenCalled();
    ready.mockReturnValue(true);
    await vi.advanceTimersByTimeAsync(250);
    expect(apply).toHaveBeenCalledWith(load(3), ["a", "b"]);
    close();
  });

  it("retries a transient read, refreshes all blocks for a newer head and drops late reads on close", async () => {
    const { read, apply, close } = setup();
    read.mockRejectedValueOnce(new Error("offline")).mockResolvedValueOnce(load(5));
    stream.notify(2, ["a"]);
    await vi.advanceTimersByTimeAsync(600);
    expect(apply).toHaveBeenCalledWith(load(5), null);
    read.mockResolvedValueOnce(load(6));
    stream.notify(6, ["b"]);
    close();
    await vi.advanceTimersByTimeAsync(1000);
    expect(apply).toHaveBeenCalledTimes(1);
  });
});
