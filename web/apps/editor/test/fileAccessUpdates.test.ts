import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import * as authFetchMod from "../src/auth/fetch.js";
import { openArtifactEvents, watchFileAccess } from "../src/runtime/fileAccessUpdates.js";

class MockStream extends EventTarget implements authFetchMod.EventStreamHandle {
  constructor(readonly url: string) {
    super();
  }
  close() {}
}

beforeEach(() => {
  vi.useFakeTimers();
  vi.stubGlobal("window", Object.assign(new EventTarget(), { clearTimeout, setTimeout }));
  vi.stubGlobal("document", Object.assign(new EventTarget(), { hidden: false }));
  vi.spyOn(authFetchMod, "openAuthenticatedEventStream").mockImplementation((url) => new MockStream(url));
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe("access checks for open files", () => {
  it("limits immediate stream checks to the matching file and disposes the timer and listeners", async () => {
    const check = vi.fn(async () => {});
    const stop = watchFileAccess("doc", check);
    const active = openArtifactEvents("doc", 4);
    expect(active.url).toBe("/api/artifacts/doc/event-stream?sinceRevision=4");
    openArtifactEvents("other", 4).dispatchEvent(new Event("error"));
    expect(check).toHaveBeenCalledTimes(1);
    active.dispatchEvent(new Event("error"));
    expect(check).toHaveBeenCalledTimes(2);
    await vi.advanceTimersByTimeAsync(15_000);
    expect(check).toHaveBeenCalledTimes(3);
    stop();
    active.dispatchEvent(new Event("error"));
    window.dispatchEvent(new Event("focus"));
    window.dispatchEvent(new Event("online"));
    document.dispatchEvent(new Event("visibilitychange"));
    await vi.advanceTimersByTimeAsync(60_000);
    expect(check).toHaveBeenCalledTimes(3);
  });

  it("does not overlap periodic checks, starve slow reads or revive a stale timer", async () => {
    let release!: () => void;
    const first = new Promise<void>((resolve) => {
      release = resolve;
    });
    const check = vi.fn(async () => {}).mockReturnValueOnce(first);
    const stop = watchFileAccess("doc", check);
    await vi.advanceTimersByTimeAsync(45_000);
    expect(check).toHaveBeenCalledTimes(1);
    window.dispatchEvent(new Event("online"));
    await vi.advanceTimersByTimeAsync(10_000);
    release();
    await vi.advanceTimersByTimeAsync(5_000);
    expect(check).toHaveBeenCalledTimes(3);
    await vi.advanceTimersByTimeAsync(10_000);
    expect(check).toHaveBeenCalledTimes(3);
    document.dispatchEvent(new Event("visibilitychange"));
    expect(check).toHaveBeenCalledTimes(4);
    stop();
    await vi.advanceTimersByTimeAsync(30_000);
    expect(check).toHaveBeenCalledTimes(4);
  });
});
