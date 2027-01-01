import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import * as authFetchMod from "../src/auth/fetch.js";
import { notifySpreadsheetRevision, openArtifactEvents, watchFileAccess, watchSpreadsheetClaims } from "../src/runtime/fileAccessUpdates.js";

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
  it("coalesces first-writer notifications by file, queues one follow-up and cancels on close", async () => {
    let release!: () => void;
    const pending = new Promise<void>(resolve => { release = resolve; });
    const refresh = vi.fn(async () => pending);
    const stop = watchSpreadsheetClaims("sheet", refresh);
    notifySpreadsheetRevision("other");
    await vi.advanceTimersByTimeAsync(200);
    expect(refresh).not.toHaveBeenCalled();
    for (let i = 0; i < 25; i++) notifySpreadsheetRevision("sheet");
    await vi.advanceTimersByTimeAsync(200);
    expect(refresh).toHaveBeenCalledTimes(1);
    for (let i = 0; i < 25; i++) notifySpreadsheetRevision("sheet");
    await vi.advanceTimersByTimeAsync(500);
    expect(refresh).toHaveBeenCalledTimes(1);
    release();
    await vi.advanceTimersByTimeAsync(200);
    expect(refresh).toHaveBeenCalledTimes(2);
    notifySpreadsheetRevision("sheet");
    stop();
    notifySpreadsheetRevision("sheet");
    await vi.advanceTimersByTimeAsync(500);
    expect(refresh).toHaveBeenCalledTimes(2);
  });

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

  it("checks only matching role and security changes across spreadsheet stream reconnections", () => {
    const check = vi.fn(async () => {});
    const stop = watchFileAccess("sheet", check);
    const send = (stream: EventTarget, data: unknown) =>
      stream.dispatchEvent(new MessageEvent("spreadsheet-access", { data: JSON.stringify(data) }));
    const first = openArtifactEvents("sheet", 1);
    const notice = { artifactId: "sheet", role: "editor", securityVersion: 0, protectionVersion: 0 };
    send(first, { ...notice, artifactId: "other" });
    send(first, { ...notice, securityVersion: -1 });
    send(first, { ...notice, role: "invalid" });
    expect(check).toHaveBeenCalledTimes(1);
    send(first, notice);
    expect(check).toHaveBeenCalledTimes(2);
    const second = openArtifactEvents("sheet", 2);
    send(second, { ...notice, protectionVersion: 1 });
    expect(check).toHaveBeenCalledTimes(2);
    send(second, { ...notice, securityVersion: 1 });
    send(second, { ...notice, securityVersion: 1, role: "viewer" });
    expect(check).toHaveBeenCalledTimes(4);
    stop();
    send(second, notice);
    expect(check).toHaveBeenCalledTimes(4);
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
