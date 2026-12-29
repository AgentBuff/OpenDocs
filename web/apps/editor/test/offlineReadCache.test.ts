import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cacheRead, cachedRead } from "../src/runtime/offlineReadCache";

const values = new Map<string, string>();
const parse = (value: unknown): { title: string } => {
  if (!value || typeof value !== "object" || !("title" in value) || typeof value.title !== "string") throw new Error("invalid metadata");
  return { title: value.title };
};
beforeEach(() => {
  values.clear();
  vi.stubGlobal("localStorage", {
    getItem: (key: string) => values.get(key) ?? null,
    setItem: (key: string, value: string) => values.set(key, value),
    removeItem: (key: string) => values.delete(key),
  });
  vi.stubGlobal("navigator", { onLine: true });
});
afterEach(() => vi.unstubAllGlobals());
describe("validated offline reads", () => {
  it("reopens a previously read record during a network outage", async () => {
    await cachedRead("meta:a", async () => ({ title: "Saved" }), parse);
    expect(await cachedRead("meta:a", async () => { throw new TypeError("network"); }, parse)).toEqual({ title: "Saved" });
  });
  it.each([401, 403, 404])("never revives a record after HTTP %i", async status => {
    cacheRead("meta:a", { title: "Saved" });
    const error = { status };
    vi.stubGlobal("navigator", { onLine: false });
    await expect(cachedRead("meta:a", async () => { throw error; }, parse)).rejects.toBe(error);
    expect(values.size).toBe(0);
  });
  it("discards cached names when an expired directory suspends access", async () => {
    cacheRead("meta:a", { title: "Saved" });
    const error = { status: 503, code: "directory_expired" };
    await expect(cachedRead("meta:a", async () => { throw error; }, parse)).rejects.toBe(error);
    expect(values.size).toBe(0);
  });
  it("does not disguise a bad request as an offline success", async () => {
    cacheRead("meta:a", { title: "Saved" });
    vi.stubGlobal("navigator", { onLine: false });
    const error = { status: 400 };
    await expect(cachedRead("meta:a", async () => { throw error; }, parse)).rejects.toBe(error);
  });
  it("validates cached data and keeps the original failure when corrupt", async () => {
    cacheRead("meta:a", { title: 17 });
    const error = new TypeError("network");
    await expect(cachedRead("meta:a", async () => { throw error; }, parse)).rejects.toBe(error);
    expect(values.size).toBe(0);
  });
  it("returns online results even when storage is full", async () => {
    vi.stubGlobal("localStorage", { setItem: () => { throw new Error("quota"); } });
    expect(await cachedRead("meta:a", async () => ({ title: "New" }), parse)).toEqual({ title: "New" });
  });
});
