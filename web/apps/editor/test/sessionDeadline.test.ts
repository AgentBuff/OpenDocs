// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { bindAccountStorage } from "../src/auth/accountStorage.js";
import { authFetch } from "../src/auth/fetch.js";
import { isTokenExpired } from "../src/auth/jwt.js";
import { watchSessionDeadline } from "../src/auth/sessionDeadline.js";
import { clearTokenSet, getCurrentAccessToken, saveTokenSet } from "../src/auth/storage.js";

const issue = (exp: unknown) => "local." + btoa(JSON.stringify({ exp })) + ".session";
function store(token: string) {
  saveTokenSet({ tokenType: "Bearer", accessToken: token, obtainedAt: Date.now() });
  bindAccountStorage({ tenantId: "test", userId: "test" }, token);
}
beforeEach(() => {
  vi.useFakeTimers();
  vi.setSystemTime(1_800_000_000_000);
});
afterEach(() => {
  clearTokenSet();
  vi.useRealTimers();
  vi.restoreAllMocks();
});

it.each([null, "1800000900", {}, -12, 1e20])("rejects invalid expiry %j", exp => {
  expect(isTokenExpired(issue(exp))).toBe(true);
});

it("uses the active login deadline exactly once even for long-lived tokens", () => {
  const token = issue(1_803_000_000);
  store(token);
  const lock = vi.fn();
  const stop = watchSessionDeadline(token, lock);
  try {
    vi.advanceTimersByTime(2_999_999_999);
    expect(lock).not.toHaveBeenCalled();
    vi.advanceTimersByTime(1);
    window.dispatchEvent(new Event("focus"));
    expect(lock).toHaveBeenCalledTimes(1);
  } finally { stop(); }
});

it("ignores stale timers when another tab already replaced the session", () => {
  const first = issue(1_800_000_010), second = issue(1_800_000_090);
  const lock = vi.fn(clearTokenSet);
  store(first);
  const stop = watchSessionDeadline(first, lock);
  try {
    store(second);
    vi.advanceTimersByTime(11_000);
    window.dispatchEvent(new Event("online"));
    expect(lock).not.toHaveBeenCalled();
    expect(getCurrentAccessToken()).toBe(second);
  } finally { stop(); }
});

it("prevents a pending write after sleep even before a delayed timer fires", async () => {
  const token = issue(1_800_000_060);
  store(token);
  const network = vi.spyOn(globalThis, "fetch").mockRejectedValue(new Error("Unexpected network"));
  const lock = vi.fn();
  const stop = watchSessionDeadline(token, lock);
  try {
    vi.setSystemTime(1_800_000_061_000);
    await expect(authFetch("/office/api/artifacts/a/transactions", { method: "POST" })).rejects.toThrow("登录已过期");
    expect(network).not.toHaveBeenCalled();
    expect(lock).not.toHaveBeenCalled();
    document.dispatchEvent(new Event("visibilitychange"));
    expect(lock).toHaveBeenCalledTimes(1);
  } finally { stop(); }
});
