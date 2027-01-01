// @vitest-environment jsdom
import { beforeEach, describe, expect, it, vi } from "vitest";
import { accountStorage, bindAccountStorage } from "../src/auth/accountStorage.js";
import { authFetch } from "../src/auth/fetch.js";
import { clearTokenSet, saveTokenSet } from "../src/auth/storage.js";
import { cachedRead } from "../src/runtime/offlineReadCache.js";

const original = { userId: "alice", tenantId: "work" };
const key = "open-office:offline-artifact:v1:book:tab";
let sequence = 0;
function login(actor = original, issuer = "office") {
  const token = "test." + btoa(JSON.stringify({ iss: issuer, sub: actor.userId, tid: actor.tenantId })) + "." + ++sequence;
  saveTokenSet({ accessToken: token, tokenType: "Bearer", obtainedAt: Date.now() });
  bindAccountStorage(actor, token);
  return accountStorage();
}
beforeEach(() => {
  localStorage.clear();
  history.replaceState(null, "", "/");
});
describe("offline data follows the verified account", () => {
  it("keeps every draft family private across owners, tenants, issuers and gateway paths", () => {
    const keys = [key, "open-office:input-draft:v1:book:tab:spreadsheet", "open-office:offline-snapshot:v1:book",
      "open-office:title-draft:v1:book:tab", "open-office:review-draft:v1:book:tab", "open-office:review-cache:v2:book",
      "open-office:document-draft:v1:book:tab:base:1", "open-office:offline-read:v1:artifact-list", "oo:doc-protection:book"];
    const names = (store: Storage) => Array.from({ length: store.length }, (_, i) => store.key(i)).filter(Boolean).sort();
    localStorage.setItem(key, "legacy");
    const first = login();
    expect(first.getItem(key)).toBeNull();
    for (const k of keys) first.setItem(k, "private");
    expect(names(first)).toEqual(keys.slice().sort());
    const other = login({ userId: "bob", tenantId: "work" });
    for (const k of keys) expect(other.getItem(k)).toBeNull();
    other.setItem(key, "separate");
    expect(names(other)).toEqual([key]);
    expect(names(login({ ...original, tenantId: "other" }))).toEqual([]);
    expect(names(login(original, "another-issuer"))).toEqual([]);
    history.replaceState(null, "", "/office/");
    expect(names(login())).toEqual([]);
    history.replaceState(null, "", "/");
    const renewed = login();
    for (const k of keys) expect(renewed.getItem(k)).toBe("private");
    renewed.clear();
    expect(names(renewed)).toEqual([]);
    expect(localStorage.getItem(key)).toBe("legacy");
    expect(login({ userId: "bob", tenantId: "work" }).getItem(key)).toBe("separate");
  });
  it("never consumes the previous account's file list or late response", async () => {
    login();
    const parse = (v: unknown) => String(v);
    const outage = async () => { throw new TypeError("offline"); };
    await cachedRead("artifact-list", async () => "old", parse);
    let finish!: (s: string) => void;
    const late = cachedRead("artifact-list", () => new Promise<string>(resolve => { finish = resolve; }), parse);
    login({ ...original, tenantId: "other" });
    await expect(cachedRead("artifact-list", outage, parse)).rejects.toThrow("offline");
    await cachedRead("artifact-list", async () => "new", parse);
    finish("private");
    await expect(late).rejects.toThrow("登录账号已更改");
    expect(await cachedRead("artifact-list", outage, parse)).toBe("new");
    login();
    expect(await cachedRead("artifact-list", outage, parse)).toBe("old");
  });
  it("blocks the old editor before the storage event arrives and never stores the bearer in a draft key", async () => {
    login().setItem(key, "draft");
    const api = vi.spyOn(globalThis, "fetch").mockRejectedValue(new Error("unexpected network"));
    try {
      const bearer = JSON.parse(localStorage.getItem("agentbuff.office.oidc.tokens.v1")!).accessToken;
      expect(Object.keys(localStorage).join("|")).not.toContain(bearer);
      saveTokenSet({ accessToken: "changed", tokenType: "Bearer", obtainedAt: Date.now() });
      expect(accountStorage().getItem(key)).toBeNull();
      await expect(authFetch("/api/artifacts/book/transactions", { method: "POST" })).rejects.toThrow("登录账号已更改");
      clearTokenSet();
      await expect(authFetch("/office/api/artifacts/book/transactions", { method: "POST" })).rejects.toThrow("登录账号已更改");
      expect(api).not.toHaveBeenCalled();
    } finally { api.mockRestore(); }
  });
});
