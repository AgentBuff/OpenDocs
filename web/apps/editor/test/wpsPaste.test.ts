// @vitest-environment jsdom
import { createHash } from "node:crypto";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { hasWpsPictures, originalWpsMarkup, resolveWpsPictures } from "../src/interaction/wpsPaste.js";

import { clearTokenSet, getCurrentAccessToken, saveTokenSet } from "../src/auth/storage.js";

const raw = '<p class="MsoNormal">示例<img src="file:////temp/wps01.jpg"></p>';
const filtered = '<p>示例<img src="file:///temp/wps01.jpg"></p>';
function mockClipboard(html: string, plain = "示例") {
  const read = vi.fn(async () => [{
    types: ["text/plain", "text/html"],
    getType: async (type: string) => new Blob([type === "text/html" ? html : plain]),
  }]);
  vi.stubGlobal("navigator", { clipboard: { read } });
  return read;
}

describe("local WPS paste", () => {
  const login = (accessToken: string) => saveTokenSet({ accessToken, tokenType: "Bearer", obtainedAt: Date.now() });
  const digest = createHash("sha256").update(raw).digest("hex");
  const converted = () => new Response("converted", { headers: { "x-office-paste-sha256": digest } });
  beforeEach(() => login("test-actor"));
  afterEach(() => { vi.unstubAllGlobals(); clearTokenSet(); });
  it("leaves text, arbitrary paths and embedded images alone", async () => {
    const read = mockClipboard(raw);
    const send = vi.fn();
    vi.stubGlobal("fetch", send);
    for (const html of ["示例", '<img src="file:///test.jpg">', '<img src="https://site/wps01.png">', '<img src="data:image/png;base64,AA==">']) {
      expect(hasWpsPictures(html)).toBe(false);
      expect(await originalWpsMarkup(html, "")).toBe(html);
      expect(await resolveWpsPictures(html, "doc")).toBe(html);
    }
    expect(read).not.toHaveBeenCalled();
    expect(send).not.toHaveBeenCalled();
  });
  it("binds menu paste to the same text and ordered image URLs", async () => {
    const read = mockClipboard(raw);
    expect(await originalWpsMarkup(filtered, "示例")).toBe(raw);
    expect(read).toHaveBeenCalledWith({ unsanitized: ["text/html"] });
    await expect(originalWpsMarkup(filtered, "另一段")).rejects.toThrow("已变化");
    const two = raw.replace("wps01", "wps02");
    mockClipboard(two + raw);
    await expect(originalWpsMarkup(raw + two, "示例")).rejects.toThrow("已变化");
  });
  it("sends only the digest and destination document ID and rejects stale copies", async () => {
    const send = vi.fn<typeof fetch>().mockResolvedValueOnce(converted()).mockResolvedValueOnce(new Response("", { status: 409 }));
    vi.stubGlobal("fetch", send);
    expect(await resolveWpsPictures(raw, "doc")).toBe("converted");
    const [url, options] = send.mock.calls[0];
    expect(url).toBe("/api/local/wps-paste");
    expect(options?.body).toBeUndefined();
    expect(Object.fromEntries(new Headers(options?.headers))).toEqual({
      authorization: "Bearer test-actor",
      "x-office-paste-sha256": createHash("sha256").update(raw).digest("hex"),
      "x-office-paste-document": "doc",
    });
    expect(options).toMatchObject({ mode: "same-origin", redirect: "error", cache: "no-store", method: "POST" });
    await expect(resolveWpsPictures(raw, "doc")).rejects.toThrow("原文已保留");
  });
  it("rejects a successful fallback page unrelated to the copy", async () => {
    vi.stubGlobal("fetch", vi.fn().mockResolvedValue(new Response("<html>login</html>")));
    await expect(resolveWpsPictures(raw, "doc")).rejects.toThrow("原文已保留");
  });
  it.each([200, 401])("ignores delayed %i after the active account changes", async status => {
    vi.stubGlobal("fetch", vi.fn(async () => {
      login("replacement");
      return status === 200 ? converted() : new Response("", { status });
    }));
    await expect(resolveWpsPictures(raw, "doc")).rejects.toThrow("账号已变化");
    expect(getCurrentAccessToken()).toBe("replacement");
  });
  it("never returns the body of a denied paste", async () => {
    vi.stubGlobal("fetch", vi.fn().mockResolvedValue(new Response("hidden", { status: 403 })));
    await expect(resolveWpsPictures(raw, "doc")).rejects.toThrow("没有编辑权限");
  });
});
