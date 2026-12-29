import { afterEach, describe, expect, it, vi } from "vitest";

import {
  clearTranslationCache,
  formatLanguageLabel,
  inferDefaultTargetLang,
  translateParagraphBatch,
  translateText,
} from "../src/runtime/translateService.js";

describe("translateService", () => {
  afterEach(() => {
    clearTranslationCache();
    vi.restoreAllMocks();
  });

  it("infers sensible default target languages from input script", () => {
    expect(inferDefaultTargetLang("你好，世界")).toBe("en");
    expect(inferDefaultTargetLang("Hello, world!")).toBe("zh-CN");
    expect(inferDefaultTargetLang("Meeting Minutes 2026")).toBe("zh-CN");
    expect(inferDefaultTargetLang("")).toBe("en");
  });

  it("formats language labels consistently", () => {
    expect(formatLanguageLabel("zh-CN")).toBe("简体中文");
    expect(formatLanguageLabel("zh")).toBe("简体中文");
    expect(formatLanguageLabel("en")).toBe("英语");
    expect(formatLanguageLabel("ja")).toBe("日语");
  });

  it("calls /api/translate and caches results", async () => {
    const fetchMock = vi.spyOn(globalThis, "fetch").mockResolvedValue(
      new Response(
        JSON.stringify({
          translatedText: "Hello",
          detectedSourceLang: "zh-CN",
          sourceLang: "auto",
          targetLang: "en",
          provider: "google",
        }),
        { status: 200, headers: { "Content-Type": "application/json" } },
      ),
    );

    const first = await translateText({ text: "你好", sourceLang: "auto", targetLang: "en" });
    expect(first.translatedText).toBe("Hello");
    expect(first.detectedSourceLang).toBe("zh-CN");
    expect(fetchMock).toHaveBeenCalledTimes(1);

    const second = await translateText({ text: "你好", sourceLang: "auto", targetLang: "en" });
    expect(second.translatedText).toBe("Hello");
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });

  it("never fabricates fake [EN Translation] stubs when upstream fails", async () => {
    vi.spyOn(globalThis, "fetch").mockRejectedValue(new Error("offline"));

    await expect(
      translateText({ text: "你好", sourceLang: "auto", targetLang: "en" }),
    ).rejects.toThrow(/offline|翻译服务/);
    expect(globalThis.fetch).toHaveBeenCalledTimes(1);
  });

  it.each([401, 403, 404, 503, 200])("does not forward text elsewhere after an unusable response (%i)", async status => {
    const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async () =>
      new Response(JSON.stringify({ translatedText: "  " }), { status }));
    await expect(translateText({ text: "仅做测试", sourceLang: "auto", targetLang: "en" })).rejects.toThrow();
    expect(fetch.mock.calls.map(([url]) => url)).toEqual(["/api/translate"]);
  });

  it("cancels every running translation and does not dispatch queued text", async () => {
    const controller = new AbortController();
    const fetch = vi.spyOn(globalThis, "fetch").mockImplementation((_url, init) =>
      new Promise((_resolve, reject) => init!.signal!.addEventListener("abort", () => reject(new DOMException("cancelled", "AbortError")))));
    const pending = translateParagraphBatch(["一","二","三","四","五","六"],"auto","en",controller.signal);
    controller.abort();
    await expect(pending).rejects.toMatchObject({ name: "AbortError" });
    expect(fetch).toHaveBeenCalledTimes(4);
    expect(fetch.mock.calls.every(([url, init]) => url === "/api/translate" && init?.signal?.aborted)).toBe(true);
  });

  it("translates paragraph batches preserving order", async () => {
    vi.spyOn(globalThis, "fetch").mockImplementation(async (_url, init) => {
      const body = JSON.parse(String(init?.body ?? "{}")) as { text: string };
      const map: Record<string, string> = {
        "第一段": "First paragraph",
        "第二段": "Second paragraph",
      };
      return new Response(
        JSON.stringify({
          translatedText: map[body.text] ?? body.text,
          detectedSourceLang: "zh-CN",
          sourceLang: "auto",
          targetLang: "en",
          provider: "google",
        }),
        { status: 200, headers: { "Content-Type": "application/json" } },
      );
    });

    const out = await translateParagraphBatch(["第一段", "", "第二段"], "auto", "en");
    expect(out).toEqual(["First paragraph", "", "Second paragraph"]);
  });
});
