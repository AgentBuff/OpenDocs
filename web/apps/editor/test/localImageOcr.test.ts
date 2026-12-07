// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { canRecognizeImageLocally, recognizeImageText } from "../src/ocr/localImageOcr.js";
class TestWorker {
  static latest: TestWorker;
  onmessage: ((event: { data: object }) => void) | null = null;
  onerror: ((event: Event) => void) | null = null;
  terminated = false;
  postMessage = vi.fn();
  constructor() { TestWorker.latest = this; }
  terminate() { this.terminated = true; }
}
beforeEach(() => { vi.stubGlobal("Worker", TestWorker); vi.stubGlobal("createImageBitmap", vi.fn()); Object.defineProperty(window, "TextDetector", { configurable: true, value: undefined }); });
afterEach(() => vi.unstubAllGlobals());
describe("local OCR worker lifecycle", () => {
  it("returns real worker output and terminates its worker tree", async () => {
    expect(canRecognizeImageLocally()).toBe(true); const progress = vi.fn();
    const result = recognizeImageText(new Blob(["image"]), new AbortController().signal, progress);
    TestWorker.latest.onmessage?.({ data: { type: "progress", value: "50%" } });
    TestWorker.latest.onmessage?.({ data: { type: "result", text: "中文 OCR" } });
    expect(await result).toBe("中文 OCR"); expect(TestWorker.latest.terminated).toBe(true); expect(progress).toHaveBeenCalledWith("50%");
    const message = TestWorker.latest.postMessage.mock.calls[0][0] as { base: string };
    expect(new URL(message.base).origin).toBe(location.origin);
  });
  it("aborts initialization immediately and never accepts late results", async () => {
    const controller = new AbortController(); const result = recognizeImageText(new Blob(), controller.signal, vi.fn()); controller.abort();
    await expect(result).rejects.toMatchObject({ name: "AbortError" }); expect(TestWorker.latest.terminated).toBe(true);
  });
  it("preserves failure semantics and rejects blank text", async () => {
    const result = recognizeImageText(new Blob(), new AbortController().signal, vi.fn()); TestWorker.latest.onmessage?.({ data: { type: "error" } });
    await expect(result).rejects.toThrow("原图已保留");
    const empty = recognizeImageText(new Blob(), new AbortController().signal, vi.fn()); TestWorker.latest.onmessage?.({ data: { type: "result", text: "" } }); await expect(empty).rejects.toThrow("未识别到文字");
  });
});
