type TextDetectorConstructor = new () => { detect(source: ImageBitmapSource): Promise<Array<{ rawValue: string }>> };
const aborted = () => new DOMException("已取消图片文字识别", "AbortError");
export function canRecognizeImageLocally(): boolean { return typeof Worker !== "undefined" && typeof WebAssembly !== "undefined" && typeof createImageBitmap === "function"; }

export type OcrWord = { text: string; bbox: { x0: number; y0: number; x1: number; y1: number } };

export async function recognizeWords(source: Blob, signal: AbortSignal, progress: (value: string) => void) {
  const words: OcrWord[] = [];
  await fallback(source, signal, progress, words);
  return words;
}

/** Terminate the parent worker on cancellation, including during Tesseract startup. */
function fallback(source: Blob, signal: AbortSignal, progress: (value: string) => void, words?: OcrWord[]): Promise<string> {
  return new Promise((resolve, reject) => {
    if (signal.aborted) { reject(aborted()); return; }
    const worker = new Worker(new URL("./localImageOcr.worker.ts", import.meta.url), { type: "module" });
    const finish = (error: Error | null, text = "") => { clearTimeout(timeout); signal.removeEventListener("abort", cancel); worker.terminate(); if (error) reject(error); else resolve(text); };
    const cancel = () => finish(aborted());
    const failure = () => finish(new Error("本地文字识别失败，原图已保留。请检查识别资源是否已加载，或重连后重试。"));
    const timeout = setTimeout(failure, 120_000);
    signal.addEventListener("abort", cancel, { once: true });
    worker.onmessage = (event: MessageEvent<{ type: string; text?: string; value?: string; words?: OcrWord[] }>) => {
      if (event.data.type === "result") {
        if (words) for (const word of event.data.words ?? []) words.push(word);
        finish(null, event.data.text ?? "");
      }
      else if (event.data.type === "error") failure();
      else if (event.data.type === "progress") progress(event.data.value ?? "正在本地识别…");
    };
    worker.onerror = event => { event.preventDefault(); failure(); };
    worker.postMessage({ image: source, locate: !!words, base: new URL("/ocr/v7/", location.origin).href });
  });
}

/** Image bytes remain inside this browser. Every model/script URL is same-origin. */
export async function recognizeImageText(source: Blob, signal: AbortSignal, progress: (value: string) => void, allowEmpty = false): Promise<string> {
  if (signal.aborted) throw aborted();
  const Detector = (window as typeof window & { TextDetector?: TextDetectorConstructor }).TextDetector;
  if (Detector) {
    progress("正在本地识别图片文字…");
    const bitmap = await createImageBitmap(source);
    if (signal.aborted) { bitmap.close(); throw aborted(); }
    let cancel = () => {};
    const cancellation = new Promise<never>((_, reject) => { cancel = () => reject(aborted()); signal.addEventListener("abort", cancel, { once: true }); });
    try {
      const results = await Promise.race([new Detector().detect(bitmap), cancellation]);
      const text = results.map(item => item.rawValue.trim()).filter(Boolean).join("\n");
      if (signal.aborted) throw aborted();
      if (text) return text;
    } catch (error) { if (signal.aborted) throw error; }
    finally { signal.removeEventListener("abort", cancel); bitmap.close(); }
  }
  if (signal.aborted) throw aborted();
  progress("正在加载本地中英文识别资源…");
  const text = await fallback(source, signal, progress);
  if (!text && !allowEmpty) throw new Error("图片中未识别到文字，请换用清晰的中英文图片。");
  return text;
}
