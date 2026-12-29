/// <reference lib="webworker" />
import { createWorker, OEM, PSM } from "tesseract.js";

const scope = self as unknown as DedicatedWorkerGlobalScope;
scope.onmessage = async (event: MessageEvent<{ image: Blob; base: string; locate?: boolean }>) => {
  let worker: Awaited<ReturnType<typeof createWorker>> | undefined;
  let failed = false;
  const fail = () => { if (!failed) { failed = true; scope.postMessage({ type: "error" }); } };
  try {
    // The official full core preserves CJK in multilingual recognition; OEM remains LSTM-only.
    // Core v7's trimmed -lstm builds misread the same mixed-model CJK fixture as Latin text.
    worker = await createWorker(["chi_sim", "eng"], OEM.LSTM_ONLY, {
      workerPath: `${event.data.base}worker.min.js`, corePath: `${event.data.base}core`, langPath: `${event.data.base}lang`,
      legacyCore: true, workerBlobURL: false, cachePath: "open-office-ocr-v7", gzip: true,
      errorHandler: fail,
      logger: message => scope.postMessage({ type: "progress", value: message.status === "recognizing text" ? `正在本地识别：${Math.round(message.progress * 100)}%` : "正在加载本地中英文识别资源…" }),
    });
    if (failed) return;
    await worker.setParameters({ tessedit_pageseg_mode: PSM.AUTO, preserve_interword_spaces: "1" });
    const result = await worker.recognize(event.data.image, {}, { text: true, blocks: !!event.data.locate });
    const words = result.data.blocks?.flatMap(block => block.paragraphs.flatMap(p =>
      p.lines.flatMap(line => line.words.map(({ text, bbox }) => ({ text: text.trim(), bbox })))));
    if (!failed) scope.postMessage({ type: "result", text: result.data.text.trim(), words });
  } catch { fail(); }
  finally { await worker?.terminate(); }
};
