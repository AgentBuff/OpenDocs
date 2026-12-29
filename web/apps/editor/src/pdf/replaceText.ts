import { overlapsField, type FormPlan, type Widget } from "./formFields.js";
import {
  OPS,
  PermissionFlag,
  type PDFDocumentProxy,
  type PDFPageProxy,
} from "pdfjs-dist";
import { pageBudget } from "./pdfTools.js";
import { ReplacementFile, type ReplacementLine } from "./replacementFile.js";

import { textTargets, shownText, type TextTarget } from "./textTargets.js";

export async function replacementLines(
  doc: PDFDocumentProxy,
  n: number,
  allowEmpty = false,
) {
  const permissions = await doc.getPermissions();
  if (
    permissions &&
    (!permissions.has(PermissionFlag.MODIFY_CONTENTS) ||
      !permissions.has(PermissionFlag.COPY))
  )
    throw new Error("此 PDF 禁止修改或复制。");
  if (doc.numPages > 50) throw new Error("替换副本暂支持最多 50 页的文件。");
  const lines = await textTargets(await doc.getPage(n));
  if (!lines.length && !allowEmpty)
    throw new Error(
      "本页未找到可独立替换的横排文字。扫描图和拆分绘制的文字暂不支持。",
    );
  return lines;
}

async function paint(
  page: PDFPageProxy,
  canvas: HTMLCanvasElement,
  signal: AbortSignal,
  widgets: Widget[],
  remove?: TextTarget,
) {
  const viewport = page.getViewport({ scale: 2 });
  const w = Math.ceil(viewport.width),
    h = Math.ceil(viewport.height);
  pageBudget(w, h);
  canvas.width = w;
  canvas.height = h;
  const formIds = new Set(widgets.map((w) => w.id));
  let insideWidget = false;
  let removed = 0;
  signal.throwIfAborted();
  const job = page.render({
    canvas,
    viewport,
    background: "white",
    operationsFilter:
      !remove && !formIds.size
        ? undefined
        : (i, ops) => {
            // Skip only the appearances we rebuild. Keep unrelated annotations
            // (including masks) painted, even when they follow a form field.
            if (ops.fnArray[i] === OPS.beginAnnotation)
              insideWidget = formIds.has(ops.argsArray[i]?.[0]);
            if (insideWidget) {
              if (ops.fnArray[i] === OPS.endAnnotation) insideWidget = false;
              return false;
            }
            if (
              !remove ||
              i !== remove.operator ||
              ops.fnArray[i] !== OPS.showText ||
              shownText(ops.argsArray[i]) !== remove.text
            )
              return true;
            removed++;
            return false;
          },
  });
  const stop = () => job.cancel();
  signal.addEventListener("abort", stop, { once: true });
  try {
    await job.promise;
    if (insideWidget) throw new Error("表单绘制范围异常，未生成副本。");
    if (remove && removed !== 1)
      throw new Error("无法唯一定位原文字，未生成副本。");
  } finally {
    signal.removeEventListener("abort", stop);
  }
}

// Skipping a showText operator can shift the following glyphs if the PDF
// relies on its cursor advance. Compare the whole page in bounded strips.
function removalMatches(
  original: HTMLCanvasElement,
  result: HTMLCanvasElement,
  line: TextTarget,
  requireInk = false,
) {
  const a = original.getContext("2d")!,
    b = result.getContext("2d")!;
  const ink = requireInk && line.ink ? new Uint8Array(result.width) : undefined;
  if (requireInk && !ink) return false;
  let changed = false;
  for (let top = 0; top < result.height; top += 128) {
    const rows = Math.min(128, result.height - top);
    const old = new Uint32Array(
      a.getImageData(0, top, result.width, rows).data.buffer,
    );
    const next = new Uint32Array(
      b.getImageData(0, top, result.width, rows).data.buffer,
    );
    for (let i = 0; i < old.length; i++) {
      if (old[i] === next[i]) continue;
      const x = (i % result.width) / 2,
        y = (top + Math.floor(i / result.width)) / 2;
      if (
        x < line.x - 2 ||
        x > line.x + line.width + 2 ||
        y < line.y - line.size * 1.2 ||
        y > line.y + line.size * 0.4
      )
        return false;
      changed = true;
      if (ink) ink[i % result.width] = 1;
    }
  }
  if (ink && line.ink) {
    for (const [a, b] of line.ink) {
      const start = Math.max(0, Math.floor(2 * (line.x + line.width * a)));
      const end = Math.min(
        ink.length,
        Math.ceil(2 * (line.x + line.width * b)),
      );
      if (!ink.subarray(start, end).includes(1)) return false;
    }
  }
  return changed;
}

// Do not copy the source text layer wholesale. Hidden OCR, off-page text and
// covered operators can contain information absent from the rendered page.
// Only index a run whose individual omission changes pixels inside its box.
async function checkPage(
  doc: PDFDocumentProxy,
  n: number,
  page: PDFPageProxy,
  result: HTMLCanvasElement,
  removed: TextTarget | undefined,
  widgets: Widget[],
  signal: AbortSignal,
  budget: { pixels: number; probes: number } | null,
) {
  const retained: ReplacementLine[] = [];
  const original = removed ? document.createElement("canvas") : result;
  const probe = document.createElement("canvas");
  try {
    if (removed) {
      await paint(page, original, signal, widgets);
      if (!removalMatches(original, result, removed))
        throw new Error("无法确认原文字已单独移除，未生成副本。");
    }
    if (!budget) return retained;
    const pixels = result.width * result.height;
    if (!budget.probes || budget.pixels < pixels) return retained;
    for (const line of await replacementLines(doc, n, true)) {
      signal.throwIfAborted();
      if (
        overlapsField(line, widgets) ||
        line.operator === removed?.operator ||
        Array.from(line.text).length > 224 ||
        /[\p{Cc}\p{Cf}\p{Cs}]/u.test(line.text)
      )
        continue;
      if (
        removed &&
        line.x < removed.x + removed.width &&
        removed.x < line.x + line.width &&
        line.y - line.size < removed.y &&
        removed.y - removed.size < line.y
      )
        continue;
      if (!budget.probes || budget.pixels < pixels) break;
      budget.probes--;
      budget.pixels -= pixels;
      await paint(page, probe, signal, widgets, line);
      if (removalMatches(original, probe, line, true)) retained.push(line);
    }
    return retained;
  } finally {
    if (removed) original.width = original.height = 0;
    probe.width = probe.height = 0;
  }
}

export async function replaceText(
  doc: PDFDocumentProxy,
  n: number,
  line: TextTarget,
  text: string,
  signal: AbortSignal,
  check: () => Promise<void>,
  progress: (page: number) => void,
  preserveSearch = false,
  form?: FormPlan,
) {
  await check();
  signal.throwIfAborted();
  if (form && overlapsField(line, form.pages[n - 1]!))
    throw new Error("原文与表单位置重叠，请选择其他文字。");
  const file = new ReplacementFile(form);
  const budget = preserveSearch ? { pixels: 150_000_000, probes: 128 } : null;
  for (let i = 1; i <= doc.numPages; i++) {
    if (i > 1 && (i === n || i % 5 === 0)) await check();
    signal.throwIfAborted();
    progress(i);
    const page = await doc.getPage(i);
    const canvas = document.createElement("canvas");
    try {
      const widgets = form?.pages[i - 1] ?? [];
      await paint(page, canvas, signal, widgets, i === n ? line : undefined);
      const retained = await checkPage(
        doc,
        i,
        page,
        canvas,
        i === n ? line : undefined,
        widgets,
        signal,
        budget,
      );
      signal.throwIfAborted();
      const jpeg = await new Promise<Blob>((ok, fail) =>
        canvas.toBlob(
          (blob) =>
            blob?.type === "image/jpeg"
              ? ok(blob)
              : fail(new Error("页面转换失败。")),
          "image/jpeg",
          0.96,
        ),
      );
      const { width, height } = page.getViewport({ scale: 1 });
      file.page(
        width,
        height,
        canvas,
        new Uint8Array(await jpeg.arrayBuffer()),
        i === n ? { ...line, text } : undefined,
        retained,
      );
    } finally {
      canvas.width = canvas.height = 0;
      page.cleanup();
    }
  }
  const result = file.finish();
  await check();
  signal.throwIfAborted();
  return result;
}
