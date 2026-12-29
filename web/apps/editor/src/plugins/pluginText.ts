import type { DocumentCommand, DocumentModel, DocumentBlock } from "@open-office/schema/artifact";
import { makeBlock } from "../toolbar/documentBulkOps.js";

export function documentText(model: DocumentModel) {
  const blocks = new Map(model.blocks.map((b) => [b.id, b]));
  const values: string[] = [];
  const pending = model.root.slice().reverse();
  while (pending.length) {
    const b = blocks.get(pending.pop()!);
    if (!b) continue;
    if (b.content?.text) values.push(b.content.text);
    if (b.data.type === "table")
      for (const r of b.data.data.rows) values.push(r.cells.map((c) => c.content.text).join("\t"));
    for (let i = b.children.length - 1; i >= 0; i--) pending.push(b.children[i]);
  }
  return values.join("\n");
}
const common = new Set(
  "的 一 在 与 为 及 并 将 和 是 有 了 到 上 下 中 从 我 你 他 她 也 不 都 就 等 我们 要求 需要 熟悉 能够 负责 相关 具备 具有 以及 优先 的人 the to for of in on at a an and with is or".split(
    " ",
  ),
);
// Keep punctuation in technical skills like C++, C# and Node.js.
function* terms(text: string) {
  const segmenter = typeof Intl.Segmenter === "function" ? new Intl.Segmenter("zh-CN", { granularity: "word" }) : null;
  for (const part of text.split(/([A-Za-z][A-Za-z0-9]*(?:\.[A-Za-z0-9]+)*(?:\+\+|#)?)/u)) {
    if (!part) continue;
    if (/^[a-z]/i.test(part)) yield part;
    else if (segmenter) {
      for (const token of segmenter.segment(part)) if (token.isWordLike) yield token.segment;
    } else yield* part.match(/[\p{L}\p{N}]+/gu) ?? [];
  }
}
export function wordCounts(text: string, exclude = "", limit = 40) {
  const skip = new Set(exclude.toLowerCase().split(/[\s,，、]+/));
  const counts = new Map<string, { word: string; count: number }>();
  for (const word of terms(text)) {
    const key = word.toLowerCase();
    if (skip.has(key) || common.has(key) || /^\d+$/.test(key) || word.length > 40) continue;
    const item = counts.get(key);
    if (item) item.count++;
    else counts.set(key, { word, count: 1 });
  }
  return [...counts.values()].sort((a, b) => b.count - a.count).slice(0, limit);
}

export function keywordMatch(resume: string, requirements: string) {
  const keys = wordCounts(requirements, "", 80).map((x) => x.word);
  const existing = new Set(wordCounts(resume, "", Infinity).map((x) => x.word.toLowerCase()));
  const found = keys.filter((x) => existing.has(x.toLowerCase()));
  const missing = keys.filter((x) => !existing.has(x.toLowerCase()));
  const ratio = keys.length ? Math.round((found.length / keys.length) * 100) : 0;
  return {
    found,
    missing,
    ratio,
    summary: keys.length
      ? [
          "岗位关键词覆盖率 " + ratio + "%（" + found.length + "/" + keys.length + "）",
          "已出现：" + (found.join("、") || "无"),
          "未出现：" + (missing.join("、") || "无"),
        ].join("\n")
      : "",
  };
}

export function polishResume(text: string) {
  const lines = text
    .replace(/\r\n?/g, "\n")
    .split("\n")
    .map((line) =>
      line
        .trim()
        .replace(/[\t \u3000]+/gu, " ")
        .replace(/^[-*●•▪]\s*/u, "• ")
        .replace(/^(• )?(?:本人|我)(?:曾经|曾)?(?=负责|参与|主导|完成|设计|开发|带领|推动|协助|维护|管理)/u, "$1")
        .replace(/([\p{Script=Han}]) +(?=[\p{Script=Han}，。、；：])/gu, "$1")
        .replace(/\s+([,.;:!?])/g, "$1"),
    );
  return lines
    .join("\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

export type Draft = { text: string; contract?: { title: string; first: string; second: string } };
export type PluginOutput = Draft | File;

// Produce a single batch at the original sibling position. Signing is a separate user action.
export function draftCommands(
  draft: Draft,
  position: { index: number; parentId: string | null },
  nextId = () => "block-" + crypto.randomUUID(),
): DocumentCommand[] {
  const lines = draft.text.replace(/\r\n?/g, "\n").split("\n");
  if (!draft.text.trim() || lines.length > 500) throw Error("请提供 1 至 500 行正文");
  const paragraph = (text: string, kind: DocumentBlock["kind"] = { type: "paragraph" }) =>
    makeBlock(nextId(), kind, { text, runs: [] });
  const blocks = lines.map((line) => paragraph(line));
  if (draft.contract) {
    const { title, first, second } = draft.contract;
    blocks.unshift(
      paragraph(title, { type: "heading", level: 1 }),
      paragraph("甲方：" + first),
      paragraph("乙方：" + second),
    );
    for (const signer of [first, second]) {
      const typeId = "oo.signature";
      const raw = { signer, signedAt: "", strokes: [], inkColor: "#111827", strokeWidth: 2.8, viewBox: [480, 140] };
      blocks.push({
        ...makeBlock(nextId(), { type: "extension", typeId }, null),
        data: { type: "extension", data: { typeId, raw } },
      });
    }
  }
  return blocks.map((block, i) => ({
    type: "insertBlock",
    parentId: position.parentId,
    index: position.index + i + 1,
    block,
  }));
}
