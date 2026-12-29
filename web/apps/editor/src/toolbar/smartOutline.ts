import type {
  DocumentBlock,
  DocumentModel,
  DocumentCommand,
} from "@open-office/schema/artifact";

export interface OutlineSuggestion {
  blockId: string;
  text: string;
  reason: string;
  level: number;
}

function suggest(
  block: DocumentBlock,
  followedByBody: boolean,
): OutlineSuggestion | null {
  if (
    block.kind.type !== "paragraph" ||
    block.presentation.outlineLevel !== undefined ||
    block.presentation.list ||
    !block.content
  )
    return null;
  const text = block.content.text.trim();
  if (
    !text ||
    text.length > 160 ||
    /[\n\r\t]/.test(text) ||
    Array.from(text).length > 80
  )
    return null;
  const candidate = (level: number, reason: string) => ({
    blockId: block.id,
    text,
    level,
    reason,
  });
  const normalized = text.normalize("NFKC");
  const markdown = normalized.match(/^(#{1,9})\s+\S/);
  if (markdown) return candidate(markdown[1].length, "Markdown 标记");
  if (/[。！？!?；;]$/.test(normalized)) return null;
  const part = normalized.match(
    /^第[〇零一二三四五六七八九十百千万两0-9]+([编部篇章节])/,
  );
  if (part) return candidate(part[1] === "节" ? 2 : 1, "章节编号");
  if (
    /^(?:chapter|part|appendix)\s+(?:[A-Z]|[IVXLCDM]+|\d+)\b/i.test(normalized)
  )
    return candidate(1, "章节编号");
  if (/^[一二三四五六七八九十百]+[、.]\s*\S/.test(normalized))
    return candidate(1, "中文序号");
  if (/^\([一二三四五六七八九十百]+\)\s*\S/.test(normalized))
    return candidate(2, "中文序号");
  const decimal = normalized.match(
    /^(\d{1,3}(?:\.\d{1,3}){0,8})(?:[、.]\s*|\s+)(?!\d)\S/,
  );
  if (decimal) return candidate(decimal[1].split(".").length, "数字编号");
  if (
    /^(?:前言|摘要|引言|背景|概述|目标|结语|总结|结论|致谢|参考文献|附录(?:[A-Z0-9一二三四五六七八九十]+)?|Introduction|Conclusion|References)$/i.test(
      normalized,
    )
  )
    return candidate(1, "常用章节名");
  const { runs, text: raw } = block.content;
  if (
    block.presentation.namedStyle?.name === "AgentBuffTitle" ||
    (runs.length &&
      runs[0].start === 0 &&
      runs.at(-1)?.end === Array.from(raw).length &&
      runs.every(
        (r, i) =>
          (!i || r.start === runs[i - 1].end) &&
          (r.style.bold || (r.style.fontSize ?? 0) >= 18),
      ))
  )
    return candidate(1, "文字样式");
  if (
    followedByBody &&
    text.length >= 2 &&
    text.length <= 24 &&
    !/[，,。.:：；;、/\\@]/.test(text)
  )
    return candidate(1, "独立短行");
  return null;
}

/** Only suggest direct formatting on body paragraphs. No content leaves the editor. */
export function outlineSuggestions(model: DocumentModel): OutlineSuggestion[] {
  const byId = new Map(model.blocks.map((b) => [b.id, b]));
  const out: OutlineSuggestion[] = [];
  function visit(ids: readonly string[]) {
    for (const [i, id] of ids.entries()) {
      const b = byId.get(id);
      if (!b) continue;
      const next = byId.get(ids[i + 1]);
      const row = suggest(
        b,
        next?.kind.type === "paragraph" &&
          (next.content?.text.trim().length ?? 0) >= 32,
      );
      if (row) out.push(row);
      if (b.children.length) visit(b.children);
    }
  }
  visit(model.root);
  return out;
}

export function outlineCommands(
  rows: readonly OutlineSuggestion[],
): DocumentCommand[] {
  return rows
    .filter((r) => r.level > 0)
    .map((r) => ({
      type: "setBlockPresentation",
      blockId: r.blockId,
      patch: { outlineLevel: r.level },
    }));
}
