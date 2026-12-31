import { useEffect, useRef, useState } from "react";
import type { DocumentReviewAnchor } from "@open-office/schema/api";
import { api, randomId, request } from "./api.js";
import type { BlockSessionApi } from "./hooks/useBlockSession.js";
import { reviewAnchorContext, reviewQuotedText } from "./interaction/documentReviewAnchor.js";
import type { StudioConnection } from "./studioBridge.js";

interface Props {
  studio: StudioConnection;
  session: BlockSessionApi;
  capture: () => DocumentReviewAnchor | null;
  review: (threadId?: string) => void;
  status: string;
}

export function StudioBar({ studio, session, capture, review, status }: Props) {
  const [error, setError] = useState("");
  const current = useRef(session);
  current.current = session;
  const selection = useRef<{ id: string; anchor: DocumentReviewAnchor; text: string } | null>(null);
  const { port, id } = studio;
  const ready = !!session.snapshot && !session.state.loading;

  const flush = async () => {
    if (!current.current.snapshot || !navigator.onLine || !(await current.current.save())) {
      throw new Error("草稿尚未同步，请检查网络或解决冲突后重试");
    }
    const meta = await request<{ version: number }>(`/api/artifacts/${id}`, { cache: "no-store" });
    const { revision, dirty, offline, saving, conflicts } = current.current.state;
    if (dirty || offline || saving || conflicts || meta.version !== revision) {
      throw new Error("文档仍在变化，请同步后重试");
    }
    return revision;
  };

  const loadError = !session.snapshot && !session.state.loading ? session.state.error : null;
  useEffect(() => {
    if (ready) port.postMessage({ type: "loaded" });
    else if (loadError) port.postMessage({ type: "failed", message: loadError });
  }, [ready, loadError, port]);

  useEffect(() => {
    port.onmessage = async ({ data, ports }) => {
      const reply = ports[0];
      if (!reply) return;
      try {
        const revision = await flush();
        if (data.type === "suggest") {
          const quote = selection.current;
          if (!quote || quote.id !== data.selectionId || quote.anchor.revision !== revision)
            throw new Error("选区已过期，请重新选中文字");
          const replacement = String(data.text).trim();
          if (!replacement || replacement === quote.text)
            throw new Error("改写内容为空或与原文相同");
          if (
            quote.anchor.ranges.length > 1 &&
            replacement.split("\n").length !== quote.anchor.ranges.length
          )
            throw new Error("跨段改写需要保留原段落数，请按原段落分行");
          const threadId = "studio-" + data.requestId;
          await api.createDocumentSuggestion(id, {
            threadId,
            messageId: "msg-" + data.requestId,
            anchor: quote.anchor,
            mentions: [],
            body: "来自 Studio 智能体的改写建议",
            suggestion: { originalText: quote.text, replacement },
          });
          review(threadId);
        }
        reply.postMessage({ revision });
      } catch (e) {
        reply.postMessage({ error: e instanceof Error ? e.message : "文档操作失败" });
      }
    };
    return () => {
      port.onmessage = null;
    };
  });

  async function rewrite() {
    try {
      const anchor = capture();
      const model = session.readDocumentModel();
      const context = model && anchor && reviewAnchorContext(model, anchor);
      if (!anchor || !context) throw new Error("请先选中要改写的正文");
      const text = reviewQuotedText(anchor, context);
      if (!text.trim() || text.length > 3800 || anchor.ranges.length > 16)
        throw new Error("请选择 1 至 3800 个字符，最多 16 段");
      const revision = await flush();
      if (anchor.revision !== revision) throw new Error("正文已变化，请重新选择");
      const blocks = [...new Set(anchor.ranges.map((range) => range.blockId))];
      const projections = await Promise.all(
        blocks.map((block) =>
          api.block(id, block, {
            include: ["refs"],
            maxBytes: 32768,
          }),
        ),
      );
      if (
        projections.some(
          (page, i) => page.revision !== revision || page.data.refs?.[0]?.blockId !== blocks[i],
        )
      )
        throw new Error("文档已更新，请刷新后重新选择");
      selection.current = { id: randomId(), anchor, text };
      port.postMessage({
        type: "selection",
        selectionId: selection.current.id,
        text,
        revision,
        lines: anchor.ranges.length,
      });
      setError("");
    } catch (e) {
      setError(e instanceof Error ? e.message : "选区读取失败");
    }
  }

  return (
    <header className="editor__topbar">
      {error ? (
        <button type="button" className="btn btn--sm" onClick={() => setError("")}>
          {error} ×
        </button>
      ) : (
        <span role="status" className="studio-doc-state">
          草稿 · {status}
        </span>
      )}
      <span className="editor__spacer" />
      {studio.chat && (
        <button
          type="button"
          className="btn btn--sm"
          disabled={!ready}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => void rewrite()}
        >
          让 Agent 改写选区
        </button>
      )}
      <button type="button" className="btn btn--sm" onClick={() => review()}>
        审阅建议
      </button>
    </header>
  );
}
