import { useEffect, useRef, useState } from "react";
import { api } from "../api.js";
import { authFetch } from "../auth/index.js";
import type { readDiagram } from "../blocks/diagrams/diagramLink.js";

type Target = NonNullable<ReturnType<typeof readDiagram>>;
export function useDiagramPreview({ id, kind }: Target) {
  const container = useRef<HTMLDivElement>(null);
  const [preview, show] = useState("");
  const [message, notice] = useState("正在读取图示…");
  const [retry, reload] = useState(0);
  useEffect(() => {
    let version: number | undefined;
    let active = true,
      visible = false,
      source = "",
      controller: AbortController | undefined;
    function clear() {
      if (source) URL.revokeObjectURL(source);
      source = "";
      if (active) show("");
    }
    async function refresh() {
      if (!visible || document.hidden || !active) return;
      controller?.abort();
      const check = new AbortController();
      controller = check;
      try {
        const access = await api.documentAccess(id);
        if (check.signal.aborted) return;
        if (access.kind !== kind) throw Error();
        if (
          access.watermark ||
          access.security.watermark ||
          (access.role === "viewer" && !access.security.allowCopy)
        ) {
          clear();
          notice("此图示有查看限制，请打开源文件。");
          return;
        }
        // Artifact metadata is owner-only. Readers refresh via the authorized export.
        const meta =
          access.role === "owner" ? await api.getMeta(id) : undefined;
        if (check.signal.aborted) return;
        if (source && meta && version === meta.version) return;
        const path =
          kind === "mindmap"
            ? api.exportMindmap(id, "svg")
            : api.exportWhiteboard(id, "svg");
        const response = await authFetch(path, {
          cache: "no-store",
          signal: check.signal,
        });
        if (
          !response.ok ||
          !response.headers.get("content-type")?.startsWith("image/svg+xml")
        )
          throw Error();
        const data = await response.blob();
        if (check.signal.aborted) return;
        clear();
        version = meta?.version;
        source = URL.createObjectURL(data);
        show(source);
        notice("");
      } catch {
        if (!check.signal.aborted) {
          clear();
          notice("无法预览，请检查源文件权限或网络。");
        }
      }
    }
    function visibilityChanged() {
      if (document.hidden) {
        controller?.abort();
        clear();
        notice("正在读取图示…");
      } else void refresh();
    }
    const observer = new IntersectionObserver(
      ([entry]) => {
        visible = entry.isIntersecting;
        if (visible) void refresh();
        else {
          controller?.abort();
          clear();
          notice("正在读取图示…");
        }
      },
      { rootMargin: "300px" },
    );
    observer.observe(container.current!);
    const timer = window.setInterval(refresh, 30000);
    window.addEventListener("focus", refresh);
    window.addEventListener("online", refresh);
    document.addEventListener("visibilitychange", visibilityChanged);
    return () => {
      active = false;
      observer.disconnect();
      controller?.abort();
      clear();
      window.clearInterval(timer);
      window.removeEventListener("focus", refresh);
      window.removeEventListener("online", refresh);
      document.removeEventListener("visibilitychange", visibilityChanged);
    };
  }, [id, kind, retry]);
  return {
    container,
    preview,
    message,
    onError: () => {
      show("");
      notice("预览不可用，请打开源文件。");
    },
    refresh: () => {
      show("");
      notice("正在读取图示…");
      reload((n) => n + 1);
    },
  };
}
