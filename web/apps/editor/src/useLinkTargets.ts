import { useEffect, useState } from "react";
import type { ArtifactLinkTarget } from "@open-office/schema/api";
import { api } from "./api.js";

export const linkKinds = {
  document: "文档",
  spreadsheet: "表格",
  presentation: "幻灯片",
  mindmap: "思维导图",
  whiteboard: "白板",
};
export const linkRoles = { owner: "我的文件", editor: "可编辑", viewer: "可查看" };

export function useLinkTargets(enabled: boolean) {
  const [items, setItems] = useState<ArtifactLinkTarget[] | null>(null);
  const [failed, setFailed] = useState(false);
  const [retry, setRetry] = useState(0);
  useEffect(() => {
    if (!enabled) {
      setItems(null);
      return;
    }
    let sequence = 0;
    const read = async () => {
      if (document.hidden) return;
      const version = ++sequence;
      try {
        const current = await api.linkTargets();
        if (version === sequence) {
          setItems(current);
          setFailed(false);
        }
      } catch {
        if (version === sequence) {
          setItems(null);
          setFailed(true);
        }
      }
    };
    void read();
    const timer = window.setInterval(read, 15000);
    window.addEventListener("focus", read);
    window.addEventListener("online", read);
    document.addEventListener("visibilitychange", read);
    return () => {
      ++sequence;
      window.clearInterval(timer);
      window.removeEventListener("focus", read);
      window.removeEventListener("online", read);
      document.removeEventListener("visibilitychange", read);
    };
  }, [enabled, retry]);
  return {
    items,
    failed,
    refresh: () => {
      setFailed(false);
      setRetry((v) => v + 1);
    },
  };
}

export function artifactLink(target: ArtifactLinkTarget): string {
  const query = new URLSearchParams({ doc: target.artifactId });
  if (["document", "spreadsheet", "whiteboard"].includes(target.kind)) query.set("shared", "1");
  return "?" + query;
}
