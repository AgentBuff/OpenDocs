import { useCallback, useEffect, useRef, useState } from "react";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { api, ApiRequestError } from "./api.js";
import { Editor } from "./Editor.js";
import { projectDocumentContent } from "./interaction/documentSelection.js";
import { subscribeDocumentRevisions } from "./runtime/documentLiveUpdates.js";

export function SharedDocument({ id, onBack }: { id: string; onBack(): void }) {
  const [access, setAccess] = useState<Awaited<ReturnType<typeof api.documentAccess>> | null>(null);
  const [error, setError] = useState("");
  useEffect(() => {
    let active = true, sequence = 0;
    const read = async () => {
      const request = ++sequence;
      try {
        const result = await api.documentAccess(id);
        if (active && request === sequence) { setAccess(result); setError(""); }
      } catch (e) {
        if (!active || request !== sequence) return;
        if (e instanceof ApiRequestError && [401, 403, 404].includes(e.status)) setAccess(null);
        setError(e instanceof Error ? e.message : "读取权限失败");
      }
    };
    void read();
    window.addEventListener("online", read); window.addEventListener("focus", read);
    const timer = setInterval(read, 30000);
    return () => { active = false; clearInterval(timer); window.removeEventListener("online", read); window.removeEventListener("focus", read); };
  }, [id]);
  if (!access) return <main className="viewer-error"><p role="status">{error || "正在读取文档权限…"}</p><button onClick={onBack}>返回文件列表</button></main>;
  if (access.role === "viewer") return <DocumentReader id={id} title={access.title} onBack={onBack} />;
  return <Editor key={access.role} id={id} title={access.title} role={access.role} onBack={onBack} />;
}

function DocumentReader({ id, title, onBack }: { id: string; title: string; onBack(): void }) {
  const article = useRef<HTMLElement>(null);
  const [error, setError] = useState("");
  const render = useCallback((snapshot: SnapshotEnvelope) => {
    if (snapshot.artifact.payload.kind !== "document" || !article.current) return;
    const content = projectDocumentContent(snapshot.artifact.payload.data, assetId => api.assetUrl(id, assetId));
    article.current.replaceChildren(content.container);
  }, [id]);
  useEffect(() => {
    let active = true, revision = -1, generation = 0;
    let unsubscribe: (() => void) | undefined;
    const apply = ({ snapshot }: { snapshot: SnapshotEnvelope }) => {
      if (!active || snapshot.artifact.revision < revision) return;
      render(snapshot); revision = snapshot.artifact.revision; setError("");
    };
    const read = async () => ({ snapshot: await api.getArtifact(id) });
    const connect = async () => {
      const current = ++generation;
      try {
        const result = await read();
        if (!active || current !== generation) return;
        apply(result); unsubscribe?.();
        if (typeof EventSource !== "undefined") unsubscribe = subscribeDocumentRevisions(id, { currentRevision: () => revision, ready: () => active, read, apply });
      } catch (e) { if (active && current === generation) setError(e instanceof Error ? e.message : "加载文档失败"); }
    };
    void connect(); window.addEventListener("online", connect);
    return () => { active = false; unsubscribe?.(); window.removeEventListener("online", connect); };
  }, [id, render]);
  return <main className="document-reader"><header><button onClick={onBack}>返回文件列表</button><strong>{title}</strong><span>只读</span>
    <a href={api.exportDocx(id)} download>下载 DOCX</a></header>{error && <p role="alert">{error}</p>}<article ref={article} aria-label="文档正文" /></main>;
}
