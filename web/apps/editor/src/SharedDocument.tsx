import { projectedConnections } from "./blocks/shapes/connectionLayer.js";
import "./blocks/shapes/shapes.css";
import { downloadAuthenticatedFile, EditorAccountBadge } from "./auth/index.js";
import { layoutProjectedTabs } from "./blocks/paragraphTabs.js";
import { createPortal } from "react-dom";
import { DiagramPreview } from "./blocks/diagrams/DiagramPreview.js";
import { readDiagram } from "./blocks/diagrams/diagramLink.js";
import { useArtifactVisit } from "./hooks/useArtifactVisit.js";
import { useCallback, useEffect, useRef, useState } from "react";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { ThemeRuntime, ThemeSwitcher, useThemeRuntime } from "@open-office/ui";
import { api, ApiRequestError } from "./api.js";
import { SpreadsheetStudio } from "./spreadsheet/SpreadsheetStudio.js";
import { SmartViewerLayer } from "./spreadsheet/SmartTableDesk.js";
import { SharedSpreadsheet } from "./spreadsheet/SharedSpreadsheet.js";
import { WhiteboardStudio } from "./whiteboard/WhiteboardStudio.js";
import { WhiteboardReader } from "./whiteboard/WhiteboardReader.js";
import { PresentationPlayback } from "./presentation/PresentationPlayback.js";
import { PresentationStudio } from "./presentation/PresentationStudio.js";
import { MindmapReader } from "./mindmap/MindmapReader.js";
import { MindmapStudio } from "./mindmap/MindmapStudio.js";
import "./workspace-spaces.css";
import { useViewerCopyGuard } from "./interaction/useViewerCopyGuard.js";
import { WatermarkDownload } from "./chrome/WatermarkDownload.js";
import { ViewerSecurity } from "./chrome/ViewerSecurity.js";
import { ReaderComments } from "./reviews/ReaderComments.js";
import { Editor } from "./Editor.js";
import { FloatingNoticeStack, FloatingToast } from "./chrome/FloatingNotice.js";
import { OutlineItems } from "./chrome/DocumentNavigation.js";
import { loadWasmDocumentEngine, type DocumentTocItem } from "@open-office/document-engine";
import { projectDocumentContent } from "./interaction/documentSelection.js";
import { useDirectoryVerification, watchFileAccess } from "./runtime/fileAccessUpdates.js";
import { subscribeDocumentRevisions } from "./runtime/documentLiveUpdates.js";

export function SharedDocument({ id, onBack }: { id: string; onBack(): void }) {
  const verified = useDirectoryVerification();
  const pendingDocument = useRef(false);
  const [access, setAccess] = useState<Awaited<ReturnType<typeof api.documentAccess>> | null>(null);
  const [error, setError] = useState("");
  const [accessCheck, setAccessCheck] = useState(0);
  const recheck = useCallback(() => setAccessCheck(value => value + 1), []);
  useEffect(() => {
    let active = true, sequence = 0;
    const read = async (generation: number) => {
      const request = ++sequence;
      try {
        const result = await api.documentAccess(id);
        if (active && request === sequence) { setAccess(result); setError(""); verified(generation); }
      } catch (e) {
        if (!active || request !== sequence) return;
        if (e instanceof ApiRequestError && e.status === 401 && pendingDocument.current) return;
        if (e instanceof ApiRequestError && [401, 403, 404].includes(e.status)) { setAccess(null); verified(generation); }
        setError(e instanceof Error ? e.message : "读取权限失败");
      }
    };
    const stop = watchFileAccess(id, read);
    return () => { active = false; stop(); };
  }, [id, accessCheck]);
  const copyNotice = useViewerCopyGuard(access?.role === "viewer" && !access.security.allowCopy);
  if (!access) return <main className="viewer-error"><p role="status">{error || "正在读取文档权限…"}</p><button onClick={onBack}>返回文件列表</button></main>;
  return <>
    <SmartViewerLayer.Provider value={<ViewerSecurity policy={access.security} account={access.watermark} notice={copyNotice} />}>
      <SharedArtifact pendingDocument={pendingDocument} id={id} access={access} onBack={onBack} recheck={recheck} />
    </SmartViewerLayer.Provider>
    {access.watermark && <WatermarkDownload access={access} />}
    <ViewerSecurity policy={access.security} account={access.watermark}
      notice={copyNotice} />
  </>;
}

function SharedArtifact({ id, access, onBack, recheck, pendingDocument }: {
  pendingDocument: { current: boolean };
  id: string; access: Awaited<ReturnType<typeof api.documentAccess>>; onBack(): void; recheck(): void;
}) {
  const reader = { canComment: access.security.allowComments, recheck };
  if (access.kind === "presentation") return access.role === "viewer"
    ? <PresentationPlayback reader={reader} artifactId={id} title={access.title} launch={{ mode: "single", popupBlocked: false }} onExit={onBack} />
    : <PresentationStudio onAccessChange={recheck} role={access.role} id={id} title={access.title} onBack={onBack} />;
  if (access.kind === "mindmap") return access.role === "viewer"
    ? <MindmapReader id={id} title={access.title} onBack={onBack} reader={reader} canCopy={access.security.allowCopy} />
    : <MindmapStudio onAccessChange={recheck} role={access.role} id={id} title={access.title} onBack={onBack} />;
  if (access.kind === "spreadsheet") return access.role === "owner"
    ? <SpreadsheetStudio id={id} title={access.title} onBack={onBack} />
    : <SharedSpreadsheet canCopy={access.security.allowCopy} canComment={access.security.allowComments} key={access.role} id={id} title={access.title} role={access.role} onBack={onBack} recheck={recheck} />;
  if (access.kind === "whiteboard") {
    return access.role === "viewer"
      ? <WhiteboardReader previewKey={!access.security.allowCopy || access.watermark ? JSON.stringify([access.watermark,access.security]) : undefined} canComment={access.security.allowComments} onAccessChange={recheck} id={id} title={access.title} onBack={onBack} />
      : <WhiteboardStudio previewKey={access.watermark ? JSON.stringify([access.watermark,access.security]) : undefined} onAccessChange={recheck} key={access.role} id={id} title={access.title} role={access.role} onBack={onBack} />;
  }
  if (access.role === "viewer") return <DocumentReader canComment={access.security.allowComments} canCopy={access.security.allowCopy} id={id} title={access.title} onBack={onBack} />;
  return <Editor pendingDocument={pendingDocument} key={access.role} id={id} title={access.title} role={access.role} onBack={onBack} />;
}

function useHasThemeRuntime(): boolean {
  try {
    useThemeRuntime();
    return true;
  } catch {
    return false;
  }
}

function LinkedDiscussion({ id, threadId }: { id: string; threadId: string }) {
  const [thread, setThread] = useState<Awaited<ReturnType<typeof api.documentReviews>>["threads"][number]>();
  const [message, setMessage] = useState("正在读取讨论…");
  useEffect(() => {
    let live = true;
    void api.documentReviews(id).then(page => {
      if (!live) return;
      setThread(page.threads.find(row => row.threadId === threadId));
      setMessage("此讨论已不可用");
    }).catch(() => { if (live) setMessage("讨论读取失败"); });
    return () => { live = false; };
  }, [id, threadId]);
  return <aside className="document-reader__thread" aria-label="通知关联的讨论">
    <strong>讨论</strong>
    {thread ? thread.messages.map(item => <p key={item.messageId}><b>{item.authorId}</b> {item.body}</p>) : <p>{message}</p>}
  </aside>;
}

function DocumentReader({ id, title, onBack, canCopy, canComment }: { canCopy: boolean; canComment: boolean; id: string; title: string; onBack(): void }) {
  const threadId = new URLSearchParams(location.search).get("reviewThread");
  const hasThemeRuntime = useHasThemeRuntime();
  const article = useRef<HTMLElement>(null);
  const [outline, setOutline] = useState<DocumentTocItem[]>([]);
  const [outlineOpen, setOutlineOpen] = useState(false);
  const [current, setCurrent] = useState<string>();
  const toggle = useRef<HTMLButtonElement>(null);
  const closeOutline = () => {
    setOutlineOpen(false);
    toggle.current?.focus({ preventScroll: true });
  };
  const jump = (blockId: string) => {
    const target = document.getElementById("toc-heading-" + blockId);
    if (!target || !article.current?.contains(target)) return;
    setCurrent(blockId);
    target.scrollIntoView({ block: "center" });
    if (window.innerWidth < 1350) closeOutline();
    target.tabIndex = -1;
    target.focus({ preventScroll: true });
  };
  const [diagrams, setDiagrams] = useState<{href:string; host:HTMLElement}[]>([]);
  const detachLinks = useRef<(() => void) | undefined>(undefined);
  const [contentRevision, setContentRevision] = useState(0);
  useArtifactVisit(id, contentRevision > 0);
  const [error, setError] = useState("");
  const render = useCallback((snapshot: SnapshotEnvelope) => {
    if (snapshot.artifact.payload.kind !== "document" || !article.current) return;
    const model = snapshot.artifact.payload.data;
    const content = projectDocumentContent(model, assetId => api.assetUrl(id, assetId), model, false, undefined, true);
    const figures: {href:string; host:HTMLElement}[] = [];
    for (const anchor of content.container.querySelectorAll<HTMLAnchorElement>("a[data-diagram-link]")) {
      if (!readDiagram(anchor.href)) continue;
      const host = document.createElement("div");
      anchor.parentElement?.after(host);
      figures.push({ href: anchor.href, host });
    }
    detachLinks.current?.();
    article.current.replaceChildren(content.container);
    detachLinks.current = projectedConnections(content.container);
    layoutProjectedTabs(content.container);
    setOutline(content.outline);
    setDiagrams(figures);
    setContentRevision(snapshot.artifact.revision);
  }, [id]);
  useEffect(() => {
    let active = true, revision = -1, generation = 0;
    let unsubscribe: (() => void) | undefined;
    const apply = ({ snapshot }: { snapshot: SnapshotEnvelope }) => {
      if (!active || snapshot.artifact.revision < revision) return;
      render(snapshot); revision = snapshot.artifact.revision; setError("");
    };
    const read = async () => {
      const snapshot = await api.getArtifact(id);
      const payload = snapshot.artifact.payload;
      if (payload.kind==="document" && payload.data.blocks.some(block=>block.presentation.list?.levels)) {
        await loadWasmDocumentEngine();
      }
      return {snapshot};
    };
    const connect = async () => {
      const current = ++generation;
      try {
        const result = await read();
        if (!active || current !== generation) return;
        apply(result); unsubscribe?.();
        unsubscribe = subscribeDocumentRevisions(id, { currentRevision: () => revision, ready: () => active, read, apply });
      } catch (e) { if (active && current === generation) setError(e instanceof Error ? e.message : "加载文档失败"); }
    };
    void connect(); window.addEventListener("online", connect);
    return () => { detachLinks.current?.(); active = false; unsubscribe?.(); window.removeEventListener("online", connect); };
  }, [id, render]);
  const content = (
    <main className="document-reader">
      <header className="document-reader__header">
        <button type="button" className="document-reader__back" onClick={onBack}>返回文件列表</button>
        <button type="button" className="document-reader__back" ref={toggle} aria-expanded={outlineOpen}
          onClick={() => setOutlineOpen(open => !open)}>大纲</button>
        {outlineOpen && <aside className="document-toc" aria-label="文档目录"
          onKeyDown={event => { if (event.key === "Escape") closeOutline(); }}>
          <header><strong>大纲</strong><button type="button" onClick={closeOutline} aria-label="关闭目录">×</button></header>
          {outline.length ? <OutlineItems items={outline} activeId={current} onJump={jump} /> : <p>文档中还没有标题。</p>}
        </aside>}
        <strong className="document-reader__title">{title}</strong>
        <span className="document-reader__badge">只读</span>
        <span className="document-reader__spacer" aria-hidden="true" />
        <div className="document-reader__actions">
          <ThemeSwitcher compact />
          {canComment && contentRevision > 0 && <ReaderComments id={id} root={article} revision={contentRevision} />}
          {canCopy && (
            <button
              type="button"
              className="document-reader__download"
              onClick={() =>
                void downloadAuthenticatedFile(
                  api.exportDocx(id),
                  `${title || "document"}.docx`,
                ).catch((e) => setError(e instanceof Error ? e.message : "下载失败"))
              }
            >
              下载 DOCX
            </button>
          )}
          <EditorAccountBadge />
        </div>
      </header>
      {error && <FloatingNoticeStack><FloatingToast tone="danger" role="alert">{error}</FloatingToast></FloatingNoticeStack>}
      {threadId && !canComment && <LinkedDiscussion id={id} threadId={threadId} />}
      {diagrams.map(({host,href}, index) => createPortal(<DiagramPreview href={href} />, host, String(index)))}
      <article ref={article} aria-label="文档正文" />
    </main>
  );
  return hasThemeRuntime ? content : <ThemeRuntime storageKey={null}>{content}</ThemeRuntime>;
}
