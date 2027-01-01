import { accountStorage } from "./auth/accountStorage.js";
import { offlineMarker, offlineOwnerKey, ownerStamp } from "./auth/offlineOwner.js";
import { useOptionalAuth } from "./auth/index.js";
import { prefixOfficeApiUrl } from "./runtime/officeBase.js";
import { directoryExpired, isDirectoryExpiry } from "./runtime/directoryAccess.js";
import { useDirectoryVerification, watchFileAccess } from "./runtime/fileAccessUpdates.js";
import { SeparateWindowSecurity, WatermarkDownload, type FileAccess } from "./chrome/WatermarkDownload.js";
import { ViewerSecurity } from "./chrome/ViewerSecurity.js";
import { Respond } from "./collection/Respond.js";
import { SharedDocument } from "./SharedDocument.js";
import { useCallback, useEffect, useRef, useState } from "react";

import { Editor } from "./Editor.js";
import { Home } from "./Home.js";
import { api, ApiRequestError, type ArtifactKind } from "./api.js";
import { PresentationStudio } from "./presentation/PresentationStudio.js";
import { SpreadsheetStudio } from "./spreadsheet/SpreadsheetStudio.js";
import { WhiteboardStudio } from "./whiteboard/WhiteboardStudio.js";
import { MindmapStudio } from "./mindmap/MindmapStudio.js";
import { PresentationPlayback } from "./presentation/PresentationPlayback.js";

/**
 * 当前只有列表和编辑器两个顶层视图，用一个状态切换就够了；增加权限分享、
 * 深层跳转或多 Artifact 工作区时再引入路由层。
 */
type View = { name: "list" } | { name: "viewer"; id: string; title: string; kind: ArtifactKind | null; warnings?: string[] };

/** 从 `?doc=<id>` 恢复视图，这样查看器的链接可以直接分享或刷新。 */
function initialView(): View {
  const id = new URLSearchParams(window.location.search).get("doc");
  return id ? { name: "viewer", id, title: "", kind: null } : { name: "list" };
}

function syncUrl(view: View) {
  const url = new URL(window.location.href);
  if (view.name === "viewer") {
    url.searchParams.set("doc", view.id);
  } else {
    url.searchParams.delete("doc");
    url.searchParams.delete("shared");
    url.searchParams.delete("reviewThread");
  }
  window.history.replaceState(null, "", url);
}

export function App() {
  const formId = new URLSearchParams(window.location.search).get("fill");
  return formId ? <Respond formId={formId} /> : <Workspace />;
}

function Workspace() {
  const offline = useOptionalAuth()?.status === "offline-owner";
  const [view, setView] = useState<View>(initialView);
  const audienceSession = new URLSearchParams(window.location.search).get("presentationMode") === "audience"
    ? new URLSearchParams(window.location.search).get("presentationSession")
    : null;

  useEffect(() => syncUrl(view), [view]);

  const openDocument = useCallback((id: string, title: string, kind: ArtifactKind, warnings?: string[]) => {
    if (!offline) setView({ name: "viewer", id, title, kind, warnings });
  }, [offline]);

  const backToList = useCallback(() => { if (!offline) setView({ name: "list" }); }, [offline]);

  if (view.name === "viewer" && new URLSearchParams(window.location.search).get("shared") === "1")
    return <SharedDocument key={view.id} id={view.id} onBack={backToList} />;
  if (audienceSession && view.name === "viewer") return <SeparateWindowSecurity key={view.id} id={view.id}><PresentationPlayback artifactId={view.id} title={view.title} launch={{ mode: "audience", sessionId: audienceSession }} onExit={() => window.close()} /></SeparateWindowSecurity>;
  return view.name === "list" ? <Home onOpen={openDocument} /> : <ArtifactViewer key={view.id} view={view} onBack={backToList} onOpen={openDocument} />;
}

function ArtifactViewer({
  view,
  onBack,
  onOpen,
}: {
  view: Extract<View, { name: "viewer" }>;
  onBack: () => void;
  onOpen: (id: string, title: string, kind: ArtifactKind, warnings?: string[]) => void;
}) {
  const [kind, setKind] = useState<ArtifactKind | null>(view.kind);
  const [title, setTitle] = useState(view.title);
  const [error, setError] = useState<string | null>(null);
  const verified = useDirectoryVerification();
  const pendingDocument = useRef(false);
  const [failedCheck, setFailedCheck] = useState(false);
  const [retry, setRetry] = useState(0);
  const [policy, setPolicy] = useState<FileAccess | null>();
  const [checkSharedAccess, setCheckSharedAccess] = useState(false);

  useEffect(() => {
    if (view.kind) return;
    let disposed = false;
    void api.getMeta(view.id).then((meta) => {
      if (!disposed) {
        setKind(meta.kind);
        setTitle(meta.title);
      }
    }).catch((reason: unknown) => {
      if (disposed) return;
      if (reason instanceof ApiRequestError && reason.status === 403) setCheckSharedAccess(true);
      else if (!isDirectoryExpiry(reason)) setError(reason instanceof Error ? reason.message : String(reason));
    });
    return () => { disposed = true; };
  }, [view.id, view.kind]);

  // A transfer may have completed in another tab while this owner view was
  // open. A disconnected editor keeps its draft until access can be verified.
  useEffect(() => {
    if (checkSharedAccess) return;
    let active = true, sequence = 0;
    const storage = accountStorage();
    const recheck = (generation: number) => {
      const token = ++sequence;
      const previousMarker = offlineMarker(view.id);
      return api.documentAccess(view.id).then(async value => {
        if (!active || sequence !== token || storage !== accountStorage()) return;
        if (value.role !== "owner") setCheckSharedAccess(true);
        else {
          if (directoryExpired() && !view.kind) {
            setKind(value.kind);
            setTitle(value.title);
          }
          verified(generation);
        }
        setPolicy(value.enforcedWatermark ? value : null);
        try {
          if (value.kind !== "spreadsheet" && !value.enforcedWatermark && value.role === "owner") {
            const stamp = await ownerStamp(view.id);
            if (stamp && active && sequence === token && storage === accountStorage()
              && offlineMarker(view.id) === previousMarker) localStorage.setItem(offlineOwnerKey(view.id), stamp);
          }
        } catch { /* Storage can be unavailable in private windows. */ }
      }).catch(async reason => {
        if (!active || sequence !== token || storage !== accountStorage()) return;
        // Only reopen a known ordinary owner draft on a network failure.
        // Invalid responses and server errors must never disable watermarks.
        let offline = false;
        try {
          const stamp = reason instanceof TypeError && await ownerStamp(view.id);
          if (stamp && offlineMarker(view.id) === stamp) {
            // Chromium can report navigator.onLine=true during an offline reload.
            // A reachable server with a broken /access route must still deny entry.
            offline = await fetch(prefixOfficeApiUrl("/api/health"), {cache:"no-store",signal:AbortSignal.timeout(3000)})
              .then(() => false, error => error instanceof TypeError && offlineMarker(view.id) === stamp);
          }
        } catch { /* No storage. */ }
        if (!active || sequence !== token || storage !== accountStorage()) return;
        if (offline) setPolicy(previous => previous ?? null);
        else setFailedCheck(true);
        if (!(reason instanceof ApiRequestError)) return;
        if (reason.status === 401 && pendingDocument.current) return;
        if ([401, 403, 404].includes(reason.status)) setCheckSharedAccess(true);
      });
    };
    const stop = watchFileAccess(view.id, recheck);
    return () => { active = false; stop(); };
  }, [checkSharedAccess, view.id, retry]);

  if (checkSharedAccess) return <SharedDocument key={view.id} id={view.id} onBack={onBack} />;
  if (error) return <main className="viewer-error"><p>{error}</p><button type="button" onClick={onBack}>返回文件列表</button></main>;
  if (!kind) return <main className="viewer-error">正在识别文件类型…</main>;
  if (policy === undefined) return <main className="viewer-error" role="status">{failedCheck ? <>无法核对文件安全设置，请联网后重试。<button type="button" onClick={() => { setFailedCheck(false); setRetry(n => n + 1); }}>重新核对</button></> : "正在核对文件安全设置…"}<button type="button" onClick={onBack}>返回文件列表</button></main>;
  const editor = () => {
    if (kind === "presentation") return <PresentationStudio key={view.id} id={view.id} title={title} onBack={onBack} onOpenArtifact={onOpen} />;
    if (kind === "spreadsheet") return <SpreadsheetStudio key={view.id} id={view.id} title={title} importWarnings={view.warnings} onBack={onBack} onOpenArtifact={onOpen} />;
    if (kind === "mindmap") return <MindmapStudio key={view.id} id={view.id} title={title} importWarnings={view.warnings} onBack={onBack} onOpenArtifact={onOpen} />;
    if (kind === "whiteboard") return <WhiteboardStudio previewKey={policy?.watermark} key={view.id} id={view.id} title={title} onBack={onBack} onOpenArtifact={onOpen} />;
    if (kind === "document") return <Editor pendingDocument={pendingDocument} key={view.id} id={view.id} title={title} importWarnings={view.warnings} onBack={onBack} onOpenArtifact={onOpen} />;
    return <main className="viewer-error"><p>“{title || "此文件"}”的专用编辑器尚未接入。</p><button type="button" onClick={onBack}>返回文件列表</button></main>;
  };
  return <>{editor()}{policy && <>
    <ViewerSecurity account={policy.watermark} policy={policy.security} notice={false} />
    <WatermarkDownload access={policy} />
  </>}</>;
}
