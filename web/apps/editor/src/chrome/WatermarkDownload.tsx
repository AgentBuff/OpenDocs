import { useEffect, useRef, useState } from "react";
import { useWatermarkGuard, useWindowAccess, type FileAccess } from "../interaction/useWatermarkGuard.js";
import { authFetch } from "../auth/index.js";
import { ViewerSecurity } from "./ViewerSecurity.js";

export type { FileAccess };

export function WatermarkDownload({ access, embedded = false }: { access: FileAccess; embedded?: boolean }) {
  const [notice, setNotice] = useState("");
  const [busy, setBusy] = useState(false);
  const current = useRef<AbortController>();
  const forced = access.enforcedWatermark === true;
  const allowed = !embedded && (access.role !== "viewer" || access.security.allowCopy);
  useWatermarkGuard(forced,setNotice,embedded);
  useEffect(() => () => { current.current?.abort(); }, [access.artifactId, access.watermark, allowed]);
  useEffect(() => {
    if (!notice) return;
    const timer = setTimeout(() => setNotice(""), 6000);
    return () => clearTimeout(timer);
  }, [notice]);

  async function download() {
    if (current.current || !allowed) return;
    const controller = current.current = new AbortController();
    setBusy(true);
    setNotice("");
    try {
      const response = await authFetch("/api/artifacts/" + encodeURIComponent(access.artifactId) + "/export/watermarkedPdf",
        { signal: controller.signal, cache: "no-store" });
      if (!response.ok || response.headers.get("content-type") !== "application/pdf") {
        const fault = await response.json().catch(() => null);
        setNotice(response.status === 403 ? "当前权限不允许下载。" :
          response.status === 409 ? "文件或权限已更新，请重新下载。" :
          typeof fault?.error === "string" ? fault.error : "水印 PDF 生成失败，请稍后重试。");
        return;
      }
      const blob = await response.blob();
      if (controller.signal.aborted) return;
      // Only the server-generated raster PDF is allowed to use this path.
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = access.title.replace(/[\\/:*?"<>|]/g, "_") + "-水印.pdf";
      try { link.click(); } finally { setTimeout(() => URL.revokeObjectURL(url), 30000); }
    } catch {
      if (!controller.signal.aborted) setNotice("无法获取水印 PDF，请检查网络后重试。");
    } finally {
      current.current = undefined;
      setBusy(false);
    }
  }
  return <div className="watermark-download">
    {notice && <span role="status">{notice}</span>}
    {allowed && <button type="button" onClick={download} disabled={busy}
      title="下载已保存版本，水印已写入每页图片，文字不可选中">
      {busy ? "正在生成水印 PDF…" : "下载水印 PDF"}
    </button>}
  </div>;
}

export function SeparateWindowSecurity({ id, studioPort, children }: {
  id: string; studioPort?: MessagePort; children: React.ReactNode;
}) {
  const {access,failed,recheck} = useWindowAccess(id);
  useEffect(() => {
    if (studioPort && failed) {
      studioPort.postMessage({ type: "failed", message: "无法核对文件安全设置，请重新打开" });
    }
  }, [studioPort, failed]);
  if (!access) return <main className="viewer-error" role="status">
    {failed ? <>无法核对文件安全设置，请联网后重试。<button onClick={recheck}>重新核对</button></> : "正在核对文件安全设置…"}
  </main>;
  return <>{children}{access.watermark && <>
    <ViewerSecurity account={access.watermark} policy={access.security} notice={false} />
    <WatermarkDownload access={access} embedded={Boolean(studioPort)} />
  </>}</>;
}
