import { startFileDownload } from "../interaction/fileDownload.js";
import { layoutProjectedTabs } from "../blocks/paragraphTabs.js";
import { useEffect, useRef, useState } from "react";
import { api } from "../api.js";
import { projectDocumentContent } from "../interaction/documentSelection.js";
import { RevisionList, type RevisionListProps } from "./RevisionList.js";

interface Props {
  id: string;
  title: string;
  revision: number | null;
  owner: boolean;
  locked: boolean;
  busy: boolean;
  onClose: () => void;
  onRestore: (version: number, expectedRevision: number) => Promise<void>;
  onOpenArtifact?: RevisionListProps["onOpenArtifact"];
}

function VersionPreview({ id, title, version, current, owner, locked, busy, onRestore, revision }: Omit<Props, "onClose"> & {
  version: number;
  current: boolean;
}) {
  const [preview, setPreview] = useState<{ text: string } | null>(null);
  const [error, setError] = useState("");
  const [confirming, setConfirming] = useState(false);
  const article = useRef<HTMLElement>(null);
  useEffect(() => {
    let active = true;
    void api.getSnapshot(id, version).then(({ artifact }) => {
      if (!active || !article.current) return;
      if (artifact.artifactId !== id || artifact.revision !== version || artifact.payload.kind !== "document") {
        throw new Error("版本内容与所选文档不一致，请刷新后重试。");
      }
      const model = artifact.payload.data;
      const { container, text } = projectDocumentContent(model, assetId => api.assetUrl(id, assetId));
      article.current.replaceChildren(container);
      layoutProjectedTabs(container);
      setPreview({ text });
    }).catch(reason => {
      if (active) setError(reason instanceof Error ? reason.message : "读取历史版本失败");
    });
    return () => { active = false; };
  }, [id, version]);

  const download = () => {
    if (!preview) return;
    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([preview.text], { type: "text/plain;charset=utf-8" }));
    link.download = `${title || "文档"}-版本${version}.txt`;
    startFileDownload(link);
    window.setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  };

  return <div className="history-panel__detail">
    {error ? <p role="alert">{error}</p> : !preview && <p role="status">正在读取版本…</p>}
    <article ref={article} className="history-panel__preview" aria-label={`版本 ${version} 预览`} hidden={!preview} />
    {preview && <>
      <div className="history-panel__actions">
        <button type="button" className="btn btn--ghost btn--sm" onClick={download}>下载文本</button>
        {owner && !current && !confirming && <button type="button" className="btn btn--secondary btn--sm"
          disabled={locked || busy || revision === null} onClick={() => setConfirming(true)}>恢复此版</button>}
      </div>
      {owner && !current && (locked || revision === null) && !busy && <p>请解除只读并等待当前更改保存后再恢复。</p>}
      {owner && confirming && !current && revision !== null && <div role="group" aria-label="确认恢复版本">
        <p>将版本 {version} 的内容恢复为新版本。当前版本 {revision} 仍保留在历史记录中。</p>
        <div className="history-panel__actions">
          <button type="button" className="btn btn--ghost btn--sm" disabled={busy} onClick={() => setConfirming(false)}>取消</button>
          <button type="button" className="btn btn--primary btn--sm" disabled={locked || busy || revision === null}
            onClick={() => void onRestore(version, revision)}>确认恢复</button>
        </div>
      </div>}
    </>}
  </div>;
}

export function DocumentHistoryPanel({ onClose, nameRequest, ...props }: Props & { nameRequest: number }) {
  return <aside className="history-panel" aria-label="历史版本">
    <div className="history-panel__head">
      <strong>历史版本</strong>
      <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>关闭</button>
    </div>
    <RevisionList kind="document" {...props} nameRequest={nameRequest} preview={({ version, current, canRestore }) =>
      <VersionPreview {...props} locked={props.locked || !canRestore} version={version} current={current} />} />
  </aside>;
}
