import { useEffect, useRef, useState } from "react";
import type { MindmapNode } from "@open-office/schema/artifact";
import type { MindmapProjection } from "@open-office/schema/api";
import { AssetImage } from "../hooks/AssetImage.js";
import { api } from "../api.js";
import { SceneReviewButton, SceneReviewPanel, useTopicReviews, type ReaderAccess } from "../reviews/SceneReviews.js";

type MapView = {
  revision: number;
  layout: MindmapProjection["layout"];
  nodes: Map<string, MindmapNode>;
  root: string | null;
};

export function MindmapReader({ id, title, onBack, canCopy, reader }: {
  id: string; title: string; onBack(): void; canCopy: boolean; reader: ReaderAccess;
}) {
  const [map, setMap] = useState<MapView>();
  const [selection, select] = useState<string>();
  const [message, setMessage] = useState("");
  const [attempt, reload] = useState(0);
  const elements = useRef(new Map<string, HTMLButtonElement>());
  const reviews = useTopicReviews(id, map?.revision ?? 0, undefined, reader);
  const current = selection ?? map?.root;
  const preview = canCopy ? api.exportMindmap(id, "svg") : "/api/artifacts/" + encodeURIComponent(id) + "/projection/mindmapPreview";
  const outdated = !!map && !!reviews.page && map.revision !== reviews.page.revision;

  useEffect(() => {
    let active = true;
    void Promise.all([api.getArtifact(id), api.mindmap(id)]).then(([{ artifact }, projection]) => {
      if (!active) return;
      if (artifact.payload.kind !== "mindmap" || projection.revision !== artifact.revision) {
        setMessage("导图已更新，请刷新后定位评论");
        return;
      }
      const { nodes, root } = artifact.payload.data;
      setMap({ revision: artifact.revision, layout: projection.data.layout, root, nodes: new Map(nodes.map(n => [n.id, n])) });
      select(previous => previous && nodes.some(n => n.id === previous) ? previous : undefined);
      setMessage("");
    }).catch(() => { if (active) setMessage("无法读取主题位置"); });
    return () => { active = false; };
  }, [id, attempt]);

  const locate = (topicId: string) => {
    let node = map?.nodes.get(topicId);
    while (node?.parentId && !elements.current.has(node.id)) node = map?.nodes.get(node.parentId);
    if (!node) return;
    select(node.id);
    setMessage(node.id === topicId ? "" : "该主题已收起，已定位到上级主题");
    elements.current.get(node.id)?.scrollIntoView({ inline: "center", block: "center" });
  };
  const titleOf = (topicId: string) => {
    const node = map?.nodes.get(topicId);
    return node && (node.content?.text.trim() || "未命名主题");
  };
  return <main className="space-map" aria-label="只读思维导图">
    <header>
      <button onClick={onBack}>返回文件列表</button><strong>{title}</strong>只读
      <SceneReviewButton reviews={reviews} />
      {(message || outdated) && <span role="status">{outdated ? "导图已更新" : message}
        <button onClick={() => reload(n => n + 1)}>刷新导图</button></span>}
    </header>
    <div className="space-map__preview">
      <AssetImage key={preview + ":" + map?.revision + ":" + attempt} src={preview} alt={title}
        onError={() => setMessage("无法加载导图预览")} />
      {/* The SVG exporter applies a 32px margin on all sides. */}
      {map?.layout.nodes.map(n => <button key={n.id} aria-label={"选择主题 " + titleOf(n.id)} aria-pressed={current === n.id}
        ref={el => { if (el) elements.current.set(n.id, el); else elements.current.delete(n.id); }}
        style={{ left: n.x + 32, top: n.y + 32, width: n.width, height: n.height }}
        onClick={() => { select(n.id); setMessage(""); }} />)}
    </div>
    {map && <SceneReviewPanel reviews={reviews} target="主题" revision={map.revision} synced={!outdated}
      reload={() => reload(n => n + 1)}
      current={current && !outdated ? { topicId: current } : undefined}
      locate={({ topicId }) => locate(topicId)} address={({ topicId }) => titleOf(topicId)} />}
  </main>;
}
