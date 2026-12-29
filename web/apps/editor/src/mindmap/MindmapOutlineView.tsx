import { webLink } from "@open-office/schema/artifact";
import { useEffect, useRef, useState } from "react";
import type { MindmapModel, MindmapNode } from "@open-office/schema/artifact";
import type { MindmapModelIndex } from "./model.js";

export interface MindmapOutlineViewProps {
  model: MindmapModel;
  index: MindmapModelIndex;
  branchColors: ReadonlyMap<string, string>;
  selectedId: string | null;
  busy: boolean;
  onSelect: (nodeId: string) => void;
  onRename: (nodeId: string, nextText: string) => void;
  onAddChild: (nodeId: string) => void;
  onAddSibling: (nodeId: string) => void;
  onOutdent: (nodeId: string) => void;
  onMoveSibling: (nodeId: string, direction: "up" | "down") => void;
  onToggleCollapse: (nodeId: string) => void;
  onDelete: (nodeId: string) => void;
  onSwitchToCanvas: () => void;
}

/**
 * Full Tencent Docs-aligned interactive Outline Mode (`大纲模式`).
 * Every edit dispatches canonical `mindmap.*` transactions synced live with the Mindmap canvas.
 */
export function MindmapOutlineView({
  model,
  index,
  branchColors,
  selectedId,
  busy,
  onSelect,
  onRename,
  onAddChild,
  onAddSibling,
  onOutdent,
  onMoveSibling,
  onToggleCollapse,
  onDelete,
  onSwitchToCanvas,
}: MindmapOutlineViewProps) {
  const [drafts, setDrafts] = useState<Record<string, string>>({});
  const inputRefs = useRef<Map<string, HTMLInputElement>>(new Map());

  useEffect(() => {
    if (selectedId) {
      const el = inputRefs.current.get(selectedId);
      if (el && document.activeElement !== el) {
        el.scrollIntoView({ block: "nearest" });
      }
    }
  }, [selectedId]);

  // Build ordered visible tree list from canonical root
  const rows: Array<{ node: MindmapNode; depth: number; childCount: number }> = [];
  const visit = (nodeId: string, depth: number) => {
    const node = index.nodeById.get(nodeId);
    if (!node) return;
    const kids = index.children.get(nodeId) ?? [];
    rows.push({ node, depth, childCount: kids.length });
    if (!node.collapsed && depth < 32) {
      for (const child of kids) visit(child.id, depth + 1);
    }
  };
  if (model.root) visit(model.root, 0);

  const commitDraft = (node: MindmapNode) => {
    const raw = drafts[node.id];
    if (raw === undefined) return;
    setDrafts((prev) => {
      const next = { ...prev };
      delete next[node.id];
      return next;
    });
    const trimmed = raw.trim() || "未命名主题";
    if (trimmed !== (node.content?.text ?? "")) {
      onRename(node.id, trimmed);
    }
  };

  return (
    <section className="mm-outline-page" aria-label="思维导图大纲模式">
      <div className="mm-outline-card">
        <header className="mm-outline-card__head">
          <div>
            <h2>大纲视图</h2>
            <span>共 {model.nodes.length} 个主题 · Enter 添加同级 · Tab 添加子级 · Shift+Tab 升级</span>
          </div>
          <button type="button" className="mm-outline-card__back" onClick={onSwitchToCanvas}>
            返回导图视图
          </button>
        </header>

        {rows.length === 0 ? (
          <div className="mm-outline-empty">
            <p>当前导图尚无主题。</p>
            <button type="button" disabled={busy} onClick={() => onAddChild("")}>新建中心主题</button>
          </div>
        ) : (
          <ul className="mm-outline-list" role="tree" aria-label="大纲节点树">
            {rows.map(({ node, depth, childCount }) => {
              const isRoot = node.parentId === null;
              const isSelected = selectedId === node.id;
              const accent = branchColors.get(node.id) ?? "#2458d3";
              const value = drafts[node.id] ?? (node.content?.text ?? "");
              const siblings = node.parentId ? index.children.get(node.parentId) ?? [] : [];
              const sibIdx = siblings.findIndex((s) => s.id === node.id);

              return (
                <li
                  key={node.id}
                  role="treeitem"
                  aria-expanded={childCount > 0 ? !node.collapsed : undefined}
                  aria-selected={isSelected}
                  className={`mm-outline-row mm-outline-row--depth-${Math.min(depth, 4)}${isSelected ? " is-selected" : ""}`}
                  style={{ paddingLeft: `${12 + depth * 26}px` }}
                  onClick={() => onSelect(node.id)}
                >
                  <button
                    type="button"
                    className={`mm-outline-row__chevron${childCount === 0 ? " is-leaf" : ""}`}
                    aria-label={childCount === 0 ? "叶子主题" : node.collapsed ? "展开子主题" : "收起子主题"}
                    disabled={childCount === 0 || busy}
                    onClick={(e) => {
                      e.stopPropagation();
                      if (childCount > 0) onToggleCollapse(node.id);
                    }}
                  >
                    {childCount === 0 ? (
                      <span className="mm-outline-dot" style={{ background: accent }} />
                    ) : node.collapsed ? (
                      "▸"
                    ) : (
                      "▾"
                    )}
                  </button>

                  {node.supplement.markers.length > 0 && (
                    <span className="mm-outline-row__markers">
                      {node.supplement.markers.map((m) => (
                        <em key={m}>{m}</em>
                      ))}
                    </span>
                  )}

                  <input
                    ref={(el) => {
                      if (el) inputRefs.current.set(node.id, el);
                      else inputRefs.current.delete(node.id);
                    }}
                    className={`mm-outline-row__input${isRoot ? " is-root" : depth === 1 ? " is-branch" : ""}`}
                    aria-label={`大纲主题 ${node.content?.text || "未命名主题"}`}
                    value={value}
                    disabled={busy}
                    onFocus={() => onSelect(node.id)}
                    onChange={(e) => setDrafts((prev) => ({ ...prev, [node.id]: e.target.value }))}
                    onBlur={() => commitDraft(node)}
                    onKeyDown={(e) => {
                      if (e.nativeEvent.isComposing || e.nativeEvent.keyCode === 229) return;
                      if (e.key === "Enter") {
                        e.preventDefault();
                        commitDraft(node);
                        if (isRoot) onAddChild(node.id);
                        else onAddSibling(node.id);
                      } else if (e.key === "Tab") {
                        e.preventDefault();
                        commitDraft(node);
                        if (e.shiftKey) onOutdent(node.id);
                        else onAddChild(node.id);
                      }
                    }}
                  />

                  {node.supplement.note?.text && (
                    <span className="mm-outline-row__meta" title={node.supplement.note.text}>📝</span>
                  )}
                  {node.supplement.hyperlink && webLink(node.supplement.hyperlink) && (
                    <a
                      className="mm-outline-row__meta"
                      href={node.supplement.hyperlink}
                      target="_blank"
                      rel="noreferrer"
                      title={node.supplement.hyperlink}
                      onClick={(e) => e.stopPropagation()}
                    >
                      ↗
                    </a>
                  )}

                  <span className="mm-outline-row__actions" onClick={(e) => e.stopPropagation()}>
                    <button type="button" title="添加子主题 (Tab)" disabled={busy} onClick={() => onAddChild(node.id)}>＋</button>
                    {!isRoot && (
                      <>
                        <button type="button" title="上移" disabled={busy || sibIdx <= 0} onClick={() => onMoveSibling(node.id, "up")}>↑</button>
                        <button type="button" title="下移" disabled={busy || sibIdx < 0 || sibIdx >= siblings.length - 1} onClick={() => onMoveSibling(node.id, "down")}>↓</button>
                        <button type="button" title="升级 (Shift+Tab)" disabled={busy || depth <= 1} onClick={() => onOutdent(node.id)}>↰</button>
                        <button type="button" className="is-danger" title="删除" disabled={busy} onClick={() => onDelete(node.id)}>×</button>
                      </>
                    )}
                  </span>
                </li>
              );
            })}
          </ul>
        )}
      </div>
    </section>
  );
}
