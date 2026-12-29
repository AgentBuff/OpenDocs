import { useEffect, useRef, useState } from "react";
import { api } from "../../api.js";
import { linkRoles, useLinkTargets } from "../../useLinkTargets.js";
import { buildStarterMindmapCommands } from "../../mindmap/mindmapTemplates.js";
import { buildWhiteboardTemplateCommands } from "../../whiteboard/whiteboardTemplates.js";
import { diagramLink, diagramNames, type DiagramKind } from "./diagramLink.js";
import "../../link-dialog.css";

async function initialize(id: string, kind: DiagramKind, actorId: string) {
  const { artifact } = await api.getArtifact(id);
  if (artifact.payload.kind !== kind) throw new Error("文件类型已变化");
  const { commands } =
    artifact.payload.kind === "mindmap"
      ? buildStarterMindmapCommands(artifact.payload.data.root)
      : buildWhiteboardTemplateCommands("flowchart", 0, 120, 100);
  await api.submitTransaction(id, {
    protocolVersion: 1,
    transactionId: crypto.randomUUID(),
    intentId: "diagram-" + id,
    artifactId: id,
    actorId,
    baseRevision: artifact.revision,
    origin: "local",
    commands: commands.map(({ typeId, payload }, index) => ({
      commandId: "node-" + index,
      typeId,
      payload,
    })),
  });
}

interface Props {
  kind: DiagramKind;
  close(): void;
  valid(): boolean;
  insert(href: string, label: string): boolean;
}
export function DiagramDialog({ kind, close, valid, insert }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const current = useRef({ valid, insert });
  current.current = { valid, insert };
  const label = diagramNames[kind];
  const [title, setTitle] = useState("未命名" + label);
  const [existing, setExisting] = useState(false);
  const [query, search] = useState("");
  const [selected, select] = useState("");
  const [busy, working] = useState(false);
  const [error, report] = useState("");
  const [created, remember] = useState("");
  const { items, failed } = useLinkTargets(existing);
  const shown = items?.filter(
    (item) =>
      item.kind === kind &&
      item.title.toLowerCase().includes(query.trim().toLowerCase()),
  );
  const choice = shown?.find((item) => item.artifactId === selected);
  const stale = "正文或编辑权限已变化，请重新选择插入位置。";
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.select();
    return () => node.close();
  }, []);
  async function save() {
    if (busy || created || !dialog.current?.open) return;
    if (!valid()) {
      report(stale);
      return;
    }
    working(true);
    report("");
    let newId = "";
    try {
      let source = "";
      if (existing) {
        if (!choice) return;
        const target = await api.linkTarget(choice.artifactId);
        if (target.kind !== kind || target.artifactId !== choice.artifactId)
          throw Error();
        source = target.artifactId;
      } else {
        if (!title.trim()) return;
        const meta = await api.create(kind, title.trim());
        source = newId = meta.id;
        remember(source);
        await initialize(source, kind, meta.ownerId);
      }
      if (!dialog.current?.open) return;
      if (
        !current.current.valid() ||
        !current.current.insert(diagramLink(source, kind), label)
      ) {
        report(stale);
        return;
      }
      close();
    } catch {
      report(
        newId
          ? "已在工作台创建文件，未能确认初始化或插入结果。请打开源文件检查。"
          : existing
            ? "无法访问所选图示，请检查权限或重新选择。"
            : "无法确认创建结果，请先检查工作台。",
      );
    } finally {
      working(false);
    }
  }
  return (
    <dialog
      className="ss-link-dialog"
      ref={dialog}
      aria-label={"插入" + label}
      onKeyDown={(e) => e.stopPropagation()}
      onCancel={(e) => {
        e.preventDefault();
        if (!busy) close();
      }}
    >
      <form
        onSubmit={(e) => {
          e.preventDefault();
          void save();
        }}
      >
        <header>
          <h2>插入{label}</h2>
          <button
            type="button"
            aria-label="关闭图示窗口"
            disabled={busy}
            onClick={close}
          >
            ×
          </button>
        </header>
        <div className="ss-link-modes">
          {[false, true].map((mode) => (
            <button
              key={String(mode)}
              type="button"
              disabled={busy || !!created}
              onClick={() => {
                setExisting(mode);
                report("");
              }}
              aria-pressed={mode === existing}
            >
              {mode ? "选择已有文件" : "新建"}
            </button>
          ))}
        </div>
        {existing ? (
          <>
            <input
              type="search"
              aria-label="搜索图示"
              placeholder={
                kind === "mindmap" ? "搜索思维导图" : "搜索流程图或白板"
              }
              value={query}
              disabled={busy}
              onChange={(e) => search(e.target.value)}
            />
            <div
              className="ss-link-targets"
              role="radiogroup"
              aria-label="源文件"
            >
              {shown?.map((item) => (
                <label key={item.artifactId}>
                  <input
                    type="radio"
                    aria-label={item.title}
                    name="diagram"
                    checked={selected === item.artifactId}
                    disabled={busy}
                    onChange={() => select(item.artifactId)}
                  />
                  <span>{item.title}</span>
                  <small>{linkRoles[item.role]}</small>
                </label>
              ))}
              {!shown?.length && (
                <small>
                  {failed
                    ? "无法获取文件，请检查网络"
                    : items
                      ? "未找到匹配文件"
                      : "正在读取…"}
                </small>
              )}
            </div>
          </>
        ) : (
          <>
            <label>
              源文件名称
              <input
                type="text"
                maxLength={120}
                required
                value={title}
                disabled={busy || !!created}
                onChange={(e) => setTitle(e.target.value)}
              />
            </label>
            <small>
              {kind === "mindmap"
                ? "从一个中心主题和三个分支开始。"
                : "以可编辑的白板创建流程图，含判断节点和分支连线。"}
            </small>
          </>
        )}
        <small>
          正文预览随源文件更新。查看者需要源文件权限，撤销插入会保留源文件。
        </small>
        {error && (
          <div role="alert">
            {error}
            {created && (
              <a
                href={diagramLink(created, kind)}
                target="_blank"
                rel="noopener noreferrer"
              >
                打开源文件
              </a>
            )}
          </div>
        )}
        <footer>
          <button type="button" disabled={busy} onClick={close}>
            取消
          </button>
          <button
            type="submit"
            disabled={busy || !!created || (existing ? !choice : !title.trim())}
          >
            {busy ? "处理中…" : existing ? "插入" : "创建并插入"}
          </button>
        </footer>
      </form>
    </dialog>
  );
}
