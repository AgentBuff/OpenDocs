import { useEffect, useRef, useState } from "react";
import { ArtifactApiError, type CloudFileList, type CloudSelection } from "@open-office/schema/api";
import { api } from "./api.js";
import { linkKinds, linkRoles, useLinkTargets } from "./useLinkTargets.js";
import { formatSize } from "./utils/formatSize.js";
import { weiyunShare } from "./runtime/cloudFiles.js";
import "./link-dialog.css";
import "./styles/cloud-files.css";

type Choice = { kind: "link"; address: string; label: string } | { kind: "copies"; files: CloudSelection[] };
interface Props {
  id: string;
  close(): void;
  insert(choice: Choice, signal: AbortSignal): Promise<void>;
}

const category = (key: string) =>
  key === "current" ? "当前版本" : key === "original" ? "导入原件" : "附件与媒体";
function message(error: unknown) {
  if (error instanceof ArtifactApiError) {
    if (error.status === 409) return "源文件已变化，请刷新后重新选择。";
    if ([401, 403, 404].includes(error.status)) return "无法复制所选文件，请检查访问、复制和编辑权限。";
    if (error.status === 400) return error.message;
  }
  if (error instanceof Error && !(error instanceof TypeError)) return error.message;
  return "云文件读取失败，请检查网络后重试。";
}

export function CloudFileDialog({ id, close, insert }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const flight = useRef<AbortController | null>(null);
  const [link, setLink] = useState(false);
  const [address, setAddress] = useState("");
  const [label, setLabel] = useState("");
  const [query, setQuery] = useState("");
  const [scope, setScope] = useState("全部");
  const [active, setActive] = useState("");
  const [list, setList] = useState<CloudFileList | null>(null);
  const [selection, setSelection] = useState<CloudSelection[]>([]);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const { items, failed, refresh } = useLinkTargets(!link);
  const visible = items?.filter(
    (item) =>
      item.artifactId !== id &&
      (item.title + " " + linkKinds[item.kind]).toLowerCase().includes(query.trim().toLowerCase()) &&
      (scope === "全部" ||
        (scope === "我的文件" && item.role === "owner") ||
        (scope === "与我共享" && item.role !== "owner") ||
        (scope === "最近查看" && item.lastViewedAt) ||
        (scope === "我的收藏" && item.starred)),
  );
  if (scope === "最近查看") visible?.sort((a, b) => Date.parse(b.lastViewedAt!) - Date.parse(a.lastViewedAt!));
  const source = visible?.find((file) => file.artifactId === active);
  const sourceId = source?.artifactId;
  const url = weiyunShare(address);
  const current = list?.artifactId === sourceId ? list : null;
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.focus();
    return () => {
      flight.current?.abort();
      node.close();
    };
  }, []);
  useEffect(() => {
    if (!items || busy) return;
    setSelection((prev) => prev.filter((f) => items.some((item) => item.artifactId === f.sourceId)));
  }, [items, busy]);
  useEffect(() => {
    if (!sourceId || link) return;
    let live = true;
    setList(null);
    setError("");
    api
      .cloudFiles(sourceId)
      .then((data) => {
        if (!live) return;
        setList(data);
        setSelection((prev) =>
          prev.filter(
            (file) =>
              file.sourceId !== sourceId ||
              (file.version === data.version &&
                data.files.some((f) => f.key === file.key && f.fileName === file.fileName)),
          ),
        );
      })
      .catch((e) => {
        if (!live) return;
        setSelection((prev) => prev.filter((file) => file.sourceId !== sourceId));
        setError(message(e));
      });
    return () => {
      live = false;
    };
  }, [sourceId, link]);

  function reset() {
    setActive("");
    setList(null);
    setSelection([]);
    setError("");
    refresh();
  }
  function switchMode(next: boolean) {
    if (next === link) return;
    setLink(next);
    setError("");
    setActive("");
    setList(null);
    setSelection([]);
  }
  async function save() {
    if (flight.current || (link ? !url : !selection.length || !items)) return;
    const controller = new AbortController();
    flight.current = controller;
    setBusy(true);
    setError("");
    try {
      await insert(
        link
          ? { kind: "link", address: url!, label: label.trim() || "微云文件" }
          : { kind: "copies", files: selection },
        controller.signal,
      );
      if (!controller.signal.aborted) close();
    } catch (e) {
      if (controller.signal.aborted) return;
      if (e instanceof ArtifactApiError) reset();
      setError(message(e));
    } finally {
      flight.current = null;
      if (!controller.signal.aborted) setBusy(false);
    }
  }
  return (
    <dialog
      className="ss-link-dialog cloud-files"
      ref={dialog}
      aria-label="插入云文件"
      onCancel={(event) => {
        event.preventDefault();
        if (!busy) close();
      }}
    >
      <form
        onSubmit={(event) => {
          event.preventDefault();
          void save();
        }}
      >
        <header>
          <h2>插入云文件</h2>
          <button type="button" aria-label="关闭云文件窗口" disabled={busy} onClick={close}>
            ×
          </button>
        </header>
        <div className="ss-link-modes">
          <button type="button" disabled={busy} aria-pressed={!link} onClick={() => switchMode(false)}>
            工作区文件
          </button>
          <button type="button" disabled={busy} aria-pressed={link} onClick={() => switchMode(true)}>
            微云分享链接
          </button>
        </div>
        {link ? (
          <>
            <label>
              微云链接
              <input
                type="url"
                aria-label="微云链接"
                value={address}
                disabled={busy}
                placeholder="https://share.weiyun.com/…"
                onChange={(e) => setAddress(e.target.value)}
              />
            </label>
            {address.trim() && !url && (
              <span role="alert">请使用 https://share.weiyun.com/ 开头的分享地址，不要包含提取码或登录信息。</span>
            )}
            <label>
              显示文字
              <input
                type="text"
                aria-label="链接显示文字"
                value={label}
                maxLength={120}
                disabled={busy}
                placeholder="微云文件"
                onChange={(e) => setLabel(e.target.value)}
              />
            </label>
            <small>读者将看到分享地址，访问权限由微云控制。分享链接失效后，文档中的链接也将无法打开。</small>
          </>
        ) : (
          <>
            <div className="cloud-files__search">
              <input
                type="search"
                aria-label="搜索云文件"
                disabled={busy}
                value={query}
                placeholder="搜索文件名或类型"
                onChange={(e) => setQuery(e.target.value)}
              />
              <select
                aria-label="云文件范围"
                disabled={busy}
                value={scope}
                onChange={(e) => setScope(e.target.value)}
              >
                {["全部", "最近查看", "我的文件", "与我共享", "我的收藏"].map((value) => (
                  <option key={value}>{value}</option>
                ))}
              </select>
              <button type="button" onClick={reset} disabled={busy}>
                刷新
              </button>
            </div>
            <div className="cloud-files__columns">
              <div className="cloud-files__list" role="group" aria-label="来源文件">
                {failed ? (
                  <p role="alert">工作区读取失败，请刷新。</p>
                ) : !visible ? (
                  <p>正在读取工作区…</p>
                ) : !visible.length ? (
                  <p>没有匹配的文件</p>
                ) : (
                  visible.map((item) => (
                    <button
                      key={item.artifactId}
                      type="button"
                      aria-pressed={sourceId === item.artifactId}
                      disabled={busy}
                      onClick={() => setActive(item.artifactId)}
                    >
                      <strong>{item.title}</strong>
                      <small>
                        {linkKinds[item.kind]} · {linkRoles[item.role]}
                      </small>
                    </button>
                  ))
                )}
              </div>
              <div className="cloud-files__list" role="group" aria-label="可插入的副本">
                {!source ? (
                  <p>选择来源文件，查看可插入的版本和附件。</p>
                ) : !current ? (
                  <p>{error ? "无法读取此文件" : "正在检查复制权限…"}</p>
                ) : !current.files.length ? (
                  <p>暂无可插入的内容。</p>
                ) : (
                  current.files.map((file) => {
                    const index = selection.findIndex(
                      (item) => item.sourceId === current.artifactId && item.key === file.key,
                    );
                    const tooLarge = (file.size ?? 0) > 32 * 1024 * 1024;
                    return (
                      <label key={file.key}>
                        <input
                          type="checkbox"
                          disabled={busy || tooLarge}
                          checked={index >= 0}
                          onChange={() => {
                            setSelection(
                              index >= 0
                                ? selection.filter((_, i) => i !== index)
                                : [
                                    ...selection,
                                    {
                                      sourceId: current.artifactId,
                                      version: current.version,
                                      key: file.key,
                                      fileName: file.fileName,
                                    },
                                  ],
                            );
                            setError("");
                          }}
                        />
                        <span>
                          <strong>{file.fileName}</strong>
                          <small>
                            {category(file.key)} ·{" "}
                            {file.size === null ? "版本 " + current.version : formatSize(file.size)}
                            {tooLarge ? " · 超过 32 MB" : ""}
                          </small>
                        </span>
                      </label>
                    );
                  })
                )}
              </div>
            </div>
            <div className="cloud-files__chosen" aria-live="polite">
              <small>已选 {selection.length} 项</small>
              {selection.map((f, i) => (
                <button
                  type="button"
                  key={f.sourceId + ":" + f.key}
                  disabled={busy}
                  aria-label={"移除 " + f.fileName}
                  title={f.fileName + " · " + category(f.key)}
                  onClick={() => setSelection(selection.filter((_, n) => n !== i))}
                >
                  {f.fileName} ×
                </button>
              ))}
            </div>
            <small>
              插入独立副本，文件名和内容将随本文档共享。源文件后续更新或撤销权限不会影响副本。单个文件最多 32 MB。
            </small>
          </>
        )}
        {error && <span role="alert">{error}</span>}
        <footer>
          <button type="button" disabled={busy} onClick={close}>
            取消
          </button>
          <button type="submit" disabled={busy || (link ? !url : !items || !selection.length)}>
            {busy ? "正在插入…" : link ? "插入链接" : "插入副本"}
          </button>
        </footer>
      </form>
    </dialog>
  );
}
