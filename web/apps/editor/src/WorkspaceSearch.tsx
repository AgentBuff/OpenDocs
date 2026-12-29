import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { ArtifactApiError, type ArtifactSearchPage, type ArtifactSearchQuery } from "@open-office/schema/api";
import { api, type ArtifactKind } from "./api.js";
import { ArtifactIcon, CloseIcon, SearchIcon } from "./icons/index.js";
import "./styles/workspace-search.css";

interface Props {
  keyword: string;
  kind: "all" | ArtifactKind;
  modifiedDays: number;
  templates: readonly { id: string; label: string }[];
  labels: Record<ArtifactKind, string>;
  onClose(): void;
}

const pageSize = 20;
const defaults = { q: "", field: "all", access: "all", ownerId: "", days: 0, offset: 0 } as const;
type Filters = ArtifactSearchQuery & { days: number; offset: number };

function requestFor({ days, ...filters }: Filters): ArtifactSearchQuery {
  const until = new Date();
  until.setHours(24, 0, 0, 0);
  const since = new Date(until);
  since.setDate(since.getDate() - days);
  return {
    ...filters, q: filters.q.trim(), ownerId: filters.ownerId?.trim() || undefined, limit: pageSize,
    ...(days ? { modifiedFrom: since.getTime(), modifiedBefore: until.getTime() } : {}),
  };
}

async function searchLatest(query: ArtifactSearchQuery, signal: AbortSignal) {
  try {
    return await api.searchArtifacts(query, signal);
  } catch (error) {
    // A commit between reading the candidate list and its body invalidates
    // the search. Re-read both once, using the original filters and signal.
    if (signal.aborted || !(error instanceof ArtifactApiError) || error.status !== 409 ||
        error.envelope?.code !== "version_conflict" || !error.envelope.retryable) throw error;
    return api.searchArtifacts(query, signal);
  }
}

function highlighted(text: string, query: string) {
  const terms = query.trim().split(/\s+/).filter(Boolean);
  if (!terms.length) return text;
  const pattern = terms.map(term => term.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|");
  return text.split(new RegExp("(" + pattern + ")", "giu")).map((part, i) =>
    i % 2 ? <mark key={i}>{part}</mark> : part,
  );
}

export function WorkspaceSearch({ keyword, kind, modifiedDays, labels, templates, onClose }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const input = useRef<HTMLInputElement>(null);
  const [filters, setFilters] = useState<Filters>(() => ({
    ...defaults, q: keyword, kind: kind === "all" ? undefined : kind, days: modifiedDays,
  }));
  const [result, setResult] = useState<ArtifactSearchPage>();
  const [error, setError] = useState("");
  const [composing, setComposing] = useState(false);
  const [refresh, setRefresh] = useState(0);
  const change = (patch: Partial<Filters>) => {
    setResult(undefined);
    setError("");
    setFilters(previous => ({ ...previous, offset: 0, ...patch }));
  };

  useLayoutEffect(() => {
    const el = dialog.current!;
    el.showModal();
    input.current?.select();
    const recheck = () => {
      setResult(undefined);
      setRefresh(current => current + 1);
    };
    window.addEventListener("focus", recheck);
    window.addEventListener("online", recheck);
    window.addEventListener("offline", recheck);
    return () => {
      window.removeEventListener("focus", recheck);
      window.removeEventListener("online", recheck);
      window.removeEventListener("offline", recheck);
      el.close();
    };
  }, []);

  useEffect(() => {
    if (composing) return;
    const controller = new AbortController();
    const search = async () => {
      try {
        const page = await searchLatest(requestFor(filters), controller.signal);
        if (!controller.signal.aborted) {
          setError("");
          setResult(page);
        }
      } catch (reason) {
        if (controller.signal.aborted) return;
        setResult(undefined);
        const status = reason instanceof ArtifactApiError ? reason.status : undefined;
        setError(status === 409 ? "文件正在更新，请重新搜索。"
          : status === 403 ? "当前账号无权搜索这些文件。"
          : "无法获取最新结果，请检查网络后重新搜索。");
      }
    };
    const excessive = filters.q.trim().split(/\s+/).length > 16 || Array.from(filters.q).length > 256;
    if (excessive) {
      setError("请输入不超过 256 个字符、16 个关键词。");
      return;
    }
    if (!navigator.onLine) {
      setResult(undefined);
      setError("当前离线，无法获取最新结果。联网后将自动重试。");
      return;
    }
    const timer = window.setTimeout(search, 220);
    const interval = window.setInterval(() => {
      if (!document.hidden) setRefresh(n => n + 1);
    }, 30000);
    return () => {
      controller.abort();
      window.clearTimeout(timer);
      window.clearInterval(interval);
    };
  }, [filters, composing, refresh]);

  return (
    <dialog ref={dialog} className="workspace-search" aria-labelledby="workspace-search-title"
      onCancel={onClose} onClick={event => { if (event.target === event.currentTarget) onClose(); }}>
      <div className="workspace-search__panel">
        <header>
          <h2 id="workspace-search-title">高级搜索</h2>
          <button type="button" className="workspace-search__close" aria-label="关闭高级搜索" onClick={onClose}><CloseIcon /></button>
        </header>
        <form onSubmit={event => {
          event.preventDefault();
          if (!composing) change({});
        }}>
          <div className="workspace-search__query">
            <label><SearchIcon />
              <input ref={input} type="search" aria-label="搜索关键词" value={filters.q}
                placeholder="输入关键词，空格分隔多个条件" autoComplete="off"
                onKeyDown={event => {
                  if (event.key === "Escape" && !event.nativeEvent.isComposing && event.nativeEvent.keyCode !== 229) {
                    event.preventDefault();
                    onClose();
                  }
                }}
                onCompositionStart={() => setComposing(true)} onCompositionEnd={() => setComposing(false)}
                onChange={e => change({ q: e.target.value })} />
            </label>
            <button type="submit" className="btn btn--primary">搜索</button>
          </div>
          <div className="workspace-search__fields">
            <label>搜索位置<select aria-label="搜索位置" value={filters.field} onChange={e => change({ field: e.target.value as Filters["field"] })}>
              <option value="all">名称和正文</option><option value="title">仅文件名称</option><option value="body">仅正文</option>
            </select></label>
            <label>文件类型<select aria-label="文件类型" value={filters.kind ?? ""} onChange={e => change({ kind: (e.target.value || undefined) as Filters["kind"] })}>
              <option value="">全部类型</option>
              {Object.entries(labels).map(([value, label]) => <option key={value} value={value}>{label}</option>)}
            </select></label>
            <label>修改时间<select aria-label="修改时间" value={filters.days} onChange={e => change({ days: Number(e.target.value) })}>
              <option value="0">不限时间</option><option value="1">今天</option><option value="7">近 7 天</option><option value="30">近 30 天</option>
            </select></label>
            <label>文件范围<select aria-label="文件范围" value={filters.access} onChange={e => change({ access: e.target.value as Filters["access"] })}>
              <option value="all">我可访问的文件</option><option value="owned">我拥有的</option><option value="shared">共享给我的</option>
            </select></label>
            <label>文件来源<select aria-label="文件来源" value={filters.origin ?? ""} onChange={e => change({ origin: (e.target.value || undefined) as Filters["origin"] })}>
              <option value="">全部来源</option><option value="native">在线新建或副本</option><option value="imported">本地导入</option>
            </select></label>
            <label>创建模板<select aria-label="创建模板" value={filters.templateId ?? ""} onChange={e => change({ templateId: e.target.value || undefined })}>
              <option value="">全部模板</option>
              {templates.map(({ id, label }) => <option key={id} value={id}>{label}</option>)}
            </select></label>
            <label>所有者<input aria-label="所有者" value={filters.ownerId} maxLength={64} placeholder="输入完整账号 ID" onChange={e => change({ ownerId: e.target.value })} /></label>
          </div>
        </form>
        <div className="workspace-search__meta">
          <span role="status">{error || (composing ? "正在输入…" : !result ? "正在搜索…" :
            result.matches.length ? `第 ${filters.offset + 1}–${filters.offset + result.matches.length} 条 · 最近修改优先` : "没有匹配的文件")}</span>
          <button type="button" onClick={() => { setResult(undefined); setError(""); setFilters({ ...defaults }); input.current?.focus(); }}>重置条件</button>
        </div>
        <div className="workspace-search__results" key={filters.offset}>
          {result?.matches.map(hit => (
            <a key={hit.id} href={"?doc=" + encodeURIComponent(hit.id) + (hit.role === "owner" ? "" : "&shared=1")}>
              <ArtifactIcon kind={hit.kind} />
              <div>
                <strong>{filters.field === "body" ? hit.title : highlighted(hit.title, filters.q)}</strong>
                {hit.snippet && <p>{highlighted(hit.snippet, filters.q)}</p>}
                <small>{labels[hit.kind]} · {hit.ownerId} · {hit.role === "owner" ? "所有者" : hit.role === "viewer" ? "可查看" : "可编辑"}
                  {" · "}{new Date(hit.updatedAt).toLocaleString("zh-CN")}</small>
              </div>
            </a>
          ))}
        </div>
        {(filters.offset > 0 || result?.nextOffset != null) && <footer>
          <button type="button" className="btn" disabled={!filters.offset} onClick={() => change({ offset: Math.max(0, filters.offset - pageSize) })}>上一页</button>
          <button type="button" className="btn" disabled={result?.nextOffset == null} onClick={() => {
            if (result?.nextOffset != null) change({ offset: result.nextOffset });
          }}>下一页</button>
        </footer>}
      </div>
    </dialog>
  );
}
