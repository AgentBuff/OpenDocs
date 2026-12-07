import { useEffect, useRef, useState } from "react";
import { api } from "../api.js";
import "./document-share.css";

type Role = "editor" | "viewer";
export function documentShareUrl(id: string, base = window.location.href) {
  const url = new URL(base);
  url.hash = ""; url.search = "";
  url.searchParams.set("doc", id); url.searchParams.set("shared", "1");
  return url.href;
}

export function DocumentSharePanel({ id, role, onClose }: { id: string; role: "owner" | Role; onClose(): void }) {
  const [members, setMembers] = useState<Awaited<ReturnType<typeof api.documentCollaborators>>>([]);
  const [user, setUser] = useState("");
  const [permission, setPermission] = useState<Role>("viewer");
  const [busy, setBusy] = useState(false), [notice, setNotice] = useState("");
  const url = documentShareUrl(id);
  const link = useRef<HTMLInputElement>(null);
  const generation = useRef(0);
  useEffect(() => {
    const read = ++generation.current;
    if (role !== "viewer") void api.documentCollaborators(id).then(list => {
      if (read === generation.current) setMembers(list);
    }).catch(error => { if (read === generation.current) setNotice(String(error)); });
    return () => { ++generation.current; };
  }, [id, role]);
  const change = async (userId: string, grant: Role | null) => {
    if (busy || role !== "owner" || !userId.trim()) return;
    const current = ++generation.current;
    setBusy(true); setNotice("");
    try {
      await api.setDocumentCollaborator(id, userId.trim(), grant);
      const list = await api.documentCollaborators(id);
      if (generation.current !== current) return;
      setMembers(list); setUser(""); setNotice("协作权限已保存");
    } catch (error) { if (generation.current === current) setNotice(String(error)); }
    finally { if (generation.current === current) setBusy(false); }
  };
  return <aside className="document-share" aria-label="文档分享">
    <header><strong>分享文档</strong><button type="button" onClick={onClose}>关闭</button></header>
    <p>已获授权的用户可通过此链接打开文档。</p>
    <label>文档链接<input ref={link} readOnly value={url} onFocus={event => event.target.select()} /></label>
    <button type="button" onClick={async () => {
      try { await navigator.clipboard.writeText(url); setNotice("文档链接已复制"); }
      catch { link.current?.focus(); link.current?.select(); setNotice("链接已选中，请复制"); }
    }}>复制链接</button>
    {role === "owner" && <form onSubmit={event => { event.preventDefault(); void change(user, permission); }}>
      <label>用户 ID<input value={user} onChange={event => setUser(event.target.value)} required maxLength={128} /></label>
      <label>权限<select value={permission} onChange={event => setPermission(event.target.value as Role)}><option value="viewer">可查看</option><option value="editor">可编辑</option></select></label>
      <button disabled={busy || !user.trim()}>保存权限</button>
    </form>}
    {members.length > 0 && <ul>{members.map(member => <li key={member.userId}><span>{member.userId} · {member.role === "editor" ? "可编辑" : "可查看"}</span>
      {role === "owner" && <button type="button" disabled={busy} aria-label={`移除 ${member.userId}`} onClick={() => void change(member.userId, null)}>移除</button>}</li>)}</ul>}
    {notice && <p role="status">{notice}</p>}
  </aside>;
}
