import { useEffect, useRef, useState } from "react";
import { QRCodeSVG } from "qrcode.react";
import { Select } from "@open-office/ui";
import { api } from "../api.js";
import { FileSecurityDialog } from "./FileSecurityDialog.js";
import { OwnershipTransfer, TransferApproval } from "./OwnershipTransfer.js";
import { ShareDirectory } from "./ShareDirectory.js";
import "./document-share.css";

type Role = "editor" | "viewer";
export function documentShareUrl(id: string, base = window.location.href) {
  const url = new URL(base);
  url.hash = ""; url.search = "";
  url.searchParams.set("doc", id); url.searchParams.set("shared", "1");
  return url.href;
}

export function DocumentSharePanel({ id, role, onClose, revision, kind = "文档" }: { id: string; revision: number | null; kind?: "PDF" | "白板" | "文档" | "表格" | "思维导图" | "演示文稿"; role: "owner" | Role; onClose(): void }) {
  const [members, setMembers] = useState<Awaited<ReturnType<typeof api.documentCollaborators>>>([]);
  const [user, setUser] = useState("");
  const [permission, setPermission] = useState<Role>("viewer");
  const [busy, setBusy] = useState(false), [notice, setNotice] = useState("");
  const url = documentShareUrl(id);
  const [security, setSecurity] = useState(false);
  const [recipient, setRecipient] = useState<string | null>(null);
  const [showCode, setShowCode] = useState(false);
  const code = useRef<SVGSVGElement>(null);
  const account = useRef<HTMLInputElement>(null);
  const download = () => {
    if (!code.current) return;
    const svg = new XMLSerializer().serializeToString(code.current);
    const href = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml;charset=utf-8" }));
    const anchor = document.createElement("a");
    anchor.href = href;
    anchor.download = kind + "分享二维码.svg";
    anchor.click();
    setTimeout(() => URL.revokeObjectURL(href), 30000);
  };
  const link = useRef<HTMLInputElement>(null);
  const generation = useRef(0);
  useEffect(() => {
    setSecurity(false); setRecipient(null); setMembers([]); setUser(""); setPermission("viewer"); setBusy(false); setNotice(""); setShowCode(false);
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
      setMembers(list); setUser(""); setPermission("viewer"); setNotice("协作权限已保存");
    } catch (error) { if (generation.current === current) setNotice(String(error)); }
    finally { if (generation.current === current) setBusy(false); }
  };
  return <aside className="document-share" aria-label={kind + "分享"}
    onKeyDown={event => {
      if (event.key === "Escape" && !event.defaultPrevented) {
        event.preventDefault();
        if (showCode) setShowCode(false); else onClose();
      }
      event.stopPropagation();
    }}>
    <header><strong>分享{kind}</strong><button type="button" onClick={onClose}>关闭</button></header>
    <p>已获授权的用户可通过此链接打开{kind}。</p>
    <label>{kind}链接<input ref={link} readOnly value={url} onFocus={event => event.target.select()} /></label>
    <div className="document-share__actions">
    <button type="button" onClick={async () => {
      try { await navigator.clipboard.writeText(url); setNotice(kind + "链接已复制"); }
      catch { link.current?.focus(); link.current?.select(); setNotice("链接已选中，请复制"); }
    }}>复制链接</button>
    <button type="button" aria-expanded={showCode} onClick={() => setShowCode(value => !value)}>分享二维码</button>
    {role === "owner" && <button type="button" disabled={busy} onClick={() => setSecurity(true)}>安全设置</button>}
    </div>
    {role === "editor" && <TransferApproval key={id} id={id} />}
    {role === "owner" && security && <FileSecurityDialog key={"security-" + id} id={id}
      close={saved => { setSecurity(false); if (saved) setNotice("安全设置已保存"); }} />}
    {showCode && <section className="document-share__code" aria-label="扫码打开">
      {url.length <= 2000 ? <>
        <QRCodeSVG ref={code} value={url} size={512} level="M" marginSize={4} role="img" aria-label={kind + "分享二维码"} />
        <p>扫码后仍需使用有权限的账号。请确保设备可访问此地址。</p>
        <button type="button" onClick={download}>下载二维码</button>
      </> : <p role="alert">地址太长，无法生成二维码。请复制链接。</p>}
    </section>}
    {role === "owner" && <ShareDirectory key={id} id={id} disabled={busy} pick={userId => {
      setUser(userId);
      setPermission(members.find(item => item.userId === userId)?.role ?? "viewer");
      setNotice("");
      account.current?.focus();
    }} />}
    {role === "owner" && <form onSubmit={event => { event.preventDefault(); void change(user, permission); }}>
      <p>单独授权给成员。个人、部门、全体成员和共享空间的授权同时生效，保留其中最高权限。</p>
      <label>用户 ID<input ref={account} autoComplete="off" value={user} onChange={event => setUser(event.target.value)} required maxLength={128} /></label>
      <label>权限<Select size="sm" aria-label="权限" value={permission} onChange={event => setPermission(event.target.value as Role)}><option value="viewer">可查看</option><option value="editor">可编辑</option></Select></label>
      <button type="submit" disabled={busy || !user.trim()}>保存权限</button>
    </form>}
    {members.length > 0 && <ul>{members.map(member => <li key={member.userId}>
      {role === "owner" ? <button type="button" className="document-share__member" disabled={busy}
        aria-label={`调整权限 ${member.userId}`} onClick={() => {
          setUser(member.userId); setPermission(member.role); setNotice(""); account.current?.focus();
        }}>{member.userId} · {member.role === "editor" ? "可编辑" : "可查看"}</button>
        : <span>{member.userId} · {member.role === "editor" ? "可编辑" : "可查看"}</span>}
      {role === "owner" && <button type="button" className="document-share__row-action" disabled={busy || !revision}
        title={revision ? "转交所有权" : "请先同步更改，再转交所有权"} aria-label={`转交所有权给 ${member.userId}`}
        onClick={() => setRecipient(member.userId)}>转交</button>}
      {role === "owner" && <button type="button" className="document-share__row-action" disabled={busy} aria-label={`移除 ${member.userId}`} onClick={() => void change(member.userId, null)}>移除</button>}</li>)}</ul>}
    {role === "owner" && recipient && <OwnershipTransfer id={id} userId={recipient} sharedUrl={url}
      revision={revision} onCancel={() => setRecipient(null)} />}
    {notice && <p role="status">{notice}</p>}
  </aside>;
}
