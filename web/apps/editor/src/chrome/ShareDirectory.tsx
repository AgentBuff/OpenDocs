import { useEffect, useState } from "react";
import type { SharingDirectory, ScopeUpdate } from "@open-office/schema/api";
import { Select } from "@open-office/ui";
import { api, ApiRequestError } from "../api.js";

type Access = ScopeUpdate["role"];
const accessName = { none: "不授权", viewer: "可查看", editor: "可编辑" } as const;

export function ShareDirectory({ id, disabled, pick }: {
  id: string;
  disabled: boolean;
  pick: (userId: string) => void;
}) {
  const [directory, setDirectory] = useState<SharingDirectory>();
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState("");
  const [department, setDepartment] = useState("");
  const [grant, setGrant] = useState<Access>("none");
  const [saving, setSaving] = useState(false);
  const [notice, setNotice] = useState("");
  const [attempt, setAttempt] = useState(0);
  const [failed, setFailed] = useState(false);
  useEffect(() => {
    let active = true;
    api.sharingDirectory(id).then(value => {
      if (!active) return;
      setDirectory(value);
      setGrant(value.organization?.role ?? "none");
    }).catch(() => { if (active) setFailed(true); });
    return () => { active = false; };
  }, [id, attempt]);
  if (failed) return <div role="alert">无法读取成员目录。
    <button type="button" onClick={() => { setFailed(false); setAttempt(value => value + 1); }}>重试</button>
  </div>;
  if (!directory) return <p>正在读取成员目录…</p>;
  const { members, departments, organization } = directory;
  const current = department ? departments.find(item => item.id === department) : organization;
  const scopeName = department ? current?.name : "全体成员";
  const existing = current?.role ?? "none";
  const byId = new Map(departments.map(d => [d.id, d]));
  const branch = (id: string | null) => {
    const path: string[] = [];
    while (id && path.length < 16) {
      path.unshift(id);
      id = byId.get(id)?.parentId ?? null;
    }
    return path;
  };
  const roster = members.filter(person => !department || branch(person.departmentId).includes(department));
  const term = search.trim().toLowerCase();
  const matches = roster.filter(person => [person.displayName, person.userId].some(value => value.toLowerCase().includes(term)));
  const busy = saving || disabled;
  const update = async () => {
    if (busy || !organization || !current || existing === grant) return;
    setSaving(true);
    setNotice("");
    try {
      await api.setSharingScope(id, {
        organizationId: organization.id, departmentId: department, expectedRole: existing, role: grant,
      });
      const role = grant === "none" ? null : grant;
      setDirectory({ ...directory,
        organization: department ? organization : { ...organization, role },
        departments: departments.map(item => item.id === department ? { ...item, role } : item),
      });
      setNotice(scopeName + (role ? "已设为" + accessName[role] : "授权已移除"));
    } catch (error) {
      if (error instanceof ApiRequestError && error.status === 409) {
        setNotice("其他窗口已修改权限，已重新读取，请核对后再保存。");
        setDepartment("");
        setDirectory(undefined);
        setAttempt(value => value + 1);
      } else setNotice("保存失败，请重新打开分享面板核对权限。");
    } finally { setSaving(false); }
  };
  const granted = organization ? [{...organization, name:"全体成员"}, ...departments].filter(item => item.role) : [];
  return <section className="share-directory" aria-label="成员目录">
    <div className="share-directory__bar">
      <strong>{organization?.name ?? "最近授权"}</strong>
      <button type="button" aria-expanded={open} disabled={busy}
        onClick={() => { setOpen(!open); setDepartment(""); setGrant(organization?.role ?? "none"); setSearch(""); setNotice(""); }}>选择成员</button>
    </div>
    {granted.length > 0 && <p className="share-directory__summary">
      {granted.map(item => item.name + " · " + accessName[item.role!]).join("，")}
    </p>}
    {open && <div className="share-directory__body">
      {organization && <label>成员范围<Select size="sm" aria-label="成员范围" disabled={busy}
        value={department} onChange={event => {
          const scope = event.target.value;
          setDepartment(scope);
          setGrant((scope ? departments.find(item => item.id === scope) : organization)?.role ?? "none");
          setNotice(""); setSearch("");
        }}>
        <option value="">全体成员</option>
        {departments.map(item => <option key={item.id} value={item.id}>{branch(item.id).map(key => byId.get(key)?.name).join(" / ")}</option>)}
      </Select></label>}
      <input type="search" aria-label="搜索成员" placeholder="搜索姓名或用户 ID" value={search}
        onChange={event => setSearch(event.target.value)} />
      <div className="share-directory__matches">
        {matches.slice(0, 40).map(item => <button type="button" key={item.userId} aria-label={"选择成员 " + item.userId} disabled={busy}
          onClick={() => { setOpen(false); pick(item.userId); }}>
          <span>{item.displayName}</span>
          <small>{item.displayName !== item.userId && item.userId}
            {item.departmentId && " · " + departments.find(dept => dept.id === item.departmentId)?.name}</small>
        </button>)}
        {matches.length === 0 && <p>{!organization && !members.length ? "还没有授权记录，可直接填写用户 ID。" : "未找到匹配成员"}</p>}
        {matches.length > 40 && <p>显示前 40 人，请输入更完整的姓名或 ID。</p>}
      </div>
      {organization && <>
        <label>按范围授权<Select size="sm" aria-label="按范围授权" value={grant} disabled={busy}
          onChange={event => { setGrant(event.target.value as Access); setNotice(""); }}>
          <option value="none">不授权</option><option value="viewer">可查看</option><option value="editor">可编辑</option>
        </Select></label>
        <p>适用于{scopeName}（当前另有 {roster.length} 人），包含以后加入的成员。搜索只筛选上方名单。</p>
        <button type="button" className="share-directory__apply" aria-label="保存范围权限"
          disabled={busy || existing === grant} onClick={() => void update()}>
          {grant === "none" ? "移除" + scopeName + "授权" : "设置" + scopeName + accessName[grant]}
        </button>
        {notice && <p role="status">{notice}</p>}
      </>}
    </div>}
  </section>;
}
