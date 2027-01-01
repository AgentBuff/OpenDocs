import { useState } from "react";
import { ProductLogo, resolveProductUrl, type AgentContextPayload } from "@agentbuff/shell";
import { Sparkles } from "lucide-react";
import { authFetch } from "../auth/fetch.js";
import { getCurrentAccessToken } from "../auth/storage.js";

// The shared shell's generic handoff includes the selection in the URL and browser
// storage. Office always uses a single-use server reference instead.
export async function officeAgentUrl(context: AgentContextPayload): Promise<string> {
  const { title, selectionText, prompt, metadata } = context;
  const id = metadata?.artifactId;
  const token = getCurrentAccessToken();
  if (!token || typeof id !== "string") throw new Error("请登录 Office 后重试");
  const response = await authFetch("/api/artifacts/" + encodeURIComponent(id) + "/agent-context", {
    method: "POST", cache: "no-store", redirect: "error",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ title, selectionText: selectionText && Array.from(selectionText).slice(0, 1200).join(""), prompt, metadata }),
  });
  if (response.status === 400 && metadata?.sourceRanges) throw new Error("请检查来源是否重叠、隐藏、合并或包含数组及透视结果，选区和来源共限 1,200 字符");
  if (response.status === 403) throw new Error("请检查 Studio 权限。隐私填写、隐藏区域或受复制限制的文件无法发送。");
  if (response.status === 409) throw new Error("文件版本已变更，请同步后重新选择");
  if (!response.ok) throw new Error("无法准备选区，请稍后重试");
  const { reference } = await response.json();
  if (token !== getCurrentAccessToken() || typeof reference !== "string" || !/^[\da-f-]{36}$/.test(reference)) {
    throw new Error("选区已失效，请重新选择");
  }
  return resolveProductUrl("studio", { path: "/superagent", query: { office_ref: reference } });
}

export function OfficeAgentButton({ context, disabled, onPrepared }: { onPrepared?: () => void; disabled?: boolean; context: () => AgentContextPayload }) {
  const [pending, setPending] = useState(false);
  const [error, setError] = useState("");
  const send = async () => {
    setError("");
    let selection: AgentContextPayload;
    try { selection = context(); }
    catch (reason) { setError(reason instanceof Error ? reason.message : "无法读取选区"); return; }
    if (!Number.isSafeInteger(selection.metadata?.revision)) {
      setError("请等待文件加载完成后再发送");
      return;
    }
    const tab = window.open("about:blank", "_blank");
    if (!tab) { setError("请允许打开 Studio 窗口后重试"); return; }
    tab.opener = null;
    setPending(true);
    try {
      const url = await officeAgentUrl(selection);
      if (!tab.closed) { tab.location.replace(url); onPrepared?.(); }
    } catch (reason) {
      tab.close();
      setError(reason instanceof Error ? reason.message : "无法打开 Studio，请稍后重试");
    } finally {
      setPending(false);
    }
  };
  return <>
    <button type="button" disabled={pending || disabled} className="ab-ask-agent-btn ab-ask-agent-btn--subtle ab-ask-agent-btn--sm"
      title="选区仅保留 5 分钟，在 Studio 发送时读取" onMouseDown={e => e.preventDefault()} onClick={() => void send()}>
      <ProductLogo code="studio" size={14} />
      <span>{pending ? "准备中…" : "问 Studio"}</span>
      <Sparkles size={11} className="ab-ask-agent-spark" aria-hidden="true"/>
    </button>
    {error && <div className="oo-agent-transfer-error" role="alert">{error}
      <button type="button" aria-label="关闭提示" onClick={() => setError("")}>×</button>
    </div>}
  </>;
}
