import { useState } from "react";
import { downloadAuthenticatedFile } from "../auth/index.js";
import { startFileDownload } from "../interaction/fileDownload.js";
import { FloatingNoticeCard } from "../chrome/FloatingNotice.js";

function describe(warning: string) {
  const [part, reason] = warning.split(" — ");
  if (reason === "package part is not modeled") {
    if (part.startsWith("docProps/")) return "未保留文件属性";
    if (part.startsWith("xl/theme/")) return "未保留工作簿主题";
  }
  if (reason === "theme/indexed font colors or advanced font effects are not modeled") return "部分字体效果或颜色可能变化";
  if (reason === "theme/indexed style colors are not modeled") return "部分主题色或索引色可能变化";
  if (reason === "unsupported worksheet hyperlink, target or display metadata") return "部分链接、跳转目标或提示未保留";
  return undefined;
}

export function SpreadsheetImportReport({ id, title, warnings, close }: {
  id: string; title: string; warnings: readonly string[]; close(): void;
}) {
  const [error, setError] = useState("");
  async function original() {
    setError("");
    try {
      await downloadAuthenticatedFile("/api/artifacts/" + encodeURIComponent(id) + "/source", title || "表格.xlsx");
    } catch (e) {
      setError(e instanceof Error ? e.message : "下载失败，请确认访问权限后重试。");
    }
  }
  function download() {
    const a = document.createElement("a");
    a.download = (title || "表格") + "-导入报告.txt";
    a.href = URL.createObjectURL(new Blob(["\ufeff", warnings.join("\r\n")], { type: "text/plain;charset=utf-8" }));
    startFileDownload(a);
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }
  return <FloatingNoticeCard as="aside" tone="warning" ariaLabel="Excel 导入报告"
    title={'导入完成，' + warnings.length + ' 项差异需确认'}
    actions={<>
      <button type="button" onClick={() => void original()}>下载原始文件</button>
      <button type="button" onClick={download}>下载导入报告</button>
      <button type="button" className="oo-notify-btn--primary" onClick={close}>关闭报告</button>
    </>}>
    {error && <p role="alert">{error}</p>}
    <p>建议对照原文件检查。刷新或离开前可下载完整报告。</p>
    <ul className="oo-notify-card__list">
      {warnings.slice(0, 50).map((warning, index) => {
        const text = describe(warning);
        return <li key={index}>{text ? text + " · " + warning.split(" — ")[0] : warning}</li>;
      })}
    </ul>
    {warnings.length > 50 && <p>其余 {warnings.length - 50} 项请查看下载的报告。</p>}
  </FloatingNoticeCard>;
}
