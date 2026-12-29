import { presentationAttachmentId } from "@open-office/schema";
import { webLink } from "@open-office/schema/artifact";
import { api } from "../api.js";

export function presentationLinkInfo(source: string, name: string | null, artifactId: string, playback = false) {
  const attachment = presentationAttachmentId(source);
  const url = webLink(source);
  const document = source.startsWith("?doc=") && /^\?doc=[\w-]+(?:&shared=1)?$/.test(source);
  const label = name || (document ? "在线文档" : attachment ? "本地文件" : url?.host || "嵌入对象");
  const href = attachment && /^[\w-]+$/.test(attachment) ? api.assetUrl(artifactId, attachment)
    : document ? source : url?.href;
  const details = attachment ? (playback ? "下载原文件 ↓" : "本地文件")
    : document ? "在新窗口打开 ↗" : url ? (label === url.host ? "打开网页 ↗" : url.host + " ↗") : "不支持的链接";
  return { attachment, label, href, details };
}
