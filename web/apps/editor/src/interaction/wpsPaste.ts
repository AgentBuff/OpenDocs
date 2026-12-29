import { authFetch } from "../auth/fetch.js";
import { getCurrentAccessToken } from "../auth/storage.js";

export function localWpsAvailable() {
  return typeof location !== "undefined" && location.protocol === "http:" &&
    ["127.0.0.1", "localhost", "[::1]"].includes(location.hostname) &&
    /^Mac/.test(navigator.platform) && !!getCurrentAccessToken();
}

// Chrome sanitizes HTML returned to the context menu. Only ask for the
// original representation when the clipboard contains WPS temporary images.
export function hasWpsPictures(html: string) {
  return html.length <= 5_000_000 && /<img\b[^<>]{0,4096}?\ssrc=["']file:[^"'<>]*\/wps[\da-z_-]+\.(?:jpe?g|png|bmp|gif)["']/i.test(html);
}

export async function originalWpsMarkup(html: string, text: string) {
  if (!hasWpsPictures(html)) return html;
  // The project's DOM definitions predate Chromium's unsanitized read option.
  const clipboard = navigator.clipboard as Clipboard & {
    read(options: { unsanitized: string[] }): Promise<ClipboardItem[]>;
  };
  const items = await clipboard.read({ unsanitized: ["text/html"] });
  if (items.length === 1 && items[0].types.includes("text/plain") && items[0].types.includes("text/html")) {
    const plain = await (await items[0].getType("text/plain")).text();
    const raw = await (await items[0].getType("text/html")).text();
    const refs = (markup: string) => Array.from(markup.matchAll(/<img\b[^<>]*?\ssrc=["']file:\/+([^"'<>]+)["']/gi), m => m[1]);
    if (text === plain && hasWpsPictures(raw) && JSON.stringify(refs(raw)) === JSON.stringify(refs(html))) return raw;
  }
  throw new Error("剪贴板内容已变化，原文已保留，请重新复制。");
}

export async function resolveWpsPictures(html: string, documentId: string): Promise<string> {
  if (!hasWpsPictures(html)) return html;
  const token = getCurrentAccessToken();
  const hash = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(html));
  const digest = Array.from(new Uint8Array(hash), b => b.toString(16).padStart(2, "0")).join("");
  const verifySession = () => {
    if (!token || token !== getCurrentAccessToken()) throw new Error("登录账号已变化，原文已保留。");
  };
  verifySession();
  const response = await authFetch("/api/local/wps-paste", {
    method: "POST", mode: "same-origin", cache: "no-store", redirect: "error",
    headers: { "x-office-paste-sha256": digest, "x-office-paste-document": documentId },
    signal: AbortSignal.timeout(45000),
  });
  verifySession();
  if (response.status === 403) throw new Error("当前文档没有编辑权限，已停止粘贴。");
  if (response.status === 503) throw new Error("暂时无法核对文档权限，已停止粘贴。");
  if (response.status === 429) throw new Error("正在读取上一次粘贴，请稍后再试。");
  if (!response.ok || response.headers.get("x-office-paste-sha256") !== digest) throw new Error("无法核对 WPS 图片，原文已保留。请重新复制图文，或直接导入 DOCX。");
  const converted = await response.text();
  verifySession();
  if (!converted || hasWpsPictures(converted)) throw new Error("未取得完整的 WPS 图片，原文已保留。");
  return converted;
}
