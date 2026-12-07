import type { RichText } from "@open-office/schema/artifact";
import { richTextToDom } from "./richText.js";

export async function readTextClipboard(plainOnly = false): Promise<{ text: string; html: string }> {
  if (!navigator.clipboard) throw new Error("当前浏览器不支持读取剪贴板，请使用键盘粘贴");
  if (!plainOnly && typeof navigator.clipboard.read === "function") {
    const items = await navigator.clipboard.read();
    let text = ""; let html = "";
    for (const item of items) {
      if (item.types.includes("text/plain")) text += await (await item.getType("text/plain")).text();
      if (item.types.includes("text/html")) html += await (await item.getType("text/html")).text();
    }
    return { text, html };
  }
  return { text: await navigator.clipboard.readText(), html: "" };
}

/** A cut is committed only after the browser accepts the clipboard payload. */
export async function writeTextClipboard(text: string, content?: RichText): Promise<void> {
  if (!navigator.clipboard) throw new Error("无法访问剪贴板，请使用键盘复制或剪切。");
  if (content && typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
    const container = document.createElement("div");
    container.append(richTextToDom(content));
    await navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob([text], { type: "text/plain" }),
      "text/html": new Blob([container.innerHTML], { type: "text/html" }),
    })]);
  } else {
    await navigator.clipboard.writeText(text);
  }
}
