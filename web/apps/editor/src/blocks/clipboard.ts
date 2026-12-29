import { localWpsAvailable, originalWpsMarkup } from "../interaction/wpsPaste.js";
import { maxPictureRtf } from "../interaction/rtfPictures.js";
import { projectCellImages } from "./table/cellImages.js";
import type { RichText, TableCellImage } from "@open-office/schema/artifact";
import { richTextToClipboardDom } from "./richText.js";

export async function readTextClipboard(plainOnly = false): Promise<{ text: string; html: string; images?: Blob[]; rtf?: string }> {
  if (!navigator.clipboard) throw new Error("当前浏览器不支持读取剪贴板，请使用键盘粘贴");
  if (!plainOnly && typeof navigator.clipboard.read === "function") {
    const items = await navigator.clipboard.read();
    let text = ""; let html = "";
    const images: Blob[] = [];
    for (const item of items) {
      if (item.types.includes("text/plain")) text += await (await item.getType("text/plain")).text();
      if (item.types.includes("text/html")) html += await (await item.getType("text/html")).text();
      const image = item.types.find(type => type.startsWith("image/"));
      if (image && (!html || /<(?:img|v:imagedata)\b[^>]*\bsrc\s*=\s*["']?\s*(?:file|cid):/i.test(html))) images.push(await item.getType(image));
    }
    let rtf: string | undefined;
    if (/<(?:img|v:imagedata)\b/i.test(html) && items.length === 1 && items[0].types.includes("text/rtf")) {
      const data = await items[0].getType("text/rtf");
      if (data.size <= maxPictureRtf) rtf = await data.text();
    }
    if (!images.length && !rtf && items.length === 1 && localWpsAvailable()) {
      html = await originalWpsMarkup(html, text);
    }
    return { text, html, ...(images.length ? { images } : {}), ...(rtf ? { rtf } : {}) };
  }
  return { text: await navigator.clipboard.readText(), html: "" };
}

/** A cut is committed only after the browser accepts the clipboard payload. */
export async function writeTextClipboard(text: string, content?: RichText, images?: TableCellImage[], assetUrl?: (id: string) => string): Promise<void> {
  if (!navigator.clipboard) throw new Error("无法访问剪贴板，请使用键盘复制或剪切。");
  if (content && typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
    const container = document.createElement("div");
    const fragment = richTextToClipboardDom(content);
    container.append(assetUrl ? projectCellImages(fragment, images, assetUrl) : fragment);
    await navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob([text], { type: "text/plain" }),
      "text/html": new Blob([container.innerHTML], { type: "text/html" }),
    })]);
  } else {
    await navigator.clipboard.writeText(text);
  }
}
