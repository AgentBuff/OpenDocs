import { normalizeOfficeClipboard } from "./officeClipboard.js";
import type { RichText } from "@open-office/schema/artifact";
import { richTextFromHtml } from "../blocks/richText.js";

/** Parse textual clipboard paragraphs without letting the browser mutate multiple editables. */
export function clipboardTextParagraphs(clipboard: Pick<DataTransfer, "getData">): RichText[] | null {
  const html = clipboard.getData("text/html");
  if (html) {
    const parsed = new DOMParser().parseFromString(html, "text/html");
    if (parsed.body.querySelector("table,img,svg,canvas,video,audio,iframe,object")) {
      throw new Error("此处仅接受文字，原文已保留。请使用仅文本粘贴。");
    }
    normalizeOfficeClipboard(parsed);
    parsed.body.querySelectorAll("script,style,meta,link").forEach((element) => element.remove());
    const paragraphs: RichText[] = [];
    let clipboardParent: HTMLElement | null = null;
    let inline = document.createElement("div");
    const flush = () => { if (inline.childNodes.length) { paragraphs.push(richTextFromHtml(inline, clipboardParent)); inline = document.createElement("div"); } };
    const visit = (node: Node) => {
      if (node instanceof HTMLElement && /^(P|DIV|H[1-6]|BLOCKQUOTE|PRE|LI|UL|OL|SECTION|ARTICLE)$/.test(node.tagName)) {
        flush();
        if (node.querySelector("p,div,h1,h2,h3,h4,h5,h6,blockquote,pre,li")) {
          node.childNodes.forEach(visit); flush();
        } else paragraphs.push(richTextFromHtml(node, node));
      } else {
        if (!inline.childNodes.length && node.parentElement) clipboardParent = node.parentElement;
        inline.append(node.cloneNode(true));
      }
    };
    parsed.body.childNodes.forEach(visit); flush();
    if (paragraphs.length) return paragraphs;
  }
  const text = clipboard.getData("text/plain");
  return text ? text.replace(/\r\n?/g, "\n").split("\n").map((value) => ({ text: value, runs: [] })) : null;
}
