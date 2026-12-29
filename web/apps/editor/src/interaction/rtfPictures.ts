import { writerPictureFields } from "./writerPictures.js";

// Writer and Word can expose temporary file URLs in HTML while providing
// the actual image bytes in text/rtf. Never dereference those file URLs.
// Accept PNG/JPEG payloads and a bounded shape header for missing image
// fields. Ignore the duplicate nonshppict fallback.
export const maxPictureRtf = 42_000_000;
function mismatch(): never {
  throw new Error(
    "剪贴板中缺少对应图片或图片顺序无法核对，原文已保留。右键粘贴缺图时请尝试键盘粘贴，或分批复制图片。",
  );
}

function rtfPictures(rtf: string, images: HTMLImageElement[]) {
  const count = images.length;
  let shape: { depth: number; start: number } | undefined;
  if (rtf.length > maxPictureRtf || !/^\{\\rtf1\b/.test(rtf)) mismatch();
  const files: Blob[] = [];
  let depth = 0,
    ignored = 0,
    picture = 0;
  let type = "",
    hex: string[] = [];
  for (const match of rtf.matchAll(
    /\\([a-zA-Z]+)(?:-?\d+)? ?|\\.|[{}]|[^\\{}]+/gs,
  )) {
    const [token, word] = match;
    if (word === "bin") mismatch(); // binary data can contain group delimiters
    if (token === "{") {
      if (++depth > 256) mismatch();
    } else if (token === "}") {
      if (depth === 0) mismatch();
      if (shape?.depth === depth) shape = undefined;
      if (ignored === depth) ignored = 0;
      if (picture === depth) {
        const data = hex.join("");
        if (
          !type ||
          !data.length ||
          data.length % 2 ||
          data.length > 40_000_000 ||
          !(type === "image/png" ? /^89504e470d0a1a0a/i : /^ffd8ff/i).test(data)
        )
          mismatch();
        const bytes = new Uint8Array(data.length / 2);
        for (let i = 0; i < bytes.length; i++)
          bytes[i] = parseInt(data.slice(i * 2, i * 2 + 2), 16);
        files.push(new Blob([bytes], { type }));
        picture = 0;
      }
      depth--;
    } else if (!ignored) {
      if (word === "nonshppict") ignored = depth;
      else if (word === "shpinst" && !picture)
        shape = { depth, start: match.index };
      else if (word === "pict") {
        if (picture || !depth || files.length >= count) mismatch();
        if (
          shape &&
          depth === shape.depth + 3 &&
          match.index - shape.start <= 16_384
        ) {
          writerPictureFields(
            images[files.length],
            rtf.slice(shape.start, match.index),
          );
        }
        shape = undefined;
        picture = depth;
        hex = [];
        type = "";
      } else if (picture && picture === depth) {
        if (word === "pngblip" || word === "jpegblip") {
          if (type) mismatch();
          type = word === "pngblip" ? "image/png" : "image/jpeg";
        } else if (!word) {
          if (!/^[\da-f\s]+$/i.test(token)) mismatch();
          hex.push(token.replace(/\s/g, ""));
        }
      }
    }
  }
  if (depth || files.length !== count) mismatch();
  return files;
}

export function bindClipboardPictures(
  images: HTMLImageElement[],
  files: readonly Blob[],
  rtf?: string,
) {
  const local = images.filter((img) =>
    /^(?:$|file:|cid:)/i.test(img.getAttribute("src")?.trim() ?? ""),
  );
  if (!local.length) return new Map<HTMLImageElement, Blob>();
  // A partial list of files can be a single composite preview. Never mix
  // that with RTF or guess offsets for mixed external and embedded images.
  if (files.length !== local.length) {
    if (!rtf || local.length !== images.length) mismatch();
    files = rtfPictures(rtf, local);
  }
  return new Map(local.map((img, i) => [img, files[i]]));
}
