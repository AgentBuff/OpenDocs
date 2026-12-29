import { useRef } from "react";
import { validResource, type Ending, type Picture, type Resource } from "./model.js";

export async function preparePhoto(file: File): Promise<Picture> {
  if (!["image/png", "image/jpeg", "image/webp"].includes(file.type) || file.size > 10 * 1024 * 1024)
    throw new Error("请选择 10 MiB 以内的 JPG、PNG 或 WebP 图片");
  const bitmap = await createImageBitmap(file).catch(() => { throw new Error("无法读取图片，请换一张重试"); });
  try {
    const canvas = document.createElement("canvas");
    for (const edge of [1600, 1200, 900, 640]) {
      const scale = Math.min(1, edge / Math.max(bitmap.width, bitmap.height));
      canvas.width = Math.max(1, Math.round(bitmap.width * scale));
      canvas.height = Math.max(1, Math.round(bitmap.height * scale));
      const ctx = canvas.getContext("2d")!;
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
      const src = canvas.toDataURL("image/jpeg", .84);
      if (src.startsWith("data:image/jpeg;base64,") && src.length <= 524311) return { src, alt: "" };
    }
    throw new Error("图片过大，请缩小后重试");
  } finally { bitmap.close(); }
}

type PhotoProps = { name: string; picture?: Picture; wait(busy: boolean): void; report(error: string): void; set(picture?: Picture): void };
export function PhotoField({ name, picture, wait, report, set }: PhotoProps) {
  const input = useRef<HTMLInputElement>(null);
  const load = async (file: File) => {
    wait(true); report("");
    try { set(await preparePhoto(file)); }
    catch (e) { report(e instanceof Error ? e.message : "图片处理失败"); }
    finally { wait(false); }
  };
  return <div className="collect-photo">
    <input type="file" hidden ref={input} aria-label={name + "文件"} accept="image/png,image/jpeg,image/webp"
      onChange={e => { const file = e.target.files?.[0]; e.target.value = ""; if (file) void load(file); }} />
    {picture && <img src={picture.src} alt={picture.alt || name} />}
    <div className="collect-row">
      <button onClick={() => input.current?.click()}>{(picture ? "更换" : "添加") + name}</button>
      {picture && <button onClick={() => set()}>移除{name}</button>}
    </div>
    {picture && <input aria-label={name + "说明"} placeholder="图片说明（可选）" maxLength={200}
      value={picture.alt} onChange={e => set({ ...picture, alt: e.target.value })} />}
  </div>;
}

export function LinkField({ name, link, set }: { name: string; link?: Resource; set(link?: Resource): void }) {
  if (!link) return <button onClick={() => set({ href: "", label: name === "跳转链接" ? "继续访问" : "查看详情" })}>添加{name}</button>;
  return <div className="collect-link-editor">
    <div className="collect-row">
      <label>{name}地址<input type="url" maxLength={8192} value={link.href} placeholder="https://"
        onChange={e => set({ ...link, href: e.target.value.trim() })} /></label>
      <label>{name}文字<input maxLength={120} value={link.label} onChange={e => set({ ...link, label: e.target.value })} /></label>
      <button onClick={() => set()}>移除{name}</button>
    </div>
    {!validResource(link) && <small>请填写完整的 http 或 https 地址与显示文字。</small>}
  </div>;
}

export function Photo({ picture, name }: { picture: Picture; name: string }) {
  return <figure className="collect-figure"><img src={picture.src} alt={picture.alt || name} />
    {picture.alt && <figcaption>{picture.alt}</figcaption>}</figure>;
}
export function Destination({ link, internal = false }: { link: Resource; internal?: boolean }) {
  if (!validResource(link, internal)) return null;
  return <a className="collect-destination" href={link.href} target="_blank" rel="noopener noreferrer">
    <span>{link.label} ↗</span> <small>{internal ? "在线文档 · 需访问权限" : new URL(link.href).host}</small>
  </a>;
}
export function EndContent({ ending }: { ending: Ending }) {
  return <>
    <p>{ending.closing}</p>
    {ending.closingImage && <Photo picture={ending.closingImage} name="结束页图片" />}
    {ending.closingLink && <Destination link={ending.closingLink} />}
  </>;
}
