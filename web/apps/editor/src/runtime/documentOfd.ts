import { startFileDownload } from "../interaction/fileDownload.js";
// Project only the measured print pages. No editor DOM, active selection or
// collaboration metadata is serialized into the downloaded fixed-layout file.
import { strToU8, zipSync, type Zippable } from "fflate";
import { api } from "../api.js";
import { drawShape } from "../blocks/shapes/shapeView.js";
import { xml } from "./exportXml.js";

const ns = "http://www.ofdspec.org/2016";
const declaration = '<?xml version="1.0" encoding="UTF-8"?>';
const mm = (px: number) => Number(((px * 25.4) / 96).toFixed(4));
const box = (x: number, y: number, w: number, h: number) =>
  [x, y, w, h].map(mm).join(" ");
type Bounds = { left: number; top: number; right: number; bottom: number };
function cut(a: Bounds, b: Bounds) {
  const left = Math.max(a.left, b.left),
    top = Math.max(a.top, b.top);
  const right = Math.min(a.right, b.right),
    bottom = Math.min(a.bottom, b.bottom);
  return left >= right || top >= bottom ? null : { left, top, right, bottom };
}
function paint(color: string) {
  const rgb = color.match(/[\d.]+/g)?.map(Number);
  if (!rgb || rgb.length < 3 || rgb[3] === 0) return "";
  return `<ofd:FillColor Value="${rgb.slice(0, 3).join(" ")}" Alpha="${Math.round((rgb[3] ?? 1) * 255)}"/>`;
}
async function check(id: string) {
  const access = await api.documentAccess(id);
  if (access.role === "viewer" && !access.security.allowCopy)
    throw new Error("文件已禁止复制或导出。");
  if (access.watermark)
    throw new Error("文件启用了安全水印，不能导出无水印的 OFD。");
}
class Ofd {
  private files: Zippable = {};
  private pages: string[] = [];
  private fonts = new Map<string, number>();
  private pictures: string[] = [];
  private firstBox = "";
  private id = 0;
  private bytes = 0;
  private chars = 0;
  private add(path: string, root: string, body: string, attrs = "") {
    const value = strToU8(
      declaration +
        `<ofd:${root} xmlns:ofd="${ns}" ${attrs}>${body}</ofd:${root}>`,
    );
    this.reserve(value.length);
    this.files[path] = value;
  }
  private reserve(bytes: number) {
    this.bytes += bytes;
    if (this.bytes > 128 * 1024 * 1024)
      throw new Error("导出内容超过 128 MB，请拆分文档。");
  }
  private async image(
    ctx: CanvasRenderingContext2D,
    boundary: string,
    w: number,
    h: number,
  ) {
    const data = await new Promise<Blob>((resolve, reject) =>
      ctx.canvas.toBlob(
        (b) => (b ? resolve(b) : reject(new Error("页面图片编码失败。"))),
        "image/png",
      ),
    );
    this.reserve(data.size);
    const id = ++this.id,
      name = "Image_" + id + ".png";
    this.files["Doc_0/Res/" + name] = [
      new Uint8Array(await data.arrayBuffer()),
      { level: 0 },
    ];
    this.pictures.push(
      `<ofd:MultiMedia ID="${id}" Type="Image" Format="PNG"><ofd:MediaFile>${name}</ofd:MediaFile></ofd:MultiMedia>`,
    );
    return `<ofd:ImageObject ID="${++this.id}" ResourceID="${id}" Boundary="${boundary}" CTM="${mm(w)} 0 0 ${mm(h)} 0 0"/>`;
  }
  async page(sheet: HTMLElement) {
    const rect = sheet.getBoundingClientRect();
    if (!rect.width || !rect.height) throw new Error("分页预览已关闭。");
    const physical = box(0, 0, rect.width, rect.height);
    this.firstBox ||= physical;
    const path = `Pages/Page_${this.pages.length}/Content.xml`;
    this.pages.push(`<ofd:Page ID="${++this.id}" BaseLoc="${path}"/>`);
    const layer = ++this.id;
    const objects: string[] = [];
    const canvas = document.createElement("canvas");
    const ctx = canvas.getContext("2d")!;
    const boundary = (b: Bounds) =>
      box(
        b.left - rect.left,
        b.top - rect.top,
        b.right - b.left,
        b.bottom - b.top,
      );
    const fill = (b: Bounds, color: string) => {
      const ink = paint(color);
      if (!ink) return;
      const w = mm(b.right - b.left),
        h = mm(b.bottom - b.top);
      if (w <= 0 || h <= 0) return;
      objects.push(
        `<ofd:PathObject ID="${++this.id}" Boundary="${boundary(b)}" Stroke="false" Fill="true">${ink}<ofd:AbbreviatedData>M 0 0 L ${w} 0 L ${w} ${h} L 0 ${h} C</ofd:AbbreviatedData></ofd:PathObject>`,
      );
    };
    const text = (node: Text, style: CSSStyleDeclaration, clip: Bounds) => {
      const value = node.data;
      if (!value.trim()) return;
      const range = document.createRange();
      range.selectNodeContents(node);
      if (!cut(clip, range.getBoundingClientRect())) return;
      const size = parseFloat(style.fontSize);
      if (!(size > 0)) return;
      const name =
        style.fontFamily.split(",")[0]!.replace(/["']/g, "").trim() || "Arial";
      if (!this.fonts.has(name)) this.fonts.set(name, ++this.id);
      const font = this.fonts.get(name)!;
      ctx.font = style.fontWeight + " " + size + "px " + style.fontFamily;
      const metrics = ctx.measureText("国Hg");
      const ink = paint(style.color);
      if (!ink) return;
      let line = "",
        top = 0,
        height = 0,
        right = 0;
      const xs: number[] = [];
      const flush = () => {
        if (line.trim()) {
          this.chars += line.length;
          if (this.chars > 1000000) throw new Error("正文过长，请拆分后导出。");
          const ascent = metrics.fontBoundingBoxAscent || size * 0.86;
          const descent = metrics.fontBoundingBoxDescent || size * 0.14;
          const baseline = top + (height - ascent - descent) / 2 + ascent;
          for (const [decoration, y] of [
            ["underline", baseline + size * 0.1],
            ["line-through", baseline - size * 0.31],
          ] as const) {
            if (!style.textDecorationLine.includes(decoration)) continue;
            const mark = cut(
              {
                left: xs[0]!,
                right,
                top: y,
                bottom: y + Math.max(1, size / 16),
              },
              clip,
            );
            if (mark) fill(mark, style.textDecorationColor);
          }
          const delta = xs
            .slice(1)
            .map((x, i) => mm(x - xs[i]!))
            .join(" ");
          const attrs = `Font="${font}" Size="${mm(size)}" Weight="${Math.min(900, Math.max(100, Math.round(Number(style.fontWeight) / 100) * 100 || 400))}" Italic="${style.fontStyle === "italic"}"`;
          objects.push(
            `<ofd:TextObject ID="${++this.id}" Boundary="${physical}" ${attrs}>${ink}<ofd:TextCode X="${mm(xs[0]! - rect.left)}" Y="${mm(baseline - rect.top)}"${delta ? ' DeltaX="' + delta + '"' : ""}>${xml(line)}</ofd:TextCode></ofd:TextObject>`,
          );
        }
        xs.length = 0;
        line = "";
      };
      // The measured x advances include full-width CJK, kerning, and user spacing.
      // A print slice may contain the full text of a long paragraph on every
      // page. Skip off-page spans before measuring individual glyphs.
      const span = (start: number, end: number): void => {
        if (end - start > 256) {
          range.setStart(node, start);
          range.setEnd(node, end);
          if (!cut(clip, range.getBoundingClientRect())) {
            flush();
            return;
          }
          let mid = (start + end) >>> 1;
          if (/[\uDC00-\uDFFF]/.test(value[mid]!)) mid++;
          span(start, mid);
          span(mid, end);
          return;
        }
        let offset = start;
        for (const ch of value.slice(start, end)) {
          range.setStart(node, offset);
          offset += ch.length;
          range.setEnd(node, offset);
          const r = range.getBoundingClientRect();
          if (
            ch === "\n" ||
            r.height <= 0 ||
            !cut(clip, r) ||
            r.top + r.height / 2 < clip.top ||
            r.top + r.height / 2 >= clip.bottom
          ) {
            flush();
            continue;
          }
          if (line && Math.abs(r.top - top) > 1) flush();
          top = r.top;
          height = r.height;
          right = r.right;
          line += ch;
          xs.push(r.left);
        }
      };
      span(0, value.length);
      flush();
    };
    const visit = async (
      el: HTMLElement | SVGSVGElement,
      clip: Bounds,
    ): Promise<void> => {
      const style = getComputedStyle(el);
      if (
        style.display === "none" ||
        style.visibility === "hidden" ||
        style.opacity === "0"
      )
        return;
      // The connection overlay has overflow:visible and a fixed-size zoom
      // probe. Rasterize only its actual content, clipped to this sheet.
      if (el instanceof SVGSVGElement && el.classList.contains("shape-connections")) {
        const origin = el.getBoundingClientRect();
        const bounds = el.getBBox();
        const area = cut({left:origin.left+bounds.x-2,top:origin.top+bounds.y-2,
          right:origin.left+bounds.x+bounds.width+2,bottom:origin.top+bounds.y+bounds.height+2},clip);
        if (!area || !el.childElementCount) return;
        const w=area.right-area.left,h=area.bottom-area.top;
        const image=el.cloneNode(true) as SVGSVGElement;
        image.setAttribute("viewBox",[area.left-origin.left,area.top-origin.top,w,h].join(" "));
        image.setAttribute("width",String(w));
        image.setAttribute("height",String(h));
        const scale=Math.min(2,Math.sqrt(16000000/(w*h)));
        canvas.width=Math.ceil(w*scale);
        canvas.height=Math.ceil(h*scale);
        ctx.scale(scale,scale);
        await drawShape(ctx,image,0,0,w,h);
        objects.push(await this.image(ctx,boundary(area),w,h));
        canvas.width=canvas.height=0;
        return;
      }
      const b = el.getBoundingClientRect(),
        visible = cut(b, clip);
      if (visible) {
        fill(visible, style.backgroundColor);
        if (el === sheet && sheet.dataset.watermarkText) {
          const url = style.backgroundImage.match(
            /^url\(["']?(data:image\/svg\+xml[^"']+)["']?\)$/,
          )?.[1];
          if (!url) throw new Error("无法渲染文档水印。");
          const stamp = new Image();
          stamp.src = url;
          await stamp.decode();
          canvas.width = Math.ceil(b.width);
          canvas.height = Math.ceil(b.height);
          const pattern = ctx.createPattern(stamp, "repeat");
          if (!pattern) throw new Error("文档水印生成失败。");
          ctx.fillStyle = pattern;
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          objects.push(await this.image(ctx, physical, b.width, b.height));
          canvas.width = canvas.height = 0;
        }
        for (const edge of ["top", "bottom", "left", "right"] as const) {
          const width = parseFloat(
            style.getPropertyValue("border-" + edge + "-width"),
          );
          if (!(width > 0)) continue;
          const opposite = (
            {
              left: "right",
              right: "left",
              top: "bottom",
              bottom: "top",
            } as const
          )[edge];
          const stroke = cut(
            {
              ...b.toJSON(),
              [opposite]:
                b[edge] + (edge === "top" || edge === "left" ? width : -width),
            },
            clip,
          );
          if (stroke)
            fill(stroke, style.getPropertyValue("border-" + edge + "-color"));
        }
        if (el instanceof HTMLImageElement || el instanceof SVGSVGElement) {
          const w = visible.right - visible.left,
            h = visible.bottom - visible.top;
          const factor = Math.min(2, Math.sqrt(16000000 / (w * h)));
          canvas.width = Math.ceil(w * factor);
          canvas.height = Math.ceil(h * factor);
          ctx.scale(factor, factor);
          if (el instanceof SVGSVGElement) {
            // Use the full shape for the transform. The canvas clips any
            // portion outside this page, including a split across pages.
            await drawShape(
              ctx,
              el,
              b.left - visible.left,
              b.top - visible.top,
              b.width,
              b.height,
            );
          } else {
            const scale = Math.min(
              b.width / el.naturalWidth,
              b.height / el.naturalHeight,
            );
            const dw = el.naturalWidth * scale,
              dh = el.naturalHeight * scale;
            ctx.drawImage(
              el,
              b.left - visible.left + (b.width - dw) / 2,
              b.top - visible.top + (b.height - dh) / 2,
              dw,
              dh,
            );
          }
          objects.push(await this.image(ctx, boundary(visible), w, h));
          canvas.width = canvas.height = 0;
        }
      }
      if (
        style.overflowX === "hidden" ||
        style.overflowY === "hidden" ||
        style.overflow === "clip"
      ) {
        if (!visible) return;
        clip = visible;
      }
      const children=[...el.childNodes];
      if (children.some(n=>n instanceof HTMLElement&&n.dataset.shapeFloating)) {
        const layer=(n:ChildNode)=>n instanceof HTMLElement && n.dataset.shapeFloating ? Number(n.style.zIndex) : 0;
        children.sort((a,b)=>layer(a)-layer(b));
      }
      for (const node of children) {
        if (node instanceof Text) text(node, style, clip);
        else if (
          node instanceof HTMLElement ||
          (node instanceof SVGSVGElement &&
            node.matches(".document-shape,.shape-connections"))
        ) {
          await visit(node, clip);
        }
      }
    };
    await visit(sheet, rect);
    this.add(
      "Doc_0/" + path,
      "Page",
      `<ofd:Area><ofd:PhysicalBox>${physical}</ofd:PhysicalBox></ofd:Area><ofd:Content><ofd:Layer ID="${layer}" Type="Body">${objects.join("")}</ofd:Layer></ofd:Content>`,
    );
  }
  finish(title: string) {
    const fonts = Array.from(
      this.fonts,
      ([name, id]) =>
        `<ofd:Font ID="${id}" FontName="${xml(name)}" FamilyName="${xml(name)}"/>`,
    ).join("");
    const resources =
      (fonts ? "<ofd:Fonts>" + fonts + "</ofd:Fonts>" : "") +
      (this.pictures.length
        ? "<ofd:MultiMedias>" + this.pictures.join("") + "</ofd:MultiMedias>"
        : "");
    if (resources)
      this.add("Doc_0/DocumentRes.xml", "Res", resources, 'BaseLoc="Res"');
    this.add(
      "Doc_0/Document.xml",
      "Document",
      `<ofd:CommonData><ofd:MaxUnitID>${this.id}</ofd:MaxUnitID><ofd:PageArea><ofd:PhysicalBox>${this.firstBox}</ofd:PhysicalBox></ofd:PageArea>${resources ? "<ofd:DocumentRes>DocumentRes.xml</ofd:DocumentRes>" : ""}</ofd:CommonData><ofd:Pages>${this.pages.join("")}</ofd:Pages>`,
    );
    const id = crypto.randomUUID().replaceAll("-", "");
    this.add(
      "OFD.xml",
      "OFD",
      `<ofd:DocBody><ofd:DocInfo><ofd:DocID>${id}</ofd:DocID><ofd:Title>${xml(title)}</ofd:Title><ofd:Creator>AgentBuff Office</ofd:Creator></ofd:DocInfo><ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot></ofd:DocBody>`,
      'Version="1.0" DocType="OFD"',
    );
    return new Blob([new Uint8Array(zipSync(this.files, { level: 4 }))], {
      type: "application/ofd",
    });
  }
}
export async function downloadOfd(
  printable: HTMLElement,
  id: string,
  title: string,
) {
  await check(id);
  const doc = new Ofd();
  const sheets = Array.from(
    printable.querySelectorAll<HTMLElement>(".document-preview__paper"),
  );
  if (!sheets.length) throw new Error("尚未生成分页内容。");
  for (const sheet of sheets) {
    if (!printable.isConnected) return;
    await doc.page(sheet);
    if (sheets.length > 1)
      await new Promise((resolve) => setTimeout(resolve, 0));
  }
  const output = doc.finish(title);
  await check(id);
  if (!printable.isConnected) return;
  const a = document.createElement("a");
  a.href = URL.createObjectURL(output);
  a.download = (title.replace(/[\\/:*?"<>|]/g, "_") || "文档") + ".ofd";
  startFileDownload(a);
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}
