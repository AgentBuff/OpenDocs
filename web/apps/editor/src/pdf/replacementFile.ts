import { writeForm } from "./writeForm.js";
import type { FormPlan } from "./formFields.js";
import { strToU8, zlibSync } from "fflate";

const decimal = (value: number) => {
  if (!Number.isFinite(value)) throw new Error("文字位置无效。");
  return String(Number(value.toFixed(5)));
};
const hex = (n: number, length = 2) => n.toString(16).padStart(length, "0");

export interface ReplacementLine {
  operator: number;
  text: string;
  x: number;
  y: number;
  size: number;
  width: number;
}

const em = 128;
const face = '128px "PingFang SC", "Microsoft YaHei", sans-serif';

// A Type 3 subset stores only the glyphs in the new line. Shapes are sampled
// once at a fixed resolution. Unicode maps and widths keep the text selectable.
function glyph(ctx: CanvasRenderingContext2D, char: string) {
  const { width, height } = ctx.canvas;
  ctx.clearRect(0, 0, width, height);
  ctx.font = face;
  const advance = ctx.measureText(char).width;
  ctx.fillText(char, 32, 160);
  const pixels = ctx.getImageData(0, 0, width, height).data;
  let path = "";
  for (let y = 0; y < height; y++) {
    let start = -1;
    for (let x = 0; x <= width; x++) {
      const ink = x < width && pixels[4 * (y * width + x) + 3]! >= 96;
      if (ink && start < 0) start = x;
      else if (!ink && start >= 0) {
        if (start === 0 || x === width || y === 0 || y === height - 1)
          throw new Error("文字超出字形范围，请换用常规字符。");
        path += `${start - 32} ${159 - y} ${x - start} 1 re\n`;
        start = -1;
      }
    }
  }
  if ((!path && char.trim()) || !advance)
    throw new Error("存在无法嵌入的字符，请换用常规中英文。");
  return {
    advance,
    stream: `${decimal(advance)} 0 -32 -48 192 160 d1\n${path}f\n`,
  };
}

// Invisible runs reuse the rendered page for ink and store just the advance.
function searchGlyph(ctx: CanvasRenderingContext2D, char: string) {
  const advance = Math.max(1, ctx.measureText(char).width);
  return { advance, stream: decimal(advance) + " 0 d0\n" };
}

// The new file has a fresh object graph. No source content streams, links,
// attachments, incremental updates or metadata are copied into the download.
export class ReplacementFile {
  private objects: Uint8Array[] = [new Uint8Array(), new Uint8Array()];
  private pages: number[] = [];
  private bytes = 0;
  private form?: ReturnType<typeof writeForm>;

  constructor(plan?: FormPlan) {
    if (plan)
      this.form = writeForm(plan, this.add.bind(this), this.put.bind(this));
  }
  private put(id: number, body: string) {
    const bytes = strToU8(body);
    this.bytes += bytes.length;
    if (this.bytes > 100 * 1024 * 1024)
      throw new Error("副本超过 100 MB，未生成下载。");
    this.objects[id - 1] = bytes;
  }

  private add(body: string, stream?: Uint8Array) {
    let bytes = strToU8(body);
    if (stream) {
      const head = strToU8(`<< ${body} /Length ${stream.length} >>\nstream\n`);
      const end = strToU8("\nendstream");
      bytes = new Uint8Array(head.length + stream.length + end.length);
      bytes.set(head);
      bytes.set(stream, head.length);
      bytes.set(end, head.length + stream.length);
    }
    this.bytes += bytes.length;
    if (this.bytes > 100 * 1024 * 1024)
      throw new Error("副本超过 100 MB，未生成下载。");
    return this.objects.push(bytes);
  }

  private font(text: string, searchable = false) {
    if (
      !text.trim() ||
      Array.from(text).length > (searchable ? 224 : 96) ||
      (!searchable &&
        !/^[\p{Script=Han}a-zA-Z0-9\p{P}\p{Sc} +−=×÷]+$/u.test(text))
    )
      throw new Error("请输入 1 至 96 个常用中英文、数字或标点。");
    const canvas = document.createElement("canvas");
    canvas.width = 224;
    canvas.height = 208;
    const ctx = canvas.getContext("2d", { willReadFrequently: true })!;
    ctx.font = face;
    const chars = [...new Set(text)];
    const codes = new Map<string, number>();
    const widths: number[] = [],
      paths: string[] = [],
      names: string[] = [],
      map: string[] = [];
    chars.forEach((char, index) => {
      const code = index + 1;
      codes.set(char, code);
      const { advance, stream } = searchable
        ? searchGlyph(ctx, char)
        : glyph(ctx, char);
      const id = this.add("/Filter /FlateDecode", zlibSync(strToU8(stream)));
      names.push("/g" + code);
      paths.push(`/g${code} ${id} 0 R`);
      widths.push(advance);
      const unicode = char
        .split("")
        .map((c) => hex(c.charCodeAt(0), 4))
        .join("");
      map.push(`<${hex(code)}> <${unicode}>`);
    });
    const unicode = this.add(
      "",
      strToU8(`/CIDInit /ProcSet findresource begin
12 dict begin begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def
/CMapName /DocsUnicode def /CMapType 2 def
1 begincodespacerange <00> <ff> endcodespacerange
${Array.from({ length: Math.ceil(map.length / 100) }, (_, i) => {
  const batch = map.slice(i * 100, i * 100 + 100);
  return batch.length + " beginbfchar\n" + batch.join("\n") + "\nendbfchar";
}).join("\n")}
endcmap CMapName currentdict /CMap defineresource pop end end`),
    );
    const id = this
      .add(`<< /Type /Font /Subtype /Type3 /FontBBox [-32 -48 192 160]
/FontMatrix [${1 / em} 0 0 ${1 / em} 0 0] /Resources << >>
/CharProcs << ${paths.join(" ")} >> /FirstChar 1 /LastChar ${chars.length} /Widths [${widths.map(decimal).join(" ")}]
/Encoding << /Type /Encoding /Differences [1 ${names.join(" ")}] >> /ToUnicode ${unicode} 0 R >>`);
    let width = 0;
    const encoded = Array.from(text, (char) => {
      const code = codes.get(char)!;
      width += widths[code - 1]! / em;
      return hex(code);
    }).join("");
    return { id, width, encoded };
  }

  page(
    width: number,
    height: number,
    canvas: HTMLCanvasElement,
    jpeg: Uint8Array,
    line?: ReplacementLine,
    retained: readonly ReplacementLine[] = [],
  ) {
    const image = this.add(
      `/Type /XObject /Subtype /Image /Width ${canvas.width} /Height ${canvas.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode`,
      jpeg,
    );
    let content = `q ${decimal(width)} 0 0 ${decimal(height)} 0 0 cm /Background Do Q\n`;
    const fonts: string[] = [];
    // Keep the source stream order for readers that copy text sequentially.
    const runs = line
      ? [...retained, line].sort((a, b) => a.operator - b.operator)
      : retained;
    for (const item of runs) {
      const subset = this.font(item.text, item !== line);
      const key = "/F" + (fonts.length + 1);
      fonts.push(key + " " + subset.id + " 0 R");
      if (item === line) {
        const size = Math.min(line.size, line.width / subset.width);
        if (size < line.size * 0.6)
          throw new Error("替换文字过长，请缩短后再试。");
        content += `BT ${key} ${decimal(size)} Tf 0 Tr 100 Tz ${decimal(line.x)} ${decimal(height - line.y)} Td <${subset.encoded}> Tj ET\n`;
        continue;
      }
      const percent = (item.width / (item.size * subset.width)) * 100;
      content += `BT ${key} ${decimal(item.size)} Tf 3 Tr ${decimal(percent)} Tz ${decimal(item.x)} ${decimal(height - item.y)} Td <${subset.encoded}> Tj ET\n`;
    }
    const font = fonts.length ? "/Font << " + fonts.join(" ") + " >>" : "";
    const stream = this.add("", strToU8(content));
    const pageIndex = this.pages.length;
    const widgets = this.form?.annotations[pageIndex] ?? [];
    const annots = widgets.length
      ? "/Annots [" + widgets.map((id) => id + " 0 R").join(" ") + "]"
      : "";
    const body = `<< /Type /Page /Parent 2 0 R ${annots} /MediaBox [0 0 ${decimal(width)} ${decimal(height)}] /Resources << /XObject << /Background ${image} 0 R >> ${font} >> /Contents ${stream} 0 R >>`;
    if (this.form) {
      const id = this.form.pages[pageIndex]!;
      this.put(id, body);
      this.pages.push(id);
    } else this.pages.push(this.add(body));
  }

  finish() {
    const form = this.form ? "/AcroForm " + this.form.catalog + " 0 R" : "";
    this.objects[0] = strToU8("<< /Type /Catalog /Pages 2 0 R " + form + " >>");
    this.objects[1] = strToU8(
      `<< /Type /Pages /Count ${this.pages.length} /Kids [${this.pages.map((n) => n + " 0 R").join(" ")}] >>`,
    );
    const header = strToU8("%PDF-1.7\n%äüöß\n");
    const chunks: BlobPart[] = [header];
    let offset = header.length;
    let xref = `xref\n0 ${this.objects.length + 1}\n0000000000 65535 f \n`;
    this.objects.forEach((bytes, index) => {
      const head = index + 1 + " 0 obj\n",
        end = "\nendobj\n";
      xref += String(offset).padStart(10, "0") + " 00000 n \n";
      chunks.push(head, bytes as Uint8Array<ArrayBuffer>, end);
      offset += head.length + bytes.length + end.length;
    });
    chunks.push(
      xref +
        `trailer\n<< /Size ${this.objects.length + 1} /Root 1 0 R >>\nstartxref\n${offset}\n%%EOF\n`,
    );
    return new Blob(chunks, { type: "application/pdf" });
  }
}
