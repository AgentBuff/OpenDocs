import { strToU8, zlibSync } from "fflate";
import type { FormPlan, Widget } from "./formFields.js";

type Add = (body: string, stream?: Uint8Array) => number;
const ref = (n: number) => n + " 0 R";
const num = (v: number) => Number(v.toFixed(4));
const utf16 = (value: string) =>
  "<feff" +
  value
    .split("")
    .map((c) => c.charCodeAt(0).toString(16).padStart(4, "0"))
    .join("") +
  ">";
const defaultStyle = "/DA (/Helv 0 Tf 0 g)";

// The initial appearance is separate from the page background. Viewers can
// regenerate it after editing, while /V remains the actual Unicode value.
function appearance(w: Widget, add: Add) {
  const width = num(w.width),
    height = num(w.height);
  const body =
    "/Type /XObject /Subtype /Form /BBox [0 0 " + width + " " + height + "]";
  const bg =
    "1 g 0 0 " +
    width +
    " " +
    height +
    " re f 0.5 G 0.75 w 0.4 0.4 " +
    num(width - 0.8) +
    " " +
    num(height - 0.8) +
    " re S\n";
  if (w.kind === "check" || w.kind === "radio") {
    const mark =
      w.kind === "check"
        ? "0 0.28 0.68 RG 0.12 w 0.18 0.5 m 0.42 0.24 l 0.83 0.78 l S"
        : "0 0.28 0.68 rg 0.5 0.2 m 0.9 0.2 0.9 0.8 0.5 0.8 c 0.1 0.8 0.1 0.2 0.5 0.2 c f";
    const off = add(body + " /Resources <<>>", strToU8(bg));
    const on = add(
      body + " /Resources <<>>",
      strToU8(bg + width + " 0 0 " + height + " 0 0 cm " + mark),
    );
    const state = w.value === w.on ? w.on : "Off";
    return (
      "/AS /" +
      state +
      " /AP << /N << /Off " +
      ref(off) +
      " /" +
      w.on +
      " " +
      ref(on) +
      " >> >>"
    );
  }
  const text = w.options.find((o) => o.value === w.value)?.label ?? w.value;
  const scale = Math.min(2, 2048 / width, 1024 / height);
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.ceil(width * scale));
  canvas.height = Math.max(1, Math.ceil(height * scale));
  const ctx = canvas.getContext("2d")!;
  ctx.scale(scale, scale);
  ctx.fillStyle = "white";
  ctx.fillRect(0, 0, width + 1, height + 1);
  ctx.strokeStyle = "#808080";
  ctx.lineWidth = 0.75;
  ctx.strokeRect(0.4, 0.4, width - 0.8, height - 0.8);
  const lines = text.split(/\r\n?|\n/);
  const size = Math.min(w.size || 12, height / (lines.length * 1.2));
  ctx.font = size + 'px "PingFang SC", "Microsoft YaHei", sans-serif';
  ctx.fillStyle = "black";
  ctx.textBaseline = "middle";
  ctx.textAlign =
    w.alignment === 2 ? "right" : w.alignment === 1 ? "center" : "left";
  const left =
    w.alignment === 2 ? width - 2 : w.alignment === 1 ? width / 2 : 2;
  for (const [i, line] of lines.entries())
    ctx.fillText(
      line,
      left,
      lines.length > 1 ? size * (0.6 + i * 1.2) : height / 2,
      Math.max(1, width - 4),
    );
  const rgba = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
  const gray = new Uint8Array(canvas.width * canvas.height);
  for (let i = 0; i < gray.length; i++) gray[i] = rgba[i * 4]!;
  const image = add(
    "/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /BitsPerComponent 8 /Width " +
      canvas.width +
      " /Height " +
      canvas.height +
      " /Filter /FlateDecode",
    zlibSync(gray),
  );
  canvas.width = canvas.height = 0;
  const stream = add(
    body + " /Resources << /XObject << /Initial " + ref(image) + " >> >>",
    strToU8("q " + width + " 0 0 " + height + " 0 0 cm /Initial Do Q"),
  );
  return "/AP << /N " + ref(stream) + " >>";
}

function attributes(w: Widget) {
  if (w.kind === "check" || w.kind === "radio")
    return "/FT /Btn /V /" + w.value;
  const value = utf16(w.value);
  if (w.kind === "text")
    return (
      "/FT /Tx " +
      defaultStyle +
      " /V " +
      value +
      " /Q " +
      w.alignment +
      (w.maxLen ? " /MaxLen " + w.maxLen : "")
    );
  const items = w.options
    .map((o) => "[" + utf16(o.value) + " " + utf16(o.label) + "]")
    .join(" ");
  return "/FT /Ch " + defaultStyle + " /Opt [" + items + "] /V " + value;
}

export function writeForm(
  form: FormPlan,
  add: Add,
  put: (id: number, value: string) => void,
) {
  const pages = form.pages.map(() => add(""));
  const annotations = form.pages.map(() => [] as number[]);
  const font = add(
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  );
  // PDF partial field names cannot contain dots. Rebuild the field tree,
  // including a single parent for all widgets of the same radio group.
  const tree = new Map<string, { id: number; children: number[] }>();
  tree.set("", { id: 0, children: [] });
  for (const [name, widgets] of form.groups) {
    const parts = name.split(".");
    let prefix = "";
    for (const part of parts) {
      const next = prefix ? prefix + "." + part : part;
      if (!tree.has(next)) {
        const id = add("");
        tree.get(prefix)!.children.push(id);
        tree.set(next, { id, children: [] });
      }
      prefix = next;
    }
    const field = tree.get(name)!;
    for (const widget of widgets) {
      const p = widget.page - 1;
      const { left, top, width, height, pageHeight } = widget;
      const rect = [
        left,
        pageHeight - top - height,
        left + width,
        pageHeight - top,
      ]
        .map(num)
        .join(" ");
      const id = add(
        "<< /Type /Annot /Subtype /Widget /Rect [" +
          rect +
          "] /Parent " +
          ref(field.id) +
          " /P " +
          ref(pages[p]!) +
          " /F " +
          (widget.print ? 4 : 0) +
          " " +
          appearance(widget, add) +
          " >>",
      );
      annotations[p]!.push(id);
      field.children.push(id);
    }
  }
  for (const [name, node] of tree) {
    if (!name) continue;
    const i = name.lastIndexOf(".");
    const parent =
      i < 0 ? "" : " /Parent " + ref(tree.get(name.slice(0, i))!.id);
    const widgets = form.groups.get(name);
    const field = widgets?.[0];
    const data = field ? " /Ff " + field.flags + " " + attributes(field) : "";
    put(
      node.id,
      "<< /T " +
        utf16(name.slice(i + 1)) +
        parent +
        data +
        " /Kids [" +
        node.children.map(ref).join(" ") +
        "] >>",
    );
  }
  const catalog = add(
    "<< /Fields [" +
      tree.get("")!.children.map(ref).join(" ") +
      "] " +
      defaultStyle +
      " /DR << /Font << /Helv " +
      ref(font) +
      " >> >> >>",
  );
  return { catalog, pages, annotations };
}
