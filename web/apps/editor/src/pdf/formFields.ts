import {
  PermissionFlag,
  type PDFDocumentProxy,
  type PDFPageProxy,
} from "pdfjs-dist";
import type { ReplacementLine } from "./replacementFile.js";

export type Option = { value: string; label: string };
export type Widget = {
  id: string;
  page: number;
  left: number;
  top: number;
  width: number;
  height: number;
  pageHeight: number;
  print: boolean;
  name: string;
  flags: number;
  kind: "text" | "combo" | "check" | "radio";
  value: string;
  options: Option[];
  on: string;
  maxLen: number;
  alignment: number;
  size: number;
};
export type FormPlan = {
  pages: Widget[][];
  groups: Map<string, Widget[]>;
};

function requireForm(ok: unknown, message = "字段格式不受支持"): asserts ok {
  if (!ok)
    throw new Error(message + "，无法保留表单。可取消勾选后导出静态副本。");
}
function string(value: unknown, max = 2048) {
  requireForm(
    typeof value === "string" &&
      value.length <= max &&
      !/[\p{Cf}\p{Cs}\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/u.test(value),
  );
  return value;
}
function integer(value: unknown, max = 0x7fffffff) {
  requireForm(
    typeof value === "number" &&
      Number.isInteger(value) &&
      value >= 0 &&
      value <= max,
  );
  return value;
}

export function overlapsField(line: ReplacementLine, widgets: Widget[]) {
  return widgets.some(
    (w) =>
      line.x < w.left + w.width &&
      w.left < line.x + line.width &&
      line.y - 1.2 * line.size < w.top + w.height &&
      w.top < line.y + 0.4 * line.size,
  );
}

function widget(page: PDFPageProxy, a: Record<string, unknown>): Widget {
  const flags = integer(a.fieldFlags);
  const annotationFlags = integer(a.annotationFlags);
  // Never turn protected, hidden or conditional fields into accessible values.
  requireForm(
    !a.hidden &&
      !a.password &&
      !a.oc &&
      !(annotationFlags & (1 | 2 | 32 | 256)) &&
      !(flags & (8192 | 1048576)),
    "含隐藏、密码、文件选择或条件显示字段",
  );
  requireForm(
    !a.actions &&
      !a.pushButton &&
      !a.richText &&
      !a.comb &&
      !a.noHTML &&
      !(annotationFlags & (64 | 128 | 512)),
    "含脚本、按钮或特殊保护字段",
  );
  requireForm(!a.rotation && !page.rotate, "含旋转字段或旋转表单页");
  const view = page.getViewport({ scale: 1 });
  requireForm(
    Array.isArray(a.rect) &&
      a.rect.length === 4 &&
      a.rect.every(Number.isFinite),
  );
  const [x, y] = view.convertToViewportPoint(a.rect[0], a.rect[1]);
  const [x2, y2] = view.convertToViewportPoint(a.rect[2], a.rect[3]);
  const left = Math.min(x, x2),
    top = Math.min(y, y2),
    width = Math.abs(x - x2),
    height = Math.abs(y - y2);
  requireForm(
    left >= 0 &&
      top >= 0 &&
      width >= 3 &&
      height >= 3 &&
      left + width <= view.width + 0.01 &&
      top + height <= view.height + 0.01,
    "字段超出页面",
  );
  const name = string(a.fieldName, 256);
  requireForm(
    name.trim() &&
      !/[\r\n\t]/.test(name) &&
      name.split(".").length <= 32 &&
      name.split(".").every(Boolean),
    "字段名无效",
  );
  const appearance = a.defaultAppearanceData as
    { fontSize?: number } | undefined;
  const size = appearance?.fontSize;
  const w: Widget = {
    id: string(a.id, 128),
    page: page.pageNumber,
    left,
    top,
    width,
    height,
    pageHeight: view.height,
    print: !!(annotationFlags & 4),
    name,
    flags,
    kind: "text",
    value: "",
    options: [],
    on: "",
    maxLen: 0,
    alignment: 0,
    size: typeof size === "number" && size >= 3 && size <= 128 ? size : 0,
  };
  if (a.fieldType === "Tx") {
    requireForm(!(flags & ~(7 | 4096 | 4194304 | 8388608)), "含特殊文本格式");
    w.value = string(a.fieldValue ?? "");
    w.maxLen = integer(a.maxLen ?? 0, 100000);
    w.alignment = integer(a.textAlignment ?? 0, 2);
  } else if (a.fieldType === "Btn" && (a.checkBox || a.radioButton)) {
    requireForm(!(flags & ~(7 | 16384 | 32768)));
    w.kind = a.checkBox ? "check" : "radio";
    w.on = string(a.checkBox ? a.exportValue : a.buttonValue, 100);
    requireForm(
      /^[a-zA-Z0-9_.+-]+$/.test(w.on) && w.on !== "Off",
      "按钮导出值不受支持",
    );
    w.value = string(a.fieldValue ?? "Off", 100);
    requireForm(w.kind === "radio" || w.value === w.on || w.value === "Off");
  } else if (a.fieldType === "Ch" && a.combo) {
    requireForm(
      !(flags & ~(7 | 131072 | 262144 | 524288 | 4194304)) && !a.multiSelect,
    );
    requireForm(
      Array.isArray(a.options) &&
        a.options.length > 0 &&
        a.options.length <= 128,
    );
    w.kind = "combo";
    w.options = a.options.map((item) => ({
      value: string(item?.exportValue, 256),
      label: string(item?.displayValue, 256),
    }));
    requireForm(
      new Set(w.options.map((o) => o.value)).size === w.options.length,
      "下拉选项的值重复",
    );
    requireForm(Array.isArray(a.fieldValue) && a.fieldValue.length <= 1);
    w.value = string(a.fieldValue[0] ?? "", 256);
    requireForm(
      !w.value || flags & 262144 || w.options.some((o) => o.value === w.value),
    );
  } else requireForm(false, "含签名或暂未支持的表单类型");
  return w;
}

// Reconstruct only checked widget data. No source actions, extra values, file
// specifications or embedded objects enter the replacement file.
export async function readForm(
  doc: PDFDocumentProxy,
  signal: AbortSignal,
): Promise<FormPlan> {
  const permissions = await doc.getPermissions();
  requireForm(
    !permissions ||
      (permissions.has(PermissionFlag.MODIFY_CONTENTS) &&
        permissions.has(PermissionFlag.COPY) &&
        permissions.has(PermissionFlag.FILL_INTERACTIVE_FORMS)),
    "文件限制填写",
  );
  const info = (await doc.getMetadata()).info as {
    IsXFAPresent?: boolean;
    IsSignaturesPresent?: boolean;
  };
  requireForm(
    !info.IsXFAPresent && !doc.isPureXfa && !info.IsSignaturesPresent,
    "含 XFA 或数字签名",
  );
  requireForm(doc.numPages <= 50);
  const groups = new Map<string, Widget[]>(),
    pages: Widget[][] = [];
  const ids = new Map<string, Widget>();
  let length = 0,
    area = 0;
  for (let n = 1; n <= doc.numPages; n++) {
    signal.throwIfAborted();
    const page = await doc.getPage(n);
    const items: Widget[] = [];
    for (const a of await page.getAnnotations({ intent: "any" })) {
      if (a.subtype !== "Widget") continue;
      const w = widget(page, a);
      area += Math.ceil(w.width * 2) * Math.ceil(w.height * 2);
      requireForm(area <= 24000000, "表单面积过大");
      const { id } = w;
      requireForm(
        id && !ids.has(id) && ids.size < 256,
        "字段重复或超过 256 个",
      );
      ids.set(id, w);
      length +=
        w.name.length +
        w.value.length +
        w.options.reduce((sum, o) => sum + o.label.length + o.value.length, 0);
      requireForm(length <= 131072, "表单内容过多");
      const group = groups.get(w.name) ?? [];
      requireForm(
        group.every(
          (v) =>
            v.kind === w.kind &&
            v.flags === w.flags &&
            v.value === w.value &&
            v.maxLen === w.maxLen &&
            v.alignment === w.alignment &&
            JSON.stringify(v.options) === JSON.stringify(w.options) &&
            (v.kind !== "check" || v.on === w.on),
        ),
        "同名字段配置不一致",
      );
      group.push(w);
      groups.set(w.name, group);
      items.push(w);
    }
    pages.push(items);
  }
  const fields = await doc.getFieldObjects();
  requireForm(fields && groups.size, "未找到可填写的字段");
  const types = {
    text: "text",
    check: "checkbox",
    radio: "radiobutton",
    combo: "combobox",
  };
  for (const [name, entries] of fields) {
    signal.throwIfAborted();
    for (const entry of entries) {
      const a = entry as {
        id: string;
        type?: string;
        hidden?: boolean;
        actions?: unknown;
      };
      requireForm(!a.hidden && !a.actions, "含隐藏字段或脚本");
      if (!a.type) continue; // Non-terminal field containing child widgets.
      const w = ids.get(a.id);
      requireForm(
        w && w.name === name && types[w.kind] === a.type,
        "含不可见或未匹配的字段",
      );
      ids.delete(a.id);
    }
  }
  requireForm(!ids.size, "页面包含未登记的表单字段");
  for (const [name, group] of groups) {
    for (
      let dot = name.indexOf(".");
      dot >= 0;
      dot = name.indexOf(".", dot + 1)
    )
      requireForm(!groups.has(name.slice(0, dot)), "表单子项与字段名冲突");
    const w = group[0]!;
    if (w.kind === "radio") {
      requireForm(
        new Set(group.map((v) => v.on)).size === group.length &&
          (w.value === "Off" || group.some((v) => v.on === w.value)),
        "单选组状态冲突",
      );
    }
  }
  return { pages, groups };
}
