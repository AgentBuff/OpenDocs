import {
  validSmartValue,
  type GridRange,
  type SheetModel,
  type SmartField,
  type SmartTable,
  type SmartView,
} from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  pasteRangeCommand,
  parseDelimitedMatrix,
  setCellCommand,
  setSheetMetadataCommand,
} from "@open-office/spreadsheet-ui";

export type RecordRow = { row: number; values: unknown[]; attrs?: Record<number, Record<string, unknown>> };
export const kinds = {
  text: "文本",
  number: "数字",
  select: "单选",
  multiSelect: "多选",
  member: "成员",
  relation: "关联记录",
  date: "日期",
  checkbox: "复选框",
  image: "图片",
};
export const views = {
  grid: "表格",
  board: "看板",
  gallery: "画册",
  calendar: "日历",
  gantt: "甘特",
  form: "表单",
};
export function field(name: string, kind: SmartField["kind"] = "text", options: string[] = []): SmartField {
  return { name, kind, options };
}
export function newView(kind: SmartView["kind"], fields: SmartField[], existing: SmartView[]): SmartView {
  const v: SmartView = { kind, name: views[kind], query: "", descending: false };
  for (let i = 2; existing.some((x) => x.name === v.name); i++) v.name = views[kind] + i;
  if (kind === "board") {
    const choice = fields.findIndex((f) => f.kind === "select");
    const col = choice < 0 ? fields.findIndex((f) => f.kind !== "image") : choice;
    if (col >= 0) v.group = col;
  }
  const dates = fields.flatMap((f, i) => (f.kind === "date" ? [i] : []));
  if (kind === "gantt" || kind === "calendar") v.start = dates[0];
  if (kind === "gantt") v.end = dates[1] ?? dates[0];
  return v;
}

export function smartCommands(
  id: string,
  range?: GridRange,
  windows?: SpreadsheetGridProjection[],
): SemanticCommandInput[] {
  let fields = [
    field("事项"),
    field("状态", "select", ["待开始", "进行中", "已完成"]),
    field("负责人"),
    field("开始日期", "date"),
    field("截止日期", "date"),
    field("工时", "number"),
  ];
  const cells: { rowOffset: number; columnOffset: number; value: unknown; attrs: Record<string, never> }[] = [];
  let rowCount = 1;
  if (range && windows) {
    const width = range.endColumn - range.startColumn + 1;
    const columns = Array.from({ length: width }, () => new Map<number, unknown>());
    for (const w of windows)
      for (const c of w.cells) {
        const { row, column } = c.address;
        let value = c.value;
        if (c.formula) {
          const result = w.values[row + ":" + column];
          if (!result || result.type === "error") throw new Error("请修正公式错误后再生成智能表");
          value = result.type === "blank" ? undefined : result.value;
        }
        if (value == null || value === "") continue;
        if (!["number", "string", "boolean"].includes(typeof value)) throw new Error("请先将复杂内容转换为文本");
        columns[column - range.startColumn].set(row - range.startRow, value);
      }
    const used = new Set<string>();
    fields = columns.map((col, columnOffset) => {
      const title = String(col.get(0) ?? "").trim() || "字段" + (columnOffset + 1);
      if ([...title].length > 80) throw new Error("列名不能超过 80 字");
      let name = title;
      for (let i = 2; used.has(name); i++) name = [...title].slice(0, 74).join("") + " " + i;
      used.add(name);
      col.delete(0);
      const values = Array.from(col.values());
      const kind = !values.length
        ? "text"
        : values.every((v) => typeof v === "number")
          ? "number"
          : values.every((v) => typeof v === "boolean")
            ? "checkbox"
            : values.every((v) => validSmartValue(field(name, "date"), v))
              ? "date"
              : "text";
      for (const [rowOffset, value] of col) {
        rowCount = Math.max(rowCount, rowOffset + 1);
        cells.push({ rowOffset, columnOffset, value: kind === "text" ? String(value) : value, attrs: {} });
      }
      return field(name, kind);
    });
  }
  fields.forEach((f, columnOffset) => cells.push({ rowOffset: 0, columnOffset, value: f.name, attrs: {} }));
  const smartTable: SmartTable = { version: 1, fields, views: [newView("grid", fields, [])], announcement: "" };
  return [
    pasteRangeCommand(id, 0, 0, { rowCount, columnCount: fields.length, cells }),
    setSheetMetadataCommand(id, {
      smartTable,
      visibility: "visible",
      rowCount: null,
      columnCount: null,
      freeze: { rows: 1, columns: 0 },
      autoFilter: null,
      sort: null,
      conditionalFormats: [],
      dataValidations: [],
      mergedRanges: [],
      media: [],
    }),
  ];
}

export function records(sheet: SheetModel): RecordRow[] {
  const rows = new Map<number, RecordRow>();
  for (const c of sheet.cells) {
    if (!c.row) continue;
    const record: RecordRow = rows.get(c.row) ?? { row: c.row, values: [] };
    if (c.value != null) record.values[c.column] = c.value;
    if (Object.keys(c.attrs).length) (record.attrs ??= {})[c.column] = c.attrs;
    rows.set(c.row, record);
  }
  return Array.from(rows.values()).filter(record => record.values.length).sort((a, b) => a.row - b.row);
}
export function display(value: unknown): string {
  return value == null ? "" : value === true ? "是" : value === false ? "否" : String(value);
}
export function projectedRows(rows: RecordRow[], view: SmartView, fields: SmartField[], search: string) {
  const match = (r: RecordRow, column: number | undefined, q: string) =>
    !q.trim() ||
    fields.some(
      (f, i) =>
        f.kind !== "image" &&
        (column == null || i === column) &&
        (f.kind === "multiSelect" && column != null ? display(r.values[i]).split(",").includes(q) :
          ["select","member","relation"].includes(f.kind) && column != null
          ? r.values[i] === q
          : display(r.values[i]).toLowerCase().includes(q.trim().toLowerCase())),
    );
  const result = rows.filter(r => match(r, undefined, search) && match(r, view.filter, view.query)
    && (view.conditions ?? []).every(c => match(r, c.column, c.query)));
  if (view.sort != null) {
    const order = [{ column: view.sort, descending: view.descending }, ...(view.thenBy ?? [])];
    const collator = new Intl.Collator("zh-CN", { numeric: true });
    result.sort((a, b) => {
      for (const { column, descending } of order) {
        const x = a.values[column], y = b.values[column];
        // Keep blank cells last in both directions. A tie falls through to the next field.
        const delta = x == null || y == null ? Number(x == null) - Number(y == null)
          : (descending ? -1 : 1) * (typeof x === "number" && typeof y === "number"
            ? x - y : collator.compare(display(x), display(y)));
        if (delta) return delta;
      }
      return 0;
    });
  }
  return result;
}
export function convert(f: SmartField, raw: unknown) {
  if (raw == null || raw === "") return undefined;
  if (f.kind === "multiSelect" && typeof raw === "string") raw = raw.split(/[,，]/).map(v => v.trim()).join(",");
  if (validSmartValue(f, raw)) return raw;
  if (f.kind === "number" && typeof raw === "string" && raw.trim() && Number.isFinite(Number(raw)))
    return Number(raw);
  if (f.kind === "text" && !String(raw).startsWith("data:image/")) return display(raw);
  if (f.kind === "checkbox" && ["是", "否", "true", "false"].includes(String(raw)))
    return raw === "是" || raw === "true";
  throw new Error("「" + f.name + "」需要" + kinds[f.kind] + "类型的值");
}
export function changeColumn(sheet: SheetModel, rows: RecordRow[], index: number, updated: SmartField) {
  const table = sheet.metadata.smartTable!;
  const fields = table.fields.slice();
  if (!updated.name || fields.some((f, i) => i !== index && f.name === updated.name))
    throw new Error("请填写不重复的列名");
  if (
    (updated.kind === "select" || updated.kind === "multiSelect") &&
    (!updated.options.length ||
      updated.options.length > 100 ||
      new Set(updated.options).size !== updated.options.length ||
      updated.options.some((s) => [...s].length > 80))
  )
    throw new Error("请填写 1 至 100 个不重复的选项，每项最多 80 字");
  for (const c of table.dashboard ?? []) {
    if ((c.value === index && updated.kind !== "number") || (c.group === index && updated.kind === "image"))
      throw new Error("请先调整图表「" + c.title + "」关联的列");
  }
  for (const r of table.automations ?? []) {
    if ((r.column === index && r.trigger === "due" && updated.kind !== "date") ||
        (r.filter === index && (updated.kind !== table.fields[index].kind ||
          (updated.kind === "select" && !updated.options.includes(r.equals)))))
      throw new Error("请先调整流程「" + r.name + "」关联的列");
  }
  for (const v of table.views) {
    if (
      (updated.kind !== "date" && (v.start === index || v.end === index)) ||
      (updated.kind === "image" && [v.group, v.filter, v.sort, ...(v.subgroups ?? []), ...(v.thenBy ?? []).map(s => s.column), ...(v.conditions ?? []).map(c => c.column)].includes(index))
    )
      throw new Error("请先调整「" + v.name + "」关联的列");
  }
  const old = fields[index];
  if (
    old &&
    old.name === updated.name &&
    old.kind === updated.kind &&
    old.options.length === updated.options.length &&
    old.options.every((x, i) => x === updated.options[i])
  )
    return [];
  fields[index] = updated;
  const commands: SemanticCommandInput[] = [];
  const changes = new Map<number, unknown>();
  for (const row of rows) {
    let value: unknown;
    try {
      value = convert(updated, row.values[index]);
    } catch {
      throw new Error("第 " + (row.row + 1) + " 行无法转换为" + kinds[updated.kind] + "，请先修改记录");
    }
    if (value !== row.values[index]) changes.set(row.row, value);
  }
  if (changes.size) {
    // A single sparse column paste keeps the conversion and the column definition atomic.
    const cells = rows.flatMap((r) => {
      const value = changes.has(r.row) ? changes.get(r.row) : r.values[index];
      return value == null ? [] : [{ rowOffset: r.row - 1, columnOffset: 0, value, attrs: {} }];
    });
    commands.push(
      pasteRangeCommand(sheet.id, 1, index, { rowCount: rows.at(-1)!.row, columnCount: 1, cells }, "values"),
    );
  }
  commands.push(
    setCellCommand(sheet.id, 0, index, updated.name),
    setSheetMetadataCommand(sheet.id, { ...sheet.metadata, smartTable: { ...table, fields } }),
  );
  return commands;
}
export function recordCommands(sheet: SheetModel, record: RecordRow, values: unknown[], remove = false) {
  const fields = sheet.metadata.smartTable!.fields;
  const next = fields.map((f, i) =>
    remove ? undefined : values[i] === record.values[i] ? record.values[i] : convert(f, values[i]),
  );
  if (!remove && next.every((v) => v == null)) throw new Error("至少填写一列");
  // New rows and deletions witness every field during offline replay. Two
  // users adding different columns at the same row cannot merge by accident.
  if (!record.values.length || remove) {
    return [
      pasteRangeCommand(
        sheet.id,
        record.row,
        0,
        {
          rowCount: 1,
          columnCount: fields.length,
          cells: next.flatMap((value, columnOffset) =>
            value == null ? [] : [{ rowOffset: 0, columnOffset, value, attrs: {} }],
          ),
        },
        "values",
      ),
    ];
  }
  // A blank value removes only the content. The engine keeps the existing
  // cell style on setCell, while clearCell would also discard it.
  return fields.flatMap((_, i) => next[i] === record.values[i] ? [] :
    [setCellCommand(sheet.id, record.row, i, next[i] ?? null, record.attrs?.[i])]);
}

// The row order in the view may bear no relation to the source coordinates.
// Resolve every target before submitting one batch. Never fill a hidden row.
export function smartPaste(
  sheet: SheetModel, targets: RecordRow[], append: number | undefined, start: number, text: string,
) {
  if (!text) throw new Error("请先粘贴数据");
  if (text.length > 1_000_000) throw new Error("请分批粘贴，每次不超过 100 万字符");
  const matrix = parseDelimitedMatrix(text.replace(/\r\n?/g, "\n"), "\t", true);
  if (matrix.length > 1 && matrix.at(-1)?.length === 1 && matrix.at(-1)?.[0] === "") matrix.pop();
  const width = matrix[0].length;
  const fields = sheet.metadata.smartTable!.fields;
  if (start + width > fields.length) throw new Error("数据超出已有列，请先添加列");
  if (matrix.length * width > 10000) throw new Error("请分批粘贴，每次最多 10,000 格");
  if (matrix.length > targets.length && append == null)
    throw new Error("超出当前显示的记录，请先显示更多记录或清除搜索、分组、筛选与排序");
  const commands = matrix.flatMap((cells, i) => {
    const record = targets[i] ?? { row: append! + i - targets.length, values: [] };
    if (record.row >= 1048576) throw new Error("超出工作表行数上限");
    if (cells.length !== width) throw new Error(`第 ${i + 1} 行的列数不一致`);
    const values = record.values.slice();
    try {
      cells.forEach((raw, col) => {
        const field = fields[start + col];
        if (field.kind === "image" && raw) throw new Error("请单独上传图片");
        values[start + col] = convert(field, raw);
      });
      return recordCommands(sheet, record, values);
    } catch (error) {
      throw new Error(`第 ${i + 1} 行 · ${error instanceof Error ? error.message : "数据无效"}`);
    }
  });
  const rowNumbers = matrix.map((_, i) => targets[i]?.row ?? append! + i - targets.length);
  return { commands, matrix, rowNumbers, width, created: Math.max(0, matrix.length - targets.length) };
}
