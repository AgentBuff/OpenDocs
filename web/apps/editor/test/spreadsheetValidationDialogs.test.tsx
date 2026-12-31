// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { DataValidationRule, GridRange, SheetModel } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import { ValidationDialog } from "../src/spreadsheet/SpreadsheetValidationDialog.js";
import { ValidationPicker, pickerFor } from "../src/spreadsheet/SpreadsheetValidationPicker.js";
import { ValidationRulesDialog } from "../src/spreadsheet/ValidationRulesDialog.js";
import { SubtotalDialog } from "../src/spreadsheet/SubtotalDialog.js";
import { ImportDataDialog } from "../src/spreadsheet/ImportDataDialog.js";
import { validationKind, type ValidationFields } from "../src/spreadsheet/spreadsheetValidation.js";

declare global {
  // eslint-disable-next-line no-var
  var IS_REACT_ACT_ENVIRONMENT: boolean | undefined;
}

function makeSheet(
  id: string,
  name: string,
  cells: Array<[number, number, unknown, string?]>,
  extraMeta: Partial<SheetModel["metadata"]> = {},
): SheetModel {
  return {
    id,
    name,
    cells: cells.map(([row, column, value, formula]) => ({
      row,
      column,
      ...(value !== undefined ? { value } : {}),
      ...(formula ? { formula } : {}),
      attrs: {},
    })),
    metadata: {
      visibility: "visible",
      rowCount: 100,
      columnCount: 26,
      freeze: { rows: 0, columns: 0 },
      autoFilter: null,
      sort: null,
      conditionalFormats: [],
      dataValidations: [],
      mergedRanges: [],
      media: [],
      ...extraMeta,
    },
  };
}

function setInputValue(el: HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement, value: string) {
  const proto = el instanceof HTMLTextAreaElement
    ? HTMLTextAreaElement.prototype
    : el instanceof HTMLSelectElement
      ? HTMLSelectElement.prototype
      : HTMLInputElement.prototype;
  const setter = Object.getOwnPropertyDescriptor(proto, "value")?.set;
  setter?.call(el, value);
  el.dispatchEvent(new Event("input", { bubbles: true }));
  el.dispatchEvent(new Event("change", { bubbles: true }));
}

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
  globalThis.IS_REACT_ACT_ENVIRONMENT = true;
  if (!HTMLDialogElement.prototype.showModal) {
    HTMLDialogElement.prototype.showModal = function showModal() {
      this.setAttribute("open", "");
    };
  }
  if (!HTMLDialogElement.prototype.close) {
    HTMLDialogElement.prototype.close = function close() {
      this.removeAttribute("open");
    };
  }
  if (!Element.prototype.scrollIntoView) {
    Element.prototype.scrollIntoView = () => undefined;
  }
  container = document.createElement("div");
  document.body.appendChild(container);
  root = createRoot(container);
});

afterEach(() => {
  act(() => root.unmount());
  container.remove();
});

describe("ValidationDialog 组件交互", () => {
  const dictSheet = makeSheet("s2", "字典", [
    [0, 0, "未开始"],
    [1, 0, "进行中"],
    [2, 0, "已完成"],
  ]);
  const mainSheet = makeSheet("s1", "主表", []);
  const area: GridRange = { startRow: 1, endRow: 10, startColumn: 1, endColumn: 1 };

  it("支持 initialKind=list、交互式添加选项、8色标签拾色器与编辑应用范围", async () => {
    const save = vi.fn(async (_fields: ValidationFields, _areas?: GridRange[]) => true);
    const close = vi.fn();

    await act(async () => {
      root.render(
        <ValidationDialog
          system="excel1900"
          areas={[area]}
          busy={false}
          initialKind="list"
          sheets={[mainSheet, dictSheet]}
          activeSheetId="s1"
          save={save}
          close={close}
        />,
      );
    });

    expect(container.querySelector("header strong")?.textContent).toBe("下拉选项");

    // Edit range to B2:B20
    const rangeInput = container.querySelector('input[placeholder="例如 B2:B20"]') as HTMLInputElement;
    await act(async () => setInputValue(rangeInput, "B2:B20"));

    // Add options via quick-add input
    const draftInput = container.querySelector('input[aria-label="新增下拉选项"]') as HTMLInputElement;
    await act(async () => setInputValue(draftInput, "进行中, 已完成"));
    const addBtn = [...container.querySelectorAll("button")].find((b) => b.textContent?.includes("添加选项"))!;
    await act(async () => addBtn.click());

    // Open color tag palette for 进行中 and pick 蓝色
    const colorTrigger = container.querySelector('button[aria-label="设置 进行中 的标签颜色"]') as HTMLButtonElement;
    await act(async () => colorTrigger.click());
    const blueChip = container.querySelector('button[aria-label="进行中 设为蓝色"]') as HTMLButtonElement;
    await act(async () => blueChip.click());

    // Submit form
    const form = container.querySelector("form")!;
    await act(async () => {
      form.dispatchEvent(new Event("submit", { bubbles: true, cancelable: true }));
    });

    expect(save).toHaveBeenCalledTimes(1);
    const [savedFields, savedAreas] = save.mock.calls[0]!;
    expect(validationKind(savedFields)).toEqual({ type: "list", value: ["进行中", "已完成"] });
    expect(savedFields.optionColors).toEqual({ 进行中: "#165dff" });
    expect(savedAreas).toEqual([{ startRow: 1, endRow: 19, startColumn: 1, endColumn: 1 }]);
    expect(close).toHaveBeenCalledTimes(1);
  });

  it("支持切换到引用单元格区域并实时预览跨表选项，以及编辑时删除规则", async () => {
    const existing: DataValidationRule = {
      id: "dv-1",
      range: area,
      kind: { type: "list", value: ["甲"] },
      allowBlank: true,
      errorMessage: null,
    };
    const save = vi.fn(async () => true);
    const onDelete = vi.fn(async () => true);
    const close = vi.fn();

    await act(async () => {
      root.render(
        <ValidationDialog
          system="excel1900"
          rule={existing}
          areas={[area]}
          busy={false}
          sheets={[mainSheet, dictSheet]}
          activeSheetId="s1"
          save={save}
          onDelete={onDelete}
          close={close}
        />,
      );
    });

    const rangeToggle = [...container.querySelectorAll("button")].find((b) => b.textContent === "引用单元格区域")!;
    await act(async () => rangeToggle.click());

    const srcInput = container.querySelector('input[placeholder*="Sheet2!A2:A10"]') as HTMLInputElement;
    await act(async () => setInputValue(srcInput, "=字典!A1:A3"));
    expect(container.textContent).toContain("已从「字典」解析 3 个去重选项");

    const delBtn = [...container.querySelectorAll("button")].find((b) => b.textContent === "删除规则")!;
    await act(async () => delBtn.click());
    expect(onDelete).toHaveBeenCalledWith("dv-1");
    expect(close).toHaveBeenCalledTimes(1);
  });
});

describe("ValidationRulesDialog 与 ValidationPicker", () => {
  it("ValidationRulesDialog 列出规则并触发定位、编辑、删除、新建和清空回调", async () => {
    const rules: DataValidationRule[] = [
      {
        id: "dv-1",
        range: { startRow: 1, endRow: 5, startColumn: 0, endColumn: 0 },
        kind: { type: "listRange", value: "=字典!A1:A5" },
        allowBlank: true,
        warningOnly: true,
        errorMessage: null,
      },
      {
        id: "dv-2",
        range: { startRow: 1, endRow: 5, startColumn: 1, endColumn: 1 },
        kind: { type: "unique" },
        allowBlank: true,
        warningOnly: false,
        errorMessage: "该区域不允许录入重复项",
      },
    ];
    const onSelectRange = vi.fn();
    const onEditRule = vi.fn();
    const onDeleteRule = vi.fn();
    const onCreateRule = vi.fn();
    const onClearAllRules = vi.fn();
    const onClose = vi.fn();

    await act(async () => {
      root.render(
        <ValidationRulesDialog
          rules={rules}
          system="excel1900"
          busy={false}
          onSelectRange={onSelectRange}
          onEditRule={onEditRule}
          onDeleteRule={onDeleteRule}
          onCreateRule={onCreateRule}
          onClearAllRules={onClearAllRules}
          onClose={onClose}
        />,
      );
    });

    expect(container.textContent).toContain("2 条");
    expect(container.textContent).toContain("下拉选项（引用区域）");
    expect(container.textContent).toContain("拒绝重复项");
    expect(container.textContent).toContain("仅警告");
    expect(container.textContent).toContain("拒绝输入");

    const rangeBadge = container.querySelector(".ss-validation__range-badge") as HTMLButtonElement;
    await act(async () => rangeBadge.click());
    expect(onSelectRange).toHaveBeenCalledWith(rules[0]!.range);

    (container.querySelector('button[aria-label="编辑规则 A2:A6"]') as HTMLButtonElement).click();
    expect(onEditRule).toHaveBeenCalledWith("dv-1");

    (container.querySelector('button[aria-label="删除规则 B2:B6"]') as HTMLButtonElement).click();
    expect(onDeleteRule).toHaveBeenCalledWith("dv-2");

    const createBtn = [...container.querySelectorAll("button")].find((b) => b.textContent?.includes("新建规则"))!;
    createBtn.click();
    expect(onCreateRule).toHaveBeenCalledTimes(1);

    const clearBtn = [...container.querySelectorAll("button")].find((b) => b.textContent === "清除全部规则")!;
    clearBtn.click();
    expect(onClearAllRules).toHaveBeenCalledTimes(1);
  });

  it("ValidationPicker 渲染彩色标签徽章并支持本地 sheets 回退解析 listRange", async () => {
    const dictSheet = makeSheet("s2", "字典", [
      [0, 0, "高"],
      [1, 0, "低"],
    ]);
    const rule: DataValidationRule = {
      id: "dv-range-color",
      range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 0 },
      kind: { type: "listRange", value: "=字典!A1:A2" },
      allowBlank: true,
      errorMessage: null,
      optionColors: { 高: "red" },
    };
    const picker = pickerFor([rule], false)!;
    const pick = vi.fn();
    const close = vi.fn();

    await act(async () => {
      root.render(
        <ValidationPicker
          target={{
            row: 0,
            column: 0,
            rect: new DOMRect(10, 10, 100, 28),
            value: "高",
            picker,
            sheets: [dictSheet],
            activeSheetId: "s2",
          }}
          pick={pick}
          close={close}
        />,
      );
    });

    const dialog = document.body.querySelector("dialog.ss-validation--picker")!;
    const pills = dialog.querySelectorAll(".ss-validation__pill");
    expect(pills).toHaveLength(1);
    expect(pills[0]?.textContent).toBe("高");
    const optLow = [...dialog.querySelectorAll('[role="option"]')].find((el) => el.textContent === "低") as HTMLButtonElement;
    await act(async () => optLow.click());
    expect(pick).toHaveBeenCalledWith("低");
  });
});

describe("SubtotalDialog 与 ImportDataDialog 组件交互", () => {
  it("SubtotalDialog 自动扩展单格选区并提交分类汇总事务", async () => {
    const sheet = makeSheet("s1", "销售", [
      [0, 0, "区域"], [0, 1, "金额"],
      [1, 0, "华东"], [1, 1, 100],
      [2, 0, "华东"], [2, 1, 200],
      [3, 0, "华北"], [3, 1, 150],
    ]);
    const onApply = vi.fn(async (_commands: SemanticCommandInput[], _summary: string) => true);
    const onClose = vi.fn();

    await act(async () => {
      root.render(
        <SubtotalDialog
          sheet={sheet}
          range={{ startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 }}
          busy={false}
          onApply={onApply}
          onClose={onClose}
        />,
      );
    });

    expect(container.textContent).toContain("A1:B4");
    const form = container.querySelector("form")!;
    await act(async () => {
      form.dispatchEvent(new Event("submit", { bubbles: true, cancelable: true }));
    });

    expect(onApply).toHaveBeenCalledTimes(1);
    const [commands] = onApply.mock.calls[0]!;
    expect(commands.some((c) => c.typeId === "spreadsheet.groupAxis")).toBe(true);
    expect(onClose).toHaveBeenCalledTimes(1);
  });

  it("ImportDataDialog 粘贴 CSV 预览并导入到新工作表", async () => {
    const sheet = makeSheet("s1", "Sheet1", []);
    const onImport = vi.fn(async (_result: {
      commands: SemanticCommandInput[];
      targetSheetId: string;
      switchToSheetId?: string;
      rowCount: number;
      columnCount: number;
    }) => true);
    const onClose = vi.fn();

    await act(async () => {
      root.render(
        <ImportDataDialog
          sheet={sheet}
          sheets={[sheet]}
          activeCell={{ row: 0, column: 0 }}
          busy={false}
          onImport={onImport}
          onClose={onClose}
        />,
      );
    });

    const textarea = container.querySelector('textarea[aria-label="粘贴 CSV 或 TSV 文本"]') as HTMLTextAreaElement;
    await act(async () => setInputValue(textarea, "姓名,金额\n林晓,1200\n陈默,800"));
    expect(container.textContent).toContain("共 3 行 × 2 列");

    const newSheetRadio = [...container.querySelectorAll('input[type="radio"]')][1] as HTMLInputElement;
    await act(async () => newSheetRadio.click());

    const form = container.querySelector("form")!;
    await act(async () => {
      form.dispatchEvent(new Event("submit", { bubbles: true, cancelable: true }));
    });

    expect(onImport).toHaveBeenCalledTimes(1);
    const result = onImport.mock.calls[0]![0];
    expect(result.rowCount).toBe(3);
    expect(result.columnCount).toBe(2);
    expect(result.switchToSheetId).toBe(result.targetSheetId);
    expect(result.commands[0]?.typeId).toBe("spreadsheet.createSheet");
    expect(onClose).toHaveBeenCalledTimes(1);
  });
});
