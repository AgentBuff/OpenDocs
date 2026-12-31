// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { CellModel, FilterPredicate } from "@open-office/schema/artifact";
import type { PersonalSort, PersonalSpec } from "../src/api.js";
import {
  buildConditionPredicate,
  ColumnFilterMenu,
  CONDITION_GROUPS,
  countMatchingConditionRows,
  defaultFilterTab,
  extractColumnColors,
  initialColorChoice,
  initialConditionDraft,
  type ColumnFilterTab,
} from "../src/spreadsheet/ColumnFilterMenu.js";
import type { ProjectWindow } from "../src/spreadsheet/spreadsheetFilterView.js";
import { SavedFilterViews } from "../src/spreadsheet/SavedFilterViews.js";
import { api } from "../src/api.js";

declare global {
  // eslint-disable-next-line no-var
  var IS_REACT_ACT_ENVIRONMENT: boolean | undefined;
}

const styledCell = (row: number, column: number, value: unknown, bg?: string, fg?: string): CellModel => ({
  row,
  column,
  value,
  attrs: {},
  ...(bg || fg
    ? {
        style: {
          fill: bg ? { background: bg, foreground: null } : null,
          font: fg
            ? { color: fg, family: null, size: null, bold: false, italic: false, underline: false, strikethrough: false }
            : null,
          numberFormat: null,
          alignment: null,
          borders: null,
        },
      }
    : {}),
});

const sampleCells: CellModel[] = [
  styledCell(0, 0, "部门", "#ff00ff", "#111111"),
  styledCell(0, 1, "金额"),
  styledCell(1, 0, "研发", "#136b37"),
  styledCell(1, 1, 10),
  styledCell(2, 0, "运营", undefined, "#244CEF"),
  styledCell(2, 1, 25),
  styledCell(3, 0, "市场", "#136B37"),
  styledCell(3, 1, 50),
  styledCell(4, 0, null),
  styledCell(4, 1, null),
];

const baseRange = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 };
const noopProject: ProjectWindow = vi.fn(async () => ({
  revision: 1,
  data: {
    sheetId: "sheet-1",
    viewport: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 2 },
    cells: [],
    values: {},
    conditionalHits: {},
    validationWarnings: {},
    filteredRows: [],
  },
})) as unknown as ProjectWindow;

describe("ColumnFilterMenu helpers", () => {
  it("CONDITION_GROUPS covers all 13 condition predicates and unit variants emit no value key", () => {
    const allOps = CONDITION_GROUPS.flatMap(g => g.options.map(o => o.value));
    expect(allOps).toEqual([
      "contains",
      "notContains",
      "equals",
      "notEquals",
      "startsWith",
      "endsWith",
      "greaterThan",
      "greaterThanOrEqual",
      "lessThan",
      "lessThanOrEqual",
      "between",
      "isBlank",
      "isNotBlank",
    ]);

    const blank = buildConditionPredicate("isBlank", "ignored")!;
    expect(blank).toEqual({ type: "isBlank" });
    expect("value" in blank).toBe(false);

    const notBlank = buildConditionPredicate("isNotBlank", "ignored")!;
    expect(notBlank).toEqual({ type: "isNotBlank" });
    expect("value" in notBlank).toBe(false);

    expect(buildConditionPredicate("none", "abc")).toBeNull();
    expect(buildConditionPredicate("between", "10", "20")).toEqual({ type: "between", value: { min: 10, max: 20 } });
    expect(buildConditionPredicate("between", "20", "10")).toBeUndefined();
    expect(buildConditionPredicate("equals", "10")).toEqual({ type: "equals", value: 10 });
    expect(buildConditionPredicate("equals", "'10")).toEqual({ type: "equals", value: "10" });
    expect(buildConditionPredicate("equals", "001")).toEqual({ type: "equals", value: "001" });
  });

  it("defaultFilterTab, initialConditionDraft, and initialColorChoice detect active tab cleanly", () => {
    expect(defaultFilterTab(undefined)).toBe("values");
    expect(defaultFilterTab(undefined, "condition")).toBe("condition");
    expect(defaultFilterTab({ type: "values", value: ["研发"] })).toBe("values");
    expect(defaultFilterTab({ type: "values", value: ["研发"] }, "condition")).toBe("condition");
    expect(defaultFilterTab({ type: "greaterThanOrEqual", value: 10 })).toBe("condition");
    expect(defaultFilterTab({ type: "isBlank" })).toBe("condition");
    expect(defaultFilterTab({ type: "fillColor", value: "#F30" })).toBe("color");
    expect(defaultFilterTab({ type: "fontColor", value: null })).toBe("color");

    expect(initialConditionDraft({ type: "between", value: { min: 5, max: 15 } })).toEqual({
      op: "between",
      first: "5",
      second: "15",
    });
    expect(initialConditionDraft({ type: "isNotBlank" })).toEqual({
      op: "isNotBlank",
      first: "",
      second: "",
    });
    expect(initialColorChoice({ type: "fillColor", value: "#F30" })).toEqual({
      type: "fillColor",
      value: "#ff3300",
    });
    expect(initialColorChoice({ type: "fontColor", value: null })).toEqual({
      type: "fontColor",
      value: null,
    });
  });

  it("extractColumnColors excludes header row, normalizes colors, and computes accurate counts", () => {
    const result = extractColumnColors(sampleCells, baseRange, 0);
    // Header color #ff00ff must NOT appear; #136b37 and #136B37 coalesce to 2 rows; 2 rows have 无填充
    expect(result.fill).toEqual([
      { color: "#136b37", count: 2, label: "#136b37" },
      { color: null, count: 2, label: "无填充" },
    ]);
    expect(result.font).toEqual([
      { color: "#244cef", count: 1, label: "#244cef" },
      { color: null, count: 3, label: "自动字体色" },
    ]);
  });

  it("countMatchingConditionRows matches projection semantics across predicates", () => {
    const items = [
      { key: '"研发"', raw: "研发", label: "研发", count: 2 },
      { key: "10", raw: 10, label: "10", count: 1 },
      { key: "25", raw: 25, label: "25", count: 3 },
      { key: "null", raw: null, label: "（空白）", count: 1 },
    ];
    expect(countMatchingConditionRows(items, { type: "isBlank" })).toBe(1);
    expect(countMatchingConditionRows(items, { type: "isNotBlank" })).toBe(6);
    expect(countMatchingConditionRows(items, { type: "between", value: { min: 10, max: 25 } })).toBe(4);
    expect(countMatchingConditionRows(items, { type: "contains", value: "研" })).toBe(2);
    expect(countMatchingConditionRows(items, { type: "notContains", value: "研" })).toBe(5);
    expect(countMatchingConditionRows(items, { type: "equals", value: 10 })).toBe(1);
  });
});

describe("ColumnFilterMenu DOM interactions", () => {
  let host: HTMLDivElement;
  let root: Root;

  beforeEach(() => {
    globalThis.IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement("div");
    document.body.appendChild(host);
    root = createRoot(host);
    // JSDOM HTMLDialogElement polyfill for SpreadsheetSortDialog / SavedFilterViews
    if (typeof HTMLDialogElement !== "undefined") {
      HTMLDialogElement.prototype.showModal ??= function () {
        this.setAttribute("open", "");
      };
      HTMLDialogElement.prototype.close ??= function () {
        this.removeAttribute("open");
      };
    }
  });

  afterEach(async () => {
    await act(async () => {
      root.unmount();
    });
    host.remove();
    vi.restoreAllMocks();
  });

  async function renderMenu(opts: {
    spec?: PersonalSpec;
    column?: number;
    personal?: boolean;
    canShare?: boolean;
    initialTab?: ColumnFilterTab;
    apply?: (col: number, pred: FilterPredicate | null, personal: boolean) => void;
    personalSort?: (col: number, sort: PersonalSort, pred?: FilterPredicate | null) => void;
    sort?: (col: number, dir: "ascending" | "descending") => void;
    close?: () => void;
  } = {}) {
    const apply = opts.apply ?? vi.fn();
    const close = opts.close ?? vi.fn();
    await act(async () => {
      root.render(
        <ColumnFilterMenu
          sheetId="sheet-1"
          spec={opts.spec ?? { range: baseRange, columns: [] }}
          cells={sampleCells}
          project={noopProject}
          column={opts.column ?? 0}
          x={120}
          y={80}
          personal={opts.personal ?? false}
          canShare={opts.canShare ?? true}
          initialTab={opts.initialTab}
          apply={apply}
          sort={opts.sort ?? vi.fn()}
          personalSort={opts.personalSort ?? vi.fn()}
          close={close}
        />,
      );
    });
    // Flush async filterCells promise
    await act(async () => {
      await Promise.resolve();
    });
    return { apply, close };
  }

  function changeControl(el: HTMLInputElement | HTMLSelectElement, value: string) {
    const proto = el instanceof HTMLSelectElement ? HTMLSelectElement.prototype : HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, "value")!.set!;
    setter.call(el, value);
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
  }

  it("opens on condition tab via initialTab and emits unit variants without value key", async () => {
    const apply = vi.fn();
    await renderMenu({ initialTab: "condition", apply });

    const condTab = host.querySelector('[role="tab"][aria-selected="true"]');
    expect(condTab?.textContent).toContain("按条件筛选");

    const select = host.querySelector('select[aria-label="筛选条件"]') as HTMLSelectElement;
    expect(select).toBeTruthy();
    expect(select.value).toBe("none");

    await act(async () => {
      changeControl(select, "isBlank");
    });

    // Unit variant shows no value inputs
    expect(host.querySelector('input[aria-label="条件值"]')).toBeNull();

    const confirmBtn = Array.from(host.querySelectorAll("button")).find(b => b.textContent === "确定")!;
    expect(confirmBtn.disabled).toBe(false);
    await act(async () => {
      confirmBtn.click();
    });

    expect(apply).toHaveBeenCalledTimes(1);
    const [col, predicate, personal] = apply.mock.calls[0]!;
    expect(col).toBe(0);
    expect(predicate).toEqual({ type: "isBlank" });
    expect("value" in predicate).toBe(false);
    expect(personal).toBe(false);
  });

  it("auto-selects condition tab with prefilled between bounds and validates min <= max", async () => {
    const apply = vi.fn();
    await renderMenu({
      column: 1,
      spec: {
        range: baseRange,
        columns: [{ column: 1, predicate: { type: "between", value: { min: 10, max: 30 } } }],
      },
      apply,
    });

    const condTab = host.querySelector('[role="tab"][aria-selected="true"]');
    expect(condTab?.textContent).toContain("按条件筛选");

    const minInput = host.querySelector('input[aria-label="最小值"]') as HTMLInputElement;
    const maxInput = host.querySelector('input[aria-label="最大值"]') as HTMLInputElement;
    expect(minInput.value).toBe("10");
    expect(maxInput.value).toBe("30");

    // Invalid range disables confirm and shows alert
    await act(async () => {
      changeControl(minInput, "40");
    });
    const confirmBtn = Array.from(host.querySelectorAll("button")).find(b => b.textContent === "确定")!;
    expect(confirmBtn.disabled).toBe(true);
    expect(host.querySelector('[role="alert"]')?.textContent).toContain("最小值不能大于最大值");

    // Fix range and submit
    await act(async () => {
      changeControl(maxInput, "60");
    });
    expect(confirmBtn.disabled).toBe(false);
    await act(async () => {
      confirmBtn.click();
    });
    expect(apply).toHaveBeenCalledWith(1, { type: "between", value: { min: 40, max: 60 } }, false);
  });

  it("auto-selects color tab, displays swatch pills with counts, and emits fillColor/fontColor", async () => {
    const apply = vi.fn();
    await renderMenu({
      column: 0,
      spec: {
        range: baseRange,
        columns: [{ column: 0, predicate: { type: "fillColor", value: "#136B37" } }],
      },
      personal: true,
      apply,
    });

    const colorTab = host.querySelector('[role="tab"][aria-selected="true"]');
    expect(colorTab?.textContent).toContain("按颜色筛选");

    const activeFill = host.querySelector('button[aria-label="按填充色筛选 #136b37"]') as HTMLButtonElement;
    expect(activeFill).toBeTruthy();
    expect(activeFill.getAttribute("aria-pressed")).toBe("true");
    expect(activeFill.textContent).toContain("2");
    // Header color must not be listed
    expect(host.querySelector('button[aria-label="按填充色筛选 #ff00ff"]')).toBeNull();

    // Switch to 无填充 and submit
    const noFillBtn = host.querySelector('button[aria-label="按填充色筛选 无填充"]') as HTMLButtonElement;
    expect(noFillBtn.textContent).toContain("2");
    await act(async () => {
      noFillBtn.click();
    });
    const confirmBtn = Array.from(host.querySelectorAll("button")).find(b => b.textContent === "确定")!;
    await act(async () => {
      confirmBtn.click();
    });
    expect(apply).toHaveBeenCalledWith(0, { type: "fillColor", value: null }, true);
  });

  it("supports personal multi-level sort button in personal mode", async () => {
    const personalSort = vi.fn();
    await renderMenu({ personal: true, canShare: false, personalSort });

    const multiBtn = Array.from(host.querySelectorAll("button")).find(b => b.textContent === "个人多级排序…");
    expect(multiBtn).toBeTruthy();
    await act(async () => {
      multiBtn!.click();
    });

    const sortDialog = host.querySelector('dialog[aria-label="个人多级排序"]');
    expect(sortDialog).toBeTruthy();
  });

  it("SavedFilterViews controlled mode renders modal without inline trigger button", async () => {
    vi.spyOn(api, "filterViews").mockResolvedValue({ revision: 2, views: [] });
    const onClose = vi.fn();
    await act(async () => {
      root.render(
        <SavedFilterViews
          id="doc-1"
          sheetId="sheet-1"
          revision={2}
          spec={{ range: baseRange, columns: [{ column: 0, predicate: { type: "isNotBlank" } }] }}
          apply={vi.fn()}
          open={true}
          onClose={onClose}
        />,
      );
    });
    await act(async () => {
      await Promise.resolve();
    });

    // No inline trigger button in host
    expect(host.querySelector("button.ss__back")).toBeNull();
    const dialog = document.body.querySelector('dialog[aria-label="我的筛选视图"]');
    expect(dialog).toBeTruthy();
    expect(dialog?.textContent).toContain("A 列非空");
  });
});
