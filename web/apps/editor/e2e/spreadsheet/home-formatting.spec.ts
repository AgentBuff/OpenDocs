import { expect } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import type { SheetModel } from "@open-office/schema/artifact";
import { checkedControl } from "../support/toolbarChecks.js";

function check(label: string, menu?: string) {
  checkedControl("表格", menu ? "开始 · " + menu : "开始", label);
}

for (const offset of [0, 30, 60, 90]) {
  test("表格字体逐项应用与恢复默认，第 " + (1 + offset / 30) + " 组", async ({ sheet, page }) => {
    test.setTimeout(180_000);
    const { cell, write, ribbon, commit, click } = sheet;
    await write("字形 Aa");
    await click("加粗");
    const combo = ribbon.getByRole("combobox", { name: "字体", exact: true });
    const list = page.getByRole("listbox", { name: "字体", exact: true });
    await combo.click();
    const options = await list.getByRole("option").evaluateAll(items => items.slice(1).map(node => ({
      label: node.getAttribute("aria-label")!, family: (node as HTMLElement).style.fontFamily,
    })));
    expect(options).toHaveLength(114);
    expect(new Set(options.map(o => o.family)).size).toBe(114);
    await page.keyboard.press("Escape");
    const group = options.slice(offset, offset + 30);
    for (const { label, family } of group) {
      const saved = await commit(async () => {
        await combo.click();
        await page.getByRole("textbox", { name: "搜索字体" }).fill(label);
        await list.getByRole("option", { name: label, exact: true }).click();
        await expect(list, label).toBeHidden({ timeout: 30000 });
      });
      expect(saved.cells[0].style?.font, label).toMatchObject({ family, bold: true });
      await expect(cell()).toHaveCSS("font-family", family);
      check(label, "字体");
    }
    await page.reload();
    await expect(cell()).toHaveCSS("font-family", group.at(-1)!.family);
    await cell().click();
    const reset = await commit(async () => {
      await combo.click();
      await list.getByRole("option", { name: "默认字体" }).click();
    });
    expect(reset.cells[0].style?.font).toMatchObject({ family: null, bold: true });
    await expect(cell()).toHaveText("字形 Aa");
    check("字体");
    check("默认字体", "字体");
    check("搜索字体", "字体");
  });
}

for (const [menu, reset, css] of [["字体颜色", "自动字体颜色", "color"], ["填充颜色", "无填充", "background-color"]] as const) {
  test(menu + "预设、自定义、最近使用及独立清除", async ({ page, sheet }) => {
    const { choose, write, cell, button, commit, read, click } = sheet;
    const value = (saved: SheetModel) => {
      const style = saved.cells[0].style;
      expect(style?.font?.italic).toBe(true);
      return menu === "字体颜色" ? style?.font?.color : style?.fill?.background;
    };
    await write("颜色");
    await click("斜体");
    await choose(menu === "字体颜色" ? "填充颜色" : "字体颜色", "#ff7d00");
    for (const hex of ["#1d2129","#f53f3f","#ff7d00","#fadc19","#00b42a","#0fc6c2","#165dff","#722ed1","#86909c","#ffffff"]) {
      expect(value(await choose(menu, hex))).toBe(hex);
      await expect(cell()).toHaveCSS(css, "rgb(" + hex.slice(1).match(/../g)!.map(x => parseInt(x, 16)).join(", ") + ")");
      check(hex, menu);
    }
    const input = page.getByRole("textbox", { name: "自定义颜色" });
    const apply = page.getByRole("button", { name: "应用颜色" });
    const before = await read();
    await button(menu).click();
    await input.fill("#BAD");
    await expect(apply).toBeDisabled();
    await input.press("Escape");
    await expect(input).toBeHidden();
    expect(await read()).toEqual(before);
    const custom = await commit(async () => {
      await button(menu).click();
      await input.fill("#45AbCD");
      await apply.click();
    });
    expect(value(custom)).toBe("#45abcd");
    check("自定义颜色", menu);
    check("应用颜色", menu);
    const picked = await commit(async () => {
      await button(menu).click();
      await page.locator('input[type=color][aria-label="选择颜色"]').fill("#234567");
      await expect(input).toHaveValue("#234567");
      await input.press("Enter");
    });
    expect(value(picked)).toBe("#234567");
    check("选择颜色", menu);
    expect(value(await choose(menu, "最近使用 #45abcd"))).toBe("#45abcd");
    const cleared = await choose(menu, reset);
    expect(value(cleared)).toBeNull();
    const style = cleared.cells[0].style;
    expect(menu === "字体颜色" ? style?.fill?.background : style?.font?.color).toBe("#ff7d00");
    expect(value(await click("撤销"))).toBe("#45abcd");
    check(menu);
    check(reset, menu);
  });
}

test("字号、复合字体样式、对齐与换行互不覆盖", async ({ sheet, page }) => {
  const { write, click, button, choose, cell } = sheet;
  await write("保留文本与其余样式");
  for (const size of [10,11,12,14,16,18,20,24,28,36]) {
    const saved = await choose("字号", String(size));
    expect(saved.cells[0].style?.font?.size).toBe(size);
    await expect(button("字号")).toHaveText(String(size));
    await expect.poll(() => cell().evaluate(el => parseFloat(getComputedStyle(el).fontSize))).toBeCloseTo(size * 4 / 3, 2);
    check(String(size), "字号");
  }
  check("字号");
  for (const [label, field, css, expected] of [
    ["加粗","bold","font-weight","700"], ["斜体","italic","font-style","italic"],
    ["下划线","underline","text-decoration-line","underline"], ["删除线","strikethrough","text-decoration-line","underline line-through"],
  ] as const) {
    const saved = await click(label);
    expect(saved.cells[0].style?.font?.[field]).toBe(true);
    await expect(cell()).toHaveCSS(css, expected);
    await expect(button(label)).toHaveAttribute("aria-pressed", "true");
    check(label);
  }
  for (const [label, axis, value, css] of [
    ["右对齐","horizontal","right","right"], ["居中","horizontal","center","center"], ["左对齐","horizontal","left","left"],
    ["顶端对齐","vertical","top","flex-start"], ["底端对齐","vertical","bottom","flex-end"], ["垂直居中","vertical","middle","center"],
  ] as const) {
    const saved = await click(label);
    expect(saved.cells[0].style?.alignment?.[axis]).toBe(value);
    await expect(cell()).toHaveCSS(axis === "horizontal" ? "text-align" : "justify-content", css);
    check(label);
  }
  const wrapped = await click("自动换行");
  expect(wrapped.cells[0].style).toMatchObject({
    alignment: { horizontal: "left", vertical: "middle", wrap: true },
    font: { size: 36, bold: true, italic: true, underline: true, strikethrough: true },
  });
  await page.reload();
  await expect(cell().locator(".ss-grid__value")).toHaveCSS("white-space", "pre-wrap");
  await cell().click();
  expect((await click("自动换行")).cells[0].style?.alignment?.wrap).toBe(false);
  check("自动换行");
});

test("格式刷支持反向拖选、撤销、单击及 Esc 取消，清除格式保留数值", async ({ sheet, page }) => {
  const { write, click, button, cell, select, commit, read } = sheet;
  await write("42", 1, 1);
  await write("源");
  await click("加粗");
  const source = await click("货币");
  const brush = button("格式刷");
  await brush.click();
  await expect(brush).toHaveAttribute("aria-pressed", "true");
  await page.keyboard.press("Escape");
  await expect(brush).toHaveAttribute("aria-pressed", "false");
  await cell(1, 1).click();
  expect((await read()).sheet).toEqual(source);
  await cell().click();
  await brush.click();
  const painted = await commit(() => select(3, 3, 1, 1));
  await expect(brush).toHaveAttribute("aria-pressed", "false");
  const target = painted.cells.filter(c => c.row !== 0);
  expect(target).toHaveLength(9);
  for (const c of target) {
    expect([1,2,3]).toContain(c.row);
    expect([1,2,3]).toContain(c.column);
    expect(c.style).toEqual(source.cells[0].style);
  }
  await expect(cell(1, 1)).toHaveText("¥42.00");
  expect(await click("撤销")).toEqual(source);
  await cell().click();
  await brush.click();
  const single = await commit(() => cell(1, 1).click());
  expect(single.cells).toHaveLength(2);
  expect(single.cells[1].style).toEqual(source.cells[0].style);
  check("格式刷");
  expect((await click("清除格式")).cells[1]).toMatchObject({ value: 42, style: null });
  await expect(cell(1, 1)).toHaveText("42");
  expect(await click("撤销")).toEqual(single);
  check("清除格式");
});

test("边框十项逐格校验，包括单边、外框、内部线及撤销", async ({ page, sheet }) => {
  const { write, click, button, select, commit } = sheet;
  await write("边框");
  const before = await click("斜体");
  for (const [label, mode, line] of [
    ["所有框线","all","thin"], ["外侧框线","outer","thin"], ["粗外侧框线","outer","medium"],
    ["上框线","top","thin"], ["下框线","bottom","thin"], ["左框线","left","thin"], ["右框线","right","thin"],
    ["虚线框线","all","dashed"], ["双线框线","outer","double"], ["无框线","none",null],
  ] as const) {
    await select(2,2,0,0);
    const apply = (name: string) => commit(async () => {
      await button("边框").click();
      await page.getByRole("menuitem", { name, exact: true }).click();
    });
    if (mode === "none") await apply("所有框线");
    const saved = await apply(label);
    for (let row = 0; row < 3; row++) for (let col = 0; col < 3; col++) {
      const borders = saved.cells.find(c => c.row === row && c.column === col)?.style?.borders;
      const edge = { top: row === 0, bottom: row === 2, left: col === 0, right: col === 2 };
      for (const side of ["top","bottom","left","right"] as const) {
        const active = mode === "all" || (edge[side] && (mode === "outer" || mode === side));
        expect(borders?.[side]?.style ?? null, [label,row,col,side].join(" ")).toBe(active ? line : null);
      }
    }
    expect(saved.cells[0].style?.font?.italic).toBe(true);
    if (mode === "none") await click("撤销");
    expect(await click("撤销")).toEqual(before);
    check(label, "边框");
  }
  check("边框");
});

test("数字七种预设和三个快捷格式只改变显示", async ({ sheet }) => {
  const { write, choose, click, cell } = sheet;
  await write("1234.5");
  for (const [label, format, text] of [
    ["两位小数（1234.50）","0.00","1234.50"], ["千分位（1,235）","#,##0","1,235"],
    ["千分位两位小数（1,234.50）","#,##0.00","1,234.50"], ["百分比（123450%）","0%","123450%"],
    ["百分比两位小数（123450.00%）","0.00%","123450.00%"], ["人民币（¥1,234.50）","¥#,##0.00","¥1,234.50"],
    ["常规（1234.5）","General","1234.5"], ["货币","¥#,##0.00","¥1,234.50"],
    ["百分比","0.00%","123450.00%"], ["千分位","#,##0","1,235"],
  ]) {
    const menu = label.includes("（");
    const saved = menu ? await choose("数字格式", label) : await click(label);
    expect(saved.cells[0]).toMatchObject({ value: 1234.5, style: { numberFormat: format } });
    await expect(cell()).toHaveText(text);
    check(label, menu ? "数字格式" : undefined);
  }
  check("数字格式");
});

test("筛选保存选区并取消，打印调用浏览器且不写入", async ({ sheet, page }) => {
  const { write, select, click, button, read } = sheet;
  await write("标题");
  await select(0,0,2,2);
  expect((await click("筛选")).metadata.autoFilter?.range).toEqual({ startRow:0, startColumn:0, endRow:2, endColumn:2 });
  expect((await click("筛选")).metadata.autoFilter).toBeNull();
  check("筛选");
  const before = await read();
  await page.evaluate(() => { window.print = () => { document.body.dataset.printCalled = "yes"; }; });
  await button("打印").click();
  await page.getByRole("dialog",{name:"打印预览"}).getByRole("button",{name:"打印 / 另存 PDF"}).click();
  await expect(page.locator("body")).toHaveAttribute("data-print-called", "yes");
  expect(await read()).toEqual(before);
  check("打印");
});

test("剪切清空源格，粘贴恢复内容，分步撤销", async ({ page, sheet }) => {
  // Isolate the success path from OS clipboard permissions and parallel browser contexts.
  await page.evaluate(() => {
    let text = "";
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      writeText: async (value: string) => { text = value; },
      readText: async () => text,
    } });
  });
  const { write, click, cell } = sheet;
  await write("迁移");
  await click("剪切");
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("迁移");
  await expect(cell()).toHaveText("");
  await cell(1,1).click();
  await click("粘贴");
  await expect(cell(1,1)).toHaveText("迁移");
  await click("撤销");
  await expect(cell(1,1)).toHaveText("");
  await click("撤销");
  await expect(cell()).toHaveText("迁移");
  check("剪切");
});

test("合并选项分别合并矩形和连续同值，保留不同值", async ({ sheet, page }) => {
  const { button, commit, click, select, write, cell } = sheet;
  const merge = (name: string) => commit(async () => {
    await button("合并选项").click();
    await page.getByRole("menuitem", { name, exact: true }).click();
  });
  await write("甲");
  await select(0,0,1,1);
  const merged = await merge("合并单元格");
  expect(merged.metadata.mergedRanges).toEqual([{ startRow:0,startColumn:0,endRow:1,endColumn:1 }]);
  await expect(cell(1,1)).toHaveCount(0);
  await click("撤销");
  check("合并单元格", "合并选项");
  await write("甲",1);
  await write("乙",2);
  await select(0,0,2,0);
  const same = await merge("合并相同单元格");
  expect(same.metadata.mergedRanges).toEqual([{ startRow:0,startColumn:0,endRow:1,endColumn:0 }]);
  await expect(cell(2)).toHaveText("乙");
  await click("撤销");
  await expect(cell(1)).toHaveText("甲");
  check("合并相同单元格", "合并选项");
});

test("快捷工具分列并删除重复行，撤销还原两列", async ({ page, sheet }) => {
  const { button, write, select, commit, click, cell } = sheet;
  await write("字段,数值");
  await write("甲,一",1);
  await write("甲,一",2);
  await write("乙,二",3);
  const apply = (name: string, action: string) => commit(async () => {
    await button("快捷工具").click();
    await page.getByRole("menuitem", { name, exact: true }).click();
    await page.getByRole("dialog", { name, exact: true }).getByRole("button", { name: action }).click();
  });
  await select(0,0,3,0);
  const split = await apply("分列","执行分列");
  await expect(cell(0,1)).toHaveText("数值");
  await expect(cell(3,1)).toHaveText("二");
  await expect(cell(1)).toHaveText("甲");
  check("分列","快捷工具");
  await select(0,0,3,1);
  await apply("删除重复项","删除重复行");
  await expect(cell(2)).toHaveText("乙");
  await expect(cell(2,1)).toHaveText("二");
  await expect(cell(3,1)).toHaveText("");
  expect(await click("撤销")).toEqual(split);
  check("删除重复项","快捷工具");
});

for (const pattern of ["隔行填充色","隔行边框线","隔列填充色"]) {
  test("表格样式逐色应用与清除 · " + pattern, async ({ page, sheet }) => {
    const { button, write, select, commit, cell } = sheet;
    await write("标题");
    for (const [name, header, stripe] of [
      ["灰","#30343b","#f0f1f3"], ["蓝","#165dff","#e8f3ff"], ["绿","#00875a","#e8f7ef"],
      ["红","#d9363e","#fff0f0"], ["黄","#997300","#fffbe6"], ["紫","#722ed1","#f5edff"], ["橙","#a64b00","#fff3e8"],
    ]) {
      await select(0,0,2,2);
      const label = name + "色表格样式" + (pattern === "隔行填充色" ? "" : " · " + pattern);
      const result = await commit(async () => {
        await button("表格样式").click();
        await page.getByRole("checkbox", { name: "表格外框线" }).check();
        await page.getByRole("checkbox", { name: "筛选按钮" }).check();
        await page.getByRole("menuitem", { name: label, exact: true }).click();
      });
      const style = (r: number,c: number) => result.cells.find(x => x.row === r && x.column === c)?.style;
      expect(style(0,0)?.fill?.background).toBe(header);
      expect(style(2,2)?.borders?.right?.color).toBe(header);
      expect(style(1,1)?.borders?.right).toBeFalsy();
      expect(result.metadata.autoFilter?.range).toEqual({ startRow:0,startColumn:0,endRow:2,endColumn:2 });
      expect(style(1,0)?.fill?.background).toBe(pattern === "隔行填充色" ? stripe : "#ffffff");
      expect(style(2,1)?.fill?.background).toBe(pattern === "隔列填充色" ? stripe : "#ffffff");
      expect(style(1,1)?.borders?.bottom?.color ?? null).toBe(pattern === "隔行边框线" ? header : null);
      await page.getByRole("tab", { name: "开始", exact: true }).click();
      check(label,"表格样式");
      check("表格外框线","表格样式");
      check("筛选按钮","表格样式");
    }
    const cleared = await commit(async () => {
      await button("表格样式").click();
      await page.getByText("清除选区格式", { exact: true }).click();
    });
    expect(cleared.cells.every(c => !c.style)).toBe(true);
    await expect(cell()).toHaveText("标题");
    check("清除选区格式","表格样式");
  });
}

for (const [label, row, color, predicate] of [
  ["高亮重复值", 1, "rgb(255, 247, 232)", { type: "formula", value: "=COUNTIF($A$1:$A$4,A1)>1" }],
  ["高亮空值", 3, "rgb(232, 243, 255)", { type: "formula", value: "=ISBLANK(A1)" }],
  ["自定义公式 ›", 1, "rgb(255, 241, 240)", { type: "formula", value: "=A1>4" }],
  ["色阶 ›", 0, "rgb(255, 204, 199)", { type: "colorScale", value: { min: "#ffccc7", max: "#b7eb8f" } }],
  ["新建条件格式", 2, "rgb(255, 241, 240)", { type: "cellIs", value: { operator: "greaterThan", value: 4 } }],
] as const) {
  test("条件格式命中目标、排除未命中格并清除 · " + label, async ({ page, sheet }) => {
    const { write, cell, select, commit, button, click } = sheet;
    await write("3");
    await write("8",1);
    await write("8",2);
    await select(0,0,3,0);
    const panel = page.locator(".ssr__cformat");
    const trigger = async (name: string) => {
      await button("条件格式").click();
      await panel.getByRole("button", { name, exact: true }).click();
    };
    const updated = await commit(async () => {
      await trigger(label);
      if (label === "自定义公式 ›" || label === "新建条件格式") {
        if (label === "新建条件格式") await panel.getByRole("spinbutton").fill("4");
        else await panel.getByLabel("条件公式").fill("=A1>4");
        await panel.getByRole("button", { name: "应用", exact: true }).click();
      } else if (label === "色阶 ›") {
        await panel.getByRole("button", { name: "红 — 绿色阶" }).click();
      }
    });
    expect(updated.metadata.conditionalFormats).toMatchObject([{ predicate, range: { startRow:0,startColumn:0,endRow:3,endColumn:0 } }]);
    await expect(cell(row)).toHaveCSS("background-color", color);
    if (label === "色阶 ›") await expect(cell(2)).toHaveCSS("background-color", "rgb(183, 235, 143)");
    else await expect(cell()).not.toHaveCSS("background-color", color);
    if (await panel.isVisible()) await page.keyboard.press("Escape");
    check(label,"条件格式");
    const cleared = await commit(() => trigger("清除本工作表规则"));
    expect(cleared.metadata.conditionalFormats).toEqual([]);
    await expect(cell(row)).not.toHaveCSS("background-color", color);
    if (await panel.isVisible()) await page.keyboard.press("Escape");
    expect(await click("撤销")).toEqual(updated);
    await expect(cell(row)).toHaveCSS("background-color", color);
    check("清除本工作表规则","条件格式");
  });
}
