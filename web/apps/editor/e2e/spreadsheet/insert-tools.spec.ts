import { expect, test, type Page } from "@playwright/test";
import { checkedControl } from "../support/toolbarChecks.js";
import { pivotFixture } from "../support/pivotFixture.js";

const mark = (area: string, ...names: string[]) => names.forEach(n => checkedControl("表格", area, n));
const cell = (page: Page, key: string) => page.locator('[data-cell="' + key + '"]');
async function tool(page: Page, tab: string, label: string) {
  await page.getByRole("tab", { name: tab, exact: true }).click();
  const toolbar = page.getByRole("toolbar", { name: tab, exact: true });
  await toolbar.getByRole("button", { name: label, exact: true }).click();
}

test("插入和数据栏批量切换复选框，右键仅切换选中单元格，刷新并撤销", async ({ page, request }) => {
  const { snapshot, remove } = await pivotFixture(request, page);
  const check = (row: number) => cell(page, row + ":5").getByRole("checkbox");
  try {
    await cell(page, "1:5").click();
    await cell(page, "2:5").click({ modifiers: ["Shift"] });
    await tool(page, "插入", "复选框");
    const values = async () => (await snapshot()).sheets[0].cells
      .filter(c => c.attrs.widget === "checkbox").sort((a,b) => a.row - b.row).map(c => c.value);
    await expect.poll(values).toEqual([false, false]);
    await tool(page, "数据", "复选框");
    await expect.poll(values).toEqual([true, true]);
    // The checkbox is controlled by the next engine projection. A DOM
    // uncheck() expects synchronous state and races that projection.
    await expect(check(1)).toBeChecked();
    await expect(check(2)).toBeChecked();
    await check(1).click();
    await expect(check(1)).not.toBeChecked();
    await expect(check(2)).toBeChecked();
    await expect.poll(values).toEqual([false, true]);
    await cell(page, "0:0").click();
    await cell(page, "1:5").click({ button: "right", position: { x: 5, y: 6 } });
    await page.getByRole("menuitem", { name: "插入/切换复选框" }).click();
    await expect.poll(values).toEqual([true, true]);
    await page.reload();
    await expect(check(1)).toBeChecked();
    await expect(check(2)).toBeChecked();
    mark("插入", "复选框");
    mark("数据", "复选框");
    mark("单元格右键菜单", "插入/切换复选框");
    await cell(page, "2:5").click({ position: { x: 5, y: 6 } });
    await expect(page.locator(".ss__formula-cell")).toHaveText("F3");
    await tool(page, "开始", "快捷工具");
    await page.getByRole("menuitem", { name: "插入复选框" }).click();
    await expect.poll(values).toEqual([true, false]);
    expect((await snapshot()).sheets[0].cells.find(c => c.row === 0 && c.column === 0)?.value).toBe("地区");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(values).toEqual([true, true]);
    mark("开始 · 快捷工具", "插入复选框");
  } finally { await remove(); }
});

test("插入函数支持搜索和补全，三个入口均写入公式并重新计算", async ({ page, request }) => {
  const { snapshot, remove } = await pivotFixture(request, page);
  const field = page.getByRole("textbox", { name: "公式栏", exact: true });
  try {
    for (const [i, [tab, name, fn, expected]] of [
      ["插入", "函数公式", "AVERAGE", "125"], ["公式", "插入函数", "SUM", "500"], ["公式栏", "插入函数", "MAX", "200"],
    ].entries()) {
      const target = cell(page, i + ":5");
      await target.click();
      if (tab === "公式栏") await page.locator(".ss__formula-bar").getByRole("button", { name, exact: true }).click();
      else await tool(page, tab, name);
      const dialog = page.getByRole("dialog", { name: "插入函数", exact: true });
      await dialog.getByRole("searchbox").fill(fn);
      await dialog.getByRole("option").filter({ has: page.getByText(fn, { exact: true }) }).click();
      await dialog.getByRole("button", { name: "插入 " + fn, exact: true }).click();
      await expect(field).toHaveValue("=" + fn + "(");
      const formula = "=" + fn + "(D2:D5)";
      await field.fill(formula);
      await field.press("Enter");
      await expect(target).toContainText(expected);
      await expect.poll(async () => (await snapshot()).sheets[0].cells.find(c => c.row === i && c.column === 5)?.formula).toBe(formula);
      mark(tab, name);
    }
    await page.reload();
    await expect(cell(page, "0:5")).toContainText("125");
    await expect(cell(page, "1:5")).toContainText("500");
    await expect(cell(page, "2:5")).toContainText("200");
  } finally { await remove(); }
});

for (const [tab, button, title, heading, checks] of [
  ["插入", "免费模板", "销售业绩统计表", "区域", [["1:5", "284000"], ["7:5", "490000"], ["8:5", "220800"]]],
  ["常用工具", "免费模板", "项目进度跟踪表", "任务名称", [["5:3", "2"], ["5:4", "2"], ["6:1", "50.00%"]]],
  ["效率工具", "免费模板", "个人收支记账表", "日期", [["6:4", "21200"], ["7:4", "5479"], ["8:4", "15721"]]],
  ["开始", "模板", "团队排班与任务表", "成员", [["1:6", "5"], ["2:6", "4"], ["4:6", "13"]]],
] as const) {
  test(title + " 独立创建，不覆盖原工作表，核对汇总并一次撤销", async ({ page, request }) => {
    const { snapshot, remove } = await pivotFixture(request, page);
    try {
      const original = (await snapshot()).sheets[0];
      const gallery = page.getByRole("dialog", { name: "免费表格模板" });
      await tool(page, tab, button);
      await expect(gallery).toContainText("新工作表");
      if (tab === "插入") {
        await gallery.getByLabel("关闭模板库").click();
        await expect(gallery).toHaveCount(0);
        await tool(page, "开始", "快捷工具");
        await page.getByRole("menuitem", { name: "免费表格模板" }).click();
        await gallery.getByRole("button", { name: "关闭", exact: true }).click();
        await expect(gallery).toHaveCount(0);
        expect((await snapshot()).revision).toBe(2);
        mark("开始 · 快捷工具", "免费表格模板");
        mark("免费模板库", "关闭模板库", "关闭");
        await tool(page, tab, button);
      }
      await gallery.getByRole("button", { name: title, exact: true }).click();
      await expect.poll(async () => (await snapshot()).sheets.map(s => s.name)).toEqual([original.name, title]);
      expect((await snapshot()).sheets[0]).toEqual(original);
      await expect(cell(page, "0:0")).toContainText(heading);
      for (const [key, expected] of checks) {
        await expect.poll(async () => (await cell(page, key).innerText()).replace(/[¥￥,\s]/g, "").replace(/\.00$/, "")).toBe(expected);
      }
      if (tab === "常用工具") {
        const checkbox = cell(page, "2:4").getByRole("checkbox");
        const stored = async () => (await snapshot()).sheets[1]?.cells
          .find(c => c.row === 2 && c.column === 4)?.value;
        await expect(checkbox).not.toBeChecked();
        await checkbox.click();
        await expect(checkbox).toBeChecked();
        await expect.poll(stored).toBe(true);
        await expect(cell(page, "6:1")).toContainText("75.00%");
        await page.getByRole("button", { name: "撤销", exact: true }).click();
        await expect(checkbox).not.toBeChecked();
        await expect.poll(stored).toBe(false);
        await expect(cell(page, "6:1")).toContainText("50.00%");
      }
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(async () => (await snapshot()).sheets).toEqual([original]);
      mark(tab, button);
      mark("免费模板库", title);
    } finally { await remove(); }
  });
}

test("插入函数后立即全选替换，下一帧仍保留选择且公式只写入一次", async ({ page, request }) => {
  const { snapshot, remove } = await pivotFixture(request, page);
  try {
    const target = cell(page, "2:5");
    await target.click();
    await page.locator(".ss__formula-bar").getByRole("button", { name: "插入函数", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "插入函数", exact: true });
    await dialog.getByRole("searchbox").fill("MAX");
    await dialog.getByRole("option").filter({ has: page.getByText("MAX", { exact: true }) }).click();
    // Select the inserted prefix after React commits but before the next paint.
    // A delayed cursor reset used to collapse this selection before input.
    const selection = await dialog.getByRole("button", { name: "插入 MAX", exact: true }).evaluate(async button => {
      (button as HTMLButtonElement).click();
      await Promise.resolve();
      const field = document.querySelector<HTMLInputElement>(".ss__formula-input")!;
      const focused = document.activeElement === field;
      field.focus();
      field.select();
      await new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
      return { value: field.value, start: field.selectionStart, end: field.selectionEnd, focused };
    });
    expect(selection).toEqual({ value: "=MAX(", start: 0, end: 5, focused: true });
    await page.keyboard.insertText("=MAX(D2:D5)");
    await page.keyboard.press("Enter");
    await expect(target).toContainText("200");
    await expect.poll(async () => (await snapshot()).sheets[0].cells.find(c => c.row === 2 && c.column === 5)?.formula).toBe("=MAX(D2:D5)");
    await page.reload();
    await expect(cell(page, "2:5")).toContainText("200");
  } finally { await remove(); }
});
