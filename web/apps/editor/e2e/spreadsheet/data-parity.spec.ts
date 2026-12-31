import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";

async function openDataTab(page: Page) {
  await page.getByRole("tab", { name: "数据", exact: true }).click();
  const bar = page.getByRole("toolbar", { name: "数据", exact: true });
  await expect(bar).toBeVisible();
  return bar;
}

async function pickDataMenu(page: Page, menuButton: string, itemLabel: string) {
  const bar = await openDataTab(page);
  await bar.getByRole("button", { name: menuButton, exact: true }).click();
  await page.getByRole("menuitem", { name: itemLabel, exact: true }).click();
}

async function visualRowOrder(page: Page, rows: number[], col = 0) {
  return (
    await Promise.all(
      rows.map(async (row) => ({
        row,
        y: (await page.locator(`[data-cell="${row}:${col}"]`).boundingBox())?.y ?? Infinity,
      })),
    )
  )
    .sort((a, b) => a.y - b.y)
    .map((entry) => entry.row);
}

test("条件筛选保留第 0 行表头（contains/greaterThan/between/isBlank），支持清除全部筛选、刷新和撤销重做", async ({
  page,
  sheet,
}) => {
  const { write, cell, select, commit, read } = sheet;
  await write("产品", 0, 0);
  await write("销售额", 0, 1);
  const rows: Array<[string, string | null]> = [
    ["华东手机", "120"],
    ["华南平板", "80"],
    ["华东耳机", "200"],
    ["华北手表", "50"],
    ["待补录", null],
  ];
  for (const [i, [prod, amt]] of rows.entries()) {
    await write(prod, i + 1, 0);
    if (amt !== null) await write(amt, i + 1, 1);
  }

  await select(0, 0, 5, 1);
  const bar = await openDataTab(page);
  await commit(() => bar.getByRole("button", { name: "筛选", exact: true }).click());

  // 1. contains on Col A
  await cell(0, 0).click();
  await pickDataMenu(page, "筛选选项", "按条件筛选当前列…");
  const filterA = page.getByRole("dialog", { name: "筛选 A 列" });
  await expect(filterA.getByRole("tab", { name: "按条件筛选", exact: true })).toHaveAttribute("aria-selected", "true");
  await filterA.getByLabel("筛选条件").selectOption("contains");
  await filterA.getByLabel("条件值").fill("华东");
  await commit(() => filterA.getByRole("button", { name: "确定", exact: true }).click());

  // Header Row 0 MUST remain visible (regression for projection.rs:222)
  await expect(cell(0, 0)).toContainText("产品");
  await expect(cell(0, 1)).toContainText("销售额");
  await expect(page.getByRole("button", { name: "筛选 A 列", exact: true })).toBeVisible();
  await expect(cell(1, 0)).toHaveText("华东手机");
  await expect(cell(3, 0)).toHaveText("华东耳机");
  await expect(cell(2, 0)).toHaveCount(0);
  await expect(cell(4, 0)).toHaveCount(0);
  await expect(cell(5, 0)).toHaveCount(0);

  // 2. greaterThan on Col B (simultaneous multi-column filter)
  await page.getByRole("button", { name: "筛选 B 列", exact: true }).click();
  const filterB = page.getByRole("dialog", { name: "筛选 B 列" });
  await filterB.getByRole("tab", { name: "按条件筛选", exact: true }).click();
  await filterB.getByLabel("筛选条件").selectOption("greaterThan");
  await filterB.getByLabel("条件值").fill("150");
  await commit(() => filterB.getByRole("button", { name: "确定", exact: true }).click());

  await expect(cell(0, 0)).toContainText("产品");
  await expect(cell(3, 0)).toHaveText("华东耳机");
  await expect(cell(1, 0)).toHaveCount(0);

  // Reload persistence
  await page.reload();
  await expect(cell(0, 0)).toContainText("产品");
  await expect(cell(3, 0)).toHaveText("华东耳机");
  await expect(cell(1, 0)).toHaveCount(0);

  // Atomic 清除全部筛选 (clears both columns in 1 transaction, preserves autoFilter.range)
  const cleared = await commit(() => pickDataMenu(page, "筛选选项", "清除全部筛选"));
  expect(cleared.metadata.autoFilter?.range).toEqual({ startRow: 0, startColumn: 0, endRow: 5, endColumn: 1 });
  expect(cleared.metadata.autoFilter?.columns).toEqual([]);
  for (let r = 0; r <= 5; r++) await expect(cell(r, 0)).toBeVisible();

  // Undo / Redo for 清除全部筛选
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await sheet.click("撤销");
  await expect(cell(0, 0)).toContainText("产品");
  await expect(cell(3, 0)).toHaveText("华东耳机");
  await expect(cell(1, 0)).toHaveCount(0);
  await sheet.click("重做");
  await expect(cell(1, 0)).toHaveText("华东手机");

  // 3. between on Col B
  await page.getByRole("button", { name: "筛选 B 列", exact: true }).click();
  await filterB.getByRole("tab", { name: "按条件筛选", exact: true }).click();
  await filterB.getByLabel("筛选条件").selectOption("between");
  await filterB.getByLabel("最小值").fill("70");
  await filterB.getByLabel("最大值").fill("150");
  await commit(() => filterB.getByRole("button", { name: "确定", exact: true }).click());
  await expect(cell(0, 1)).toContainText("销售额");
  await expect(cell(1, 1)).toHaveText("120");
  await expect(cell(2, 1)).toHaveText("80");
  await expect(cell(3, 1)).toHaveCount(0);
  await expect(cell(4, 1)).toHaveCount(0);
  await expect(cell(5, 1)).toHaveCount(0);

  // 4. isBlank on Col B
  await page.getByRole("button", { name: "筛选 B 列", exact: true }).click();
  await filterB.getByLabel("筛选条件").selectOption("isBlank");
  const blankState = await commit(() => filterB.getByRole("button", { name: "确定", exact: true }).click());
  expect(blankState.metadata.autoFilter?.columns[0].predicate).toEqual({ type: "isBlank" });
  await expect(cell(0, 0)).toContainText("产品");
  await expect(cell(5, 0)).toHaveText("待补录");
  await expect(cell(1, 0)).toHaveCount(0);
  await expect(cell(2, 0)).toHaveCount(0);

  // Cleanup check
  await commit(() => pickDataMenu(page, "筛选选项", "清除全部筛选"));
  expect((await read()).sheet.metadata.autoFilter?.columns).toEqual([]);
});

test("按颜色筛选在共享模式与个人模式下按填充色、字体色和无填充生效，共享模式刷新持久化", async ({
  page,
  sheet,
}) => {
  const { write, cell, select, commit, read } = sheet;
  await write("项目", 0, 0);
  await write("状态", 0, 1);
  for (const [r, [p, s]] of [
    ["项目甲", "正常"],
    ["项目乙", "预警"],
    ["项目丙", "正常"],
    ["项目丁", "待定"],
  ].entries()) {
    await write(p, r + 1, 0);
    await write(s, r + 1, 1);
  }

  // Apply fill & font colors via Home tab color pickers
  const setFill = async (row: number, hex: string) => {
    await cell(row, 0).click();
    await page.getByTitle("填充颜色", { exact: true }).click();
    await commit(() => page.getByRole("option", { name: hex, exact: true }).click());
  };
  const setFont = async (row: number, hex: string) => {
    await cell(row, 0).click();
    await page.getByTitle("字体颜色", { exact: true }).click();
    await commit(() => page.getByRole("option", { name: hex, exact: true }).click());
  };

  await setFill(0, "#86909c"); // Header color (must be excluded from filter swatches!)
  await setFill(1, "#165dff");
  await setFill(3, "#165dff");
  await setFill(2, "#f53f3f");
  await setFont(2, "#ffffff");

  await select(0, 0, 4, 1);
  const bar = await openDataTab(page);
  await commit(() => bar.getByRole("button", { name: "筛选", exact: true }).click());

  // Shared fillColor filter
  const filterBtn = page.getByRole("button", { name: "筛选 A 列", exact: true });
  const menu = page.getByRole("dialog", { name: "筛选 A 列" });
  await filterBtn.click();
  await menu.getByRole("tab", { name: "按颜色筛选", exact: true }).click();
  await expect(menu.getByRole("button", { name: "按填充色筛选 #86909c" })).toHaveCount(0);
  await menu.getByRole("button", { name: "按填充色筛选 #165dff" }).click();
  const sharedFill = await commit(() => menu.getByRole("button", { name: "确定", exact: true }).click());
  expect(sharedFill.metadata.autoFilter?.columns[0].predicate).toEqual({ type: "fillColor", value: "#165dff" });
  await expect(cell(0, 0)).toContainText("项目");
  await expect(cell(1, 0)).toHaveText("项目甲");
  await expect(cell(3, 0)).toHaveText("项目丙");
  await expect(cell(2, 0)).toHaveCount(0);
  await expect(cell(4, 0)).toHaveCount(0);

  // Persist across reload
  await page.reload();
  await expect(cell(0, 0)).toContainText("项目");
  await expect(cell(1, 0)).toHaveText("项目甲");
  await expect(cell(2, 0)).toHaveCount(0);

  // Shared fontColor filter
  await filterBtn.click();
  await expect(menu.getByRole("tab", { name: "按颜色筛选", exact: true })).toHaveAttribute("aria-selected", "true");
  await menu.getByRole("button", { name: "按字体色筛选 #ffffff" }).click();
  await commit(() => menu.getByRole("button", { name: "确定", exact: true }).click());
  await expect(cell(2, 0)).toHaveText("项目乙");
  await expect(cell(1, 0)).toHaveCount(0);

  // Personal color filter (无填充) must NOT bump shared snapshot revision
  const beforePersonal = (await read()).revision;
  await filterBtn.click();
  await menu.getByLabel("筛选对所有人可见").uncheck();
  await menu.getByRole("button", { name: "按填充色筛选 无填充" }).click();
  await menu.getByRole("button", { name: "确定", exact: true }).click();
  await expect(page.getByRole("status", { name: "个人筛选模式" })).toBeVisible();
  await expect(cell(0, 0)).toContainText("项目");
  await expect(cell(4, 0)).toHaveText("项目丁");
  await expect(cell(2, 0)).toHaveCount(0);
  expect((await read()).revision).toBe(beforePersonal);

  // Exit personal filter -> back to shared fontColor filter
  await page.getByRole("button", { name: "退出个人筛选", exact: true }).click();
  await expect(cell(2, 0)).toHaveText("项目乙");
  await expect(cell(4, 0)).toHaveCount(0);
});

test("个人筛选模式下数据功能区排序切换为个人升序/个人降序/个人多级排序，不改写共享快照", async ({
  page,
  sheet,
}) => {
  const { write, cell, read } = sheet;
  await write("部门", 0, 0);
  await write("金额", 0, 1);
  await write("研发", 1, 0);
  await write("300", 1, 1);
  await write("产品", 2, 0);
  await write("100", 2, 1);
  await write("研发", 3, 0);
  await write("200", 3, 1);

  const beforeRevision = (await read()).revision;
  await pickDataMenu(page, "筛选视图", "开启个人筛选");
  await expect(page.getByRole("status", { name: "个人筛选模式" })).toBeVisible();

  const bar = await openDataTab(page);
  await cell(1, 1).click();
  await bar.getByRole("button", { name: "排序", exact: true }).click();
  await expect(page.getByRole("menuitem", { name: "个人升序", exact: true })).toBeEnabled();
  await expect(page.getByRole("menuitem", { name: "个人降序", exact: true })).toBeEnabled();
  await expect(page.getByRole("menuitem", { name: "个人多级排序…", exact: true })).toBeEnabled();
  await page.getByRole("menuitem", { name: "个人升序", exact: true }).click();

  await expect.poll(() => visualRowOrder(page, [0, 1, 2, 3], 1)).toEqual([0, 2, 3, 1]);
  expect((await read()).revision).toBe(beforeRevision);

  // Personal descending via Ribbon
  await bar.getByRole("button", { name: "排序", exact: true }).click();
  await page.getByRole("menuitem", { name: "个人降序", exact: true }).click();
  await expect.poll(() => visualRowOrder(page, [0, 1, 2, 3], 1)).toEqual([0, 1, 3, 2]);
  expect((await read()).revision).toBe(beforeRevision);

  // Personal multi-level sort dialog via Ribbon
  await bar.getByRole("button", { name: "排序", exact: true }).click();
  await page.getByRole("menuitem", { name: "个人多级排序…", exact: true }).click();
  const sortDialog = page.getByRole("dialog", { name: "个人多级排序" });
  await expect(sortDialog).toBeVisible();
  await sortDialog.getByLabel("主要关键字", { exact: true }).selectOption("0");
  await sortDialog.getByLabel("第1级排序依据").selectOption("pinyin");
  await sortDialog.getByLabel("第1级顺序").selectOption("ascending");
  await sortDialog.getByText("＋ 添加条件").click();
  await sortDialog.getByLabel("次要关键字 1", { exact: true }).selectOption("1");
  await sortDialog.getByLabel("第2级顺序").selectOption("ascending");
  await sortDialog.getByRole("button", { name: "确定排序", exact: true }).click();

  // 产品(row 2, 100), 研发(row 3, 200), 研发(row 1, 300)
  await expect.poll(() => visualRowOrder(page, [0, 1, 2, 3], 0)).toEqual([0, 2, 3, 1]);
  expect((await read()).revision).toBe(beforeRevision);

  await page.getByRole("button", { name: "退出个人筛选", exact: true }).click();
  await expect.poll(() => visualRowOrder(page, [0, 1, 2, 3], 0)).toEqual([0, 1, 2, 3]);
});

test("重复项三合一菜单：高亮/取消高亮重复项、删除重复项及撤销重做、拒绝录入/取消拒绝录入重复项（编辑与粘贴均拦截）", async ({
  page,
  sheet,
  context,
  baseURL,
}) => {
  await context.grantPermissions(["clipboard-read", "clipboard-write"], { origin: baseURL });
  const { write, cell, select, commit, read } = sheet;
  await write("工号", 0, 0);
  await write("A01", 1, 0);
  await write("A02", 2, 0);
  await write("A01", 3, 0);
  await write("A03", 4, 0);

  // 1. 高亮重复项
  await select(0, 0, 4, 0);
  const highlighted = await commit(() => pickDataMenu(page, "重复项", "高亮重复项"));
  expect(highlighted.metadata.conditionalFormats.some((r) => r.id.startsWith("cf-dup-"))).toBe(true);
  await cell(0, 3).click();
  const uniqueBg = await cell(2, 0).evaluate((el) => getComputedStyle(el).backgroundColor);
  await expect.poll(() => cell(1, 0).evaluate((el) => getComputedStyle(el).backgroundColor)).not.toBe(uniqueBg);
  const dupBg = await cell(1, 0).evaluate((el) => getComputedStyle(el).backgroundColor);
  await expect.poll(() => cell(3, 0).evaluate((el) => getComputedStyle(el).backgroundColor)).toBe(dupBg);

  await page.reload();
  await cell(0, 3).click();
  await expect.poll(() => cell(1, 0).evaluate((el) => getComputedStyle(el).backgroundColor)).toBe(dupBg);

  // 2. 取消高亮重复项
  await select(0, 0, 4, 0);
  const clearedHighlight = await commit(() => pickDataMenu(page, "重复项", "取消高亮重复项"));
  expect(clearedHighlight.metadata.conditionalFormats.some((r) => r.id.startsWith("cf-dup-"))).toBe(false);
  await cell(0, 3).click();
  await expect.poll(() => cell(1, 0).evaluate((el) => getComputedStyle(el).backgroundColor)).toBe(uniqueBg);

  // 3. 删除重复项… + undo/redo
  await select(0, 0, 4, 0);
  await pickDataMenu(page, "重复项", "删除重复项…");
  const dedupeDialog = page.getByRole("dialog", { name: "删除重复项" });
  await expect(dedupeDialog).toBeVisible();
  await commit(() => dedupeDialog.getByRole("button", { name: "删除重复行" }).click());
  await expect(cell(3, 0)).toHaveText("A03");
  await expect(cell(4, 0)).toHaveText("");

  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await sheet.click("撤销");
  await expect(cell(3, 0)).toHaveText("A01");
  await expect(cell(4, 0)).toHaveText("A03");
  await sheet.click("重做");
  await expect(cell(3, 0)).toHaveText("A03");

  // 4. 拒绝录入重复项 (edit AND paste rejection)
  await select(1, 0, 5, 0);
  const rejectedRule = await commit(() => pickDataMenu(page, "重复项", "拒绝录入重复项"));
  expect(rejectedRule.metadata.dataValidations.some((r) => r.kind.type === "unique")).toBe(true);

  const beforeBadEdit = await read();
  await cell(4, 0).dblclick();
  const editor = page.locator("input.ss-grid__editor");
  await editor.fill("a01");
  await editor.press("Enter");
  await expect(page.getByRole("alert")).toContainText(/重复/);
  expect(await read()).toEqual(beforeBadEdit);
  if (await editor.isVisible()) await editor.press("Escape");

  // Paste duplicate via clipboard -> rejected!
  await cell(4, 0).click();
  await page.evaluate(() => navigator.clipboard.writeText("A02"));
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await sheet.button("粘贴").click();
  await expect(page.getByRole("alert")).toContainText(/重复/);
  expect(await read()).toEqual(beforeBadEdit);

  // Unique value succeeds & persists across reload
  await write("A04", 4, 0);
  await page.reload();
  await expect(cell(4, 0)).toHaveText("A04");

  // 5. 取消拒绝录入重复项 -> duplicate entry now allowed
  await select(1, 0, 5, 0);
  const clearedReject = await commit(() => pickDataMenu(page, "重复项", "取消拒绝录入重复项"));
  expect(clearedReject.metadata.dataValidations.some((r) => r.kind.type === "unique")).toBe(false);
  await write("A01", 5, 0);
  await expect(cell(5, 0)).toHaveText("A01");
});

test("数据验证与下拉选项升级：彩色胶囊渲染、动态区域引用、比较运算符、规则管理器与圈释无效数据", async ({
  page,
  sheet,
}) => {
  const { write, cell, select, commit, read } = sheet;
  // Seed dynamic listRange source in E1:E3
  await write("高优", 0, 4);
  await write("常规", 1, 4);
  await write("低优", 2, 4);
  // Seed pre-existing invalid & valid numbers in C1:C2 before adding validation
  await write("5", 0, 2);
  await write("20", 1, 2);

  // 1. Colored dropdown pills via Data -> 下拉选项
  await select(0, 0, 1, 0);
  const bar = await openDataTab(page);
  await bar.getByRole("button", { name: "下拉选项", exact: true }).click();
  const dialog = page.getByRole("dialog", { name: "数据验证", exact: true });
  await expect(dialog).toBeVisible();
  await dialog.getByLabel("下拉选项", { exact: true }).fill("进行中\n已完成\n已阻塞");
  await dialog.getByRole("button", { name: "设置 进行中 的标签颜色" }).click();
  await dialog.getByRole("button", { name: "进行中 设为蓝色" }).click();
  await dialog.getByRole("button", { name: "设置 已完成 的标签颜色" }).click();
  await dialog.getByRole("button", { name: "已完成 设为绿色" }).click();
  await dialog.getByRole("button", { name: "设置 已阻塞 的标签颜色" }).click();
  await dialog.getByRole("button", { name: "已阻塞 设为红色" }).click();
  await commit(() => dialog.getByRole("button", { name: "应用验证", exact: true }).click());

  await page.getByRole("button", { name: "展开 A1 下拉选项", exact: true }).click();
  const picker = page.getByRole("dialog", { name: "下拉选择 A1" });
  await expect(picker.getByRole("option", { name: "已完成" }).locator(".ss-validation__pill")).toHaveCSS(
    "background-color",
    "rgb(232, 255, 234)",
  );
  await commit(() => picker.getByRole("option", { name: "已完成" }).click());
  const gridPill = cell(0, 0).locator(".ss-grid__pill");
  await expect(gridPill).toHaveText("已完成");
  await expect(gridPill).toHaveCSS("background-color", "rgb(232, 255, 234)");
  await expect(gridPill).toHaveCSS("color", "rgb(0, 154, 41)");

  await page.reload();
  await expect(cell(0, 0).locator(".ss-grid__pill")).toHaveText("已完成");

  // 2. Dynamic listRange (=E1:E3)
  await cell(0, 1).click();
  await pickDataMenu(page, "数据验证", "新建 / 编辑数据验证…");
  await dialog.getByRole("button", { name: "引用单元格区域", exact: true }).click();
  await dialog.getByLabel("选项来源区域").fill("=E1:E3");
  await commit(() => dialog.getByRole("button", { name: "应用验证", exact: true }).click());
  await page.getByRole("button", { name: "展开 B1 下拉选项", exact: true }).click();
  const pickerB = page.getByRole("dialog", { name: "下拉选择 B1" });
  await expect(pickerB.getByRole("option")).toHaveText(["高优", "常规", "低优"]);
  await pickerB.press("Escape");

  // Mutate source E3 -> picker resolves dynamically without editing rule
  await write("极低", 2, 4);
  await page.getByRole("button", { name: "展开 B1 下拉选项", exact: true }).click();
  await expect(pickerB.getByRole("option")).toHaveText(["高优", "常规", "极低"]);
  await commit(() => pickerB.getByRole("option", { name: "高优" }).click());
  await expect(cell(0, 1)).toHaveText("高优");

  // 3. Comparison operator (greaterThan) + 圈释无效数据 on pre-existing invalid C1=5
  await select(0, 2, 1, 2);
  await pickDataMenu(page, "数据验证", "新建 / 编辑数据验证…");
  await dialog.getByLabel("验证规则").selectOption("wholeNumber");
  await dialog.getByLabel("比较条件").selectOption("greaterThan");
  await dialog.getByLabel("比较值").fill("10");
  await dialog.getByLabel("错误提示").fill("数值必须大于 10");
  await commit(() => dialog.getByRole("button", { name: "应用验证", exact: true }).click());

  await expect(cell(0, 2).locator(".ss-grid__invalid-ring")).toHaveCount(0);
  await pickDataMenu(page, "数据验证", "圈释无效数据");
  await expect(cell(0, 2)).toHaveAttribute("data-invalid-circle", "true");
  await expect(cell(0, 2).locator(".ss-grid__invalid-ring")).toBeVisible();
  await expect(cell(1, 2).locator(".ss-grid__invalid-ring")).toHaveCount(0);

  // Toggle off 圈释无效数据
  await pickDataMenu(page, "数据验证", "圈释无效数据");
  await expect(cell(0, 2).locator(".ss-grid__invalid-ring")).toHaveCount(0);

  // 4. textLength rule on D1
  await cell(0, 3).click();
  await pickDataMenu(page, "数据验证", "新建 / 编辑数据验证…");
  await dialog.getByLabel("验证规则").selectOption("textLength");
  await dialog.getByLabel("最小长度").fill("2");
  await dialog.getByLabel("最大长度").fill("4");
  await dialog.getByLabel("错误提示").fill("长度需 2 到 4 字");
  await commit(() => dialog.getByRole("button", { name: "应用验证", exact: true }).click());

  await cell(0, 3).dblclick();
  const editor = page.locator("input.ss-grid__editor");
  await editor.fill("X");
  await editor.press("Enter");
  await expect(page.getByRole("alert")).toContainText("长度需 2 到 4 字");
  if (await editor.isVisible()) await editor.press("Escape");
  await write("OK", 0, 3);

  // 5. ValidationRulesDialog (管理验证规则…): jump, edit, delete
  await pickDataMenu(page, "数据验证", "管理验证规则…");
  const manager = page.getByRole("dialog", { name: "管理数据验证规则", exact: true });
  await expect(manager).toContainText("4 条");
  await expect(manager.locator(".ss-validation__pill")).toHaveCount(3);

  // Jump to C1:C2
  await manager.getByRole("button", { name: "C1:C2", exact: true }).click();
  await expect(page.locator(".ss__formula-cell")).toHaveText("C1");

  // Edit D1 rule
  await manager.getByRole("button", { name: "编辑规则 D1", exact: true }).click();
  await expect(dialog).toBeVisible();
  await dialog.getByLabel("最大长度").fill("6");
  await commit(() => dialog.getByRole("button", { name: "保存修改", exact: true }).click());

  // Reopen manager and delete D1 rule
  await pickDataMenu(page, "数据验证", "管理验证规则…");
  await expect(manager).toContainText("4 条");
  await expect(manager).toContainText("介于 2 ～ 6");
  await commit(() => manager.getByRole("button", { name: "删除规则 D1", exact: true }).click());
  await expect(manager).toContainText("3 条");
  await manager.getByRole("button", { name: "关闭", exact: true }).click();

  await page.reload();
  expect((await read()).sheet.metadata.dataValidations).toHaveLength(3);
  await write("很长的新字符串", 0, 3);
  await expect(cell(0, 3)).toHaveText("很长的新字符串");
});

test("行/列大纲分组：创建、折叠展开 gutter 切换与层级按钮、刷新持久化、撤销重做及取消分组", async ({
  page,
  sheet,
}) => {
  const { write, cell, select, commit, read } = sheet;
  for (let r = 0; r < 6; r++) {
    await write(`行${r + 1}`, r, 0);
    await write(`B${r + 1}`, r, 1);
    await write(`C${r + 1}`, r, 2);
    await write(`D${r + 1}`, r, 3);
  }

  // Create row group for rows 2..4 (0-indexed 1..3)
  await select(1, 0, 3, 0);
  const withRowGroup = await commit(() => pickDataMenu(page, "分组", "创建行分组"));
  expect(withRowGroup.metadata.rowGroups).toEqual([{ start: 1, end: 3 }]);

  const collapseRowBtn = page.getByRole("button", { name: "折叠第 2–4 行分组", exact: true });
  await expect(collapseRowBtn).toBeVisible();
  await expect(page.getByRole("button", { name: "行大纲级别 1", exact: true })).toBeVisible();
  await expect(page.getByRole("button", { name: "行大纲级别 2", exact: true })).toBeVisible();

  // Collapse row group via [-] gutter toggle
  await commit(() => collapseRowBtn.click());
  await expect(cell(0, 0)).toBeVisible();
  await expect(cell(1, 0)).toHaveCount(0);
  await expect(cell(2, 0)).toHaveCount(0);
  await expect(cell(3, 0)).toHaveCount(0);
  await expect(cell(4, 0)).toBeVisible();

  // Create column group for cols B..C (0-indexed 1..2)
  await select(0, 1, 0, 2);
  const withColGroup = await commit(() => pickDataMenu(page, "分组", "创建列分组"));
  expect(withColGroup.metadata.columnGroups).toEqual([{ start: 1, end: 2 }]);

  const collapseColBtn = page.getByRole("button", { name: "折叠第 B–C 列分组", exact: true });
  await expect(collapseColBtn).toBeVisible();
  await commit(() => collapseColBtn.click());
  await expect(cell(0, 0)).toBeVisible();
  await expect(cell(0, 1)).toHaveCount(0);
  await expect(cell(0, 2)).toHaveCount(0);
  await expect(cell(0, 3)).toBeVisible();

  // Reload persistence: both row and column collapse states persist
  await page.reload();
  await expect(cell(1, 0)).toHaveCount(0);
  await expect(cell(4, 0)).toBeVisible();
  await expect(cell(0, 1)).toHaveCount(0);
  await expect(cell(0, 3)).toBeVisible();

  // Expand via level buttons 2
  await commit(() => page.getByRole("button", { name: "行大纲级别 2", exact: true }).click());
  await expect(cell(1, 0)).toBeVisible();
  await expect(cell(3, 0)).toBeVisible();
  await commit(() => page.getByRole("button", { name: "列大纲级别 2", exact: true }).click());
  await expect(cell(0, 1)).toBeVisible();
  await expect(cell(0, 2)).toBeVisible();

  // Collapse via level button 1 and verify Undo/Redo
  await commit(() => page.getByRole("button", { name: "行大纲级别 1", exact: true }).click());
  await expect(cell(1, 0)).toHaveCount(0);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await sheet.click("撤销");
  await expect(cell(1, 0)).toBeVisible();
  await sheet.click("重做");
  await expect(cell(1, 0)).toHaveCount(0);

  // Ribbon 全部展开 -> Ungroup rows
  await commit(() => pickDataMenu(page, "分组", "全部展开"));
  await expect(cell(1, 0)).toBeVisible();
  await select(1, 0, 3, 0);
  const ungrouped = await commit(() => pickDataMenu(page, "分组", "取消行分组"));
  expect(ungrouped.metadata.rowGroups ?? []).toEqual([]);
  expect((await read()).sheet.metadata.columnGroups).toEqual([{ start: 1, end: 2 }]);
});

test("数据工具：分类汇总插入 SUBTOTAL 与行大纲分组、导入 CSV/TSV 数据、跨文件引用打开弹窗", async ({
  page,
  sheet,
}) => {
  const { write, cell, select, commit, read } = sheet;
  // 1. 分类汇总…
  await write("大区", 0, 0);
  await write("营收", 0, 1);
  for (const [r, [region, rev]] of [
    ["华东", "100"],
    ["华东", "200"],
    ["华南", "50"],
    ["华南", "150"],
  ].entries()) {
    await write(region, r + 1, 0);
    await write(rev, r + 1, 1);
  }

  await select(0, 0, 4, 1);
  await pickDataMenu(page, "数据工具", "分类汇总…");
  const subtotalDialog = page.getByRole("dialog", { name: "分类汇总", exact: true });
  await expect(subtotalDialog).toBeVisible();
  const afterSubtotal = await commit(() => subtotalDialog.getByRole("button", { name: "确定", exact: true }).click());

  expect(afterSubtotal.cells.some((c) => c.formula?.startsWith("=SUBTOTAL(9,"))).toBe(true);
  expect((afterSubtotal.metadata.rowGroups ?? []).length).toBeGreaterThanOrEqual(2);
  // Rows: 0=header, 1-2=华东(100,200), 3=华东汇总(300), 4-5=华南(50,150), 6=华南汇总(200), 7=总计(500)
  await expect(cell(3, 0)).toHaveText("华东 汇总");
  await expect(cell(3, 1)).toHaveText("300");
  await expect(cell(6, 0)).toHaveText("华南 汇总");
  await expect(cell(6, 1)).toHaveText("200");
  await expect(cell(7, 0)).toHaveText("总计");
  await expect(cell(7, 1)).toHaveText("500");

  await page.reload();
  await expect(cell(7, 1)).toHaveText("500");
  expect((await read()).sheet.metadata.rowGroups?.length).toBeGreaterThanOrEqual(2);

  // Undo subtotal atomically restores original 5 rows
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await sheet.click("撤销");
  await expect(cell(4, 1)).toHaveText("150");
  await expect(cell(5, 0)).toHaveText("");

  // 2. 导入数据 (CSV/TSV)…
  await cell(0, 2).click();
  await pickDataMenu(page, "数据工具", "导入数据 (CSV/TSV)…");
  const importDialog = page.getByRole("dialog", { name: "导入数据 (CSV/TSV)", exact: true });
  await expect(importDialog).toBeVisible();
  await importDialog.getByLabel("粘贴 CSV 或 TSV 文本").fill("商品,单价\n机械键盘,299\n无线鼠标,149");
  await expect(importDialog.getByRole("table", { name: "导入预览" })).toContainText("机械键盘");
  await commit(() => importDialog.getByRole("button", { name: "开始导入", exact: true }).click());

  await expect(cell(0, 2)).toHaveText("商品");
  await expect(cell(1, 2)).toHaveText("机械键盘");
  await expect(cell(1, 3)).toHaveText("299");
  await expect(cell(2, 2)).toHaveText("无线鼠标");
  await expect(cell(2, 3)).toHaveText("149");

  await page.reload();
  await expect(cell(1, 2)).toHaveText("机械键盘");
  await expect(cell(2, 3)).toHaveText("149");

  // 3. 跨文件引用 (IMPORTRANGE)… opens ImportRangeDialog and cleans draft on Escape
  await cell(0, 5).click();
  await pickDataMenu(page, "数据工具", "跨文件引用 (IMPORTRANGE)…");
  const importRange = page.getByRole("dialog", { name: "跨文件引用", exact: true });
  await expect(importRange).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(importRange).toHaveCount(0);
  await expect(page.getByRole("textbox", { name: "公式栏", exact: true })).toHaveValue("");
});

if (process.env.OO_DATA_QA_SHOT_DIR) {
  test("visual QA screenshots for redesigned 数据 tab, grid features, and dialogs", async ({ page, sheet }) => {
    const outDir = process.env.OO_DATA_QA_SHOT_DIR!;
    const { write, cell, select, commit } = sheet;
    await page.setViewportSize({ width: 1440, height: 900 });

    const headers = ["项目名称", "状态", "实际(万)", "预算(万)", "负责人"];
    for (const [c, text] of headers.entries()) await write(text, 0, c);
    const dataRows = [
      ["华东大促", "已完成", "118", "120", "林晓"],
      ["华南渠道", "进行中", "5", "80", "陈明"],
      ["华北推广", "已阻塞", "210", "200", "王磊"],
      ["西南上线", "已完成", "92", "95", "李娜"],
      ["海外试点", "进行中", "140", "150", "周涛"],
    ];
    for (const [r, row] of dataRows.entries()) {
      for (const [c, text] of row.entries()) await write(text, r + 1, c);
    }

    // 1. Clean 1440x900 redesigned 数据 tab ribbon
    const bar = await openDataTab(page);
    await cell(0, 0).click();
    await page.screenshot({ path: `${outDir}/qa-01-data-ribbon.png`, animations: "disabled" });

    // Configure colored dropdown pills on B2:B6
    await select(1, 1, 5, 1);
    await bar.getByRole("button", { name: "下拉选项", exact: true }).click();
    const valDialog = page.getByRole("dialog", { name: "数据验证", exact: true });
    await valDialog.getByLabel("下拉选项", { exact: true }).fill("进行中\n已完成\n已阻塞");
    await valDialog.getByRole("button", { name: "设置 进行中 的标签颜色" }).click();
    await valDialog.getByRole("button", { name: "进行中 设为蓝色" }).click();
    await valDialog.getByRole("button", { name: "设置 已完成 的标签颜色" }).click();
    await valDialog.getByRole("button", { name: "已完成 设为绿色" }).click();
    await valDialog.getByRole("button", { name: "设置 已阻塞 的标签颜色" }).click();
    // 3. Screenshot of ValidationDialog with color tag picker expanded
    await page.screenshot({ path: `${outDir}/qa-03-validation-dialog.png`, animations: "disabled" });
    await valDialog.getByRole("button", { name: "已阻塞 设为红色" }).click();
    await commit(() => valDialog.getByRole("button", { name: "应用验证", exact: true }).click());

    // Configure wholeNumber > 50 on C2:C6 so C3 (=5) is invalid, then enable 圈释无效数据
    await select(1, 2, 5, 2);
    await pickDataMenu(page, "数据验证", "新建 / 编辑数据验证…");
    await valDialog.getByLabel("验证规则").selectOption("wholeNumber");
    await valDialog.getByLabel("比较条件").selectOption("greaterThan");
    await valDialog.getByLabel("比较值").fill("50");
    await commit(() => valDialog.getByRole("button", { name: "应用验证", exact: true }).click());
    await pickDataMenu(page, "数据验证", "圈释无效数据");
    await expect(cell(2, 2).locator(".ss-grid__invalid-ring")).toBeVisible();

    // Create row & column outline groups
    await select(1, 0, 3, 0);
    await commit(() => pickDataMenu(page, "分组", "创建行分组"));
    await select(0, 2, 0, 3);
    await commit(() => pickDataMenu(page, "分组", "创建列分组"));

    // Enable AutoFilter on A1:E6 and open ColumnFilterMenu on Col E so Col B pills & Col C invalid ring are fully unobstructed
    await select(0, 0, 5, 4);
    await commit(() => bar.getByRole("button", { name: "筛选", exact: true }).click());
    await cell(0, 0).click();
    await page.getByRole("button", { name: "筛选 E 列", exact: true }).click();
    const filterE = page.getByRole("dialog", { name: "筛选 E 列" });
    await filterE.getByRole("tab", { name: "按条件筛选", exact: true }).click();
    await filterE.getByLabel("筛选条件").selectOption("isNotBlank");
    await expect(filterE).toContainText("匹配 5 行");

    // 2. Grid showing ColumnFilterMenu + colored pills + invalid circle + row/col outline gutters
    await page.screenshot({ path: `${outDir}/qa-02-grid-filter-pills-outline.png`, animations: "disabled" });
    await page.keyboard.press("Escape");

    // 4. Bonus: SubtotalDialog screenshot
    await select(0, 0, 5, 4);
    await pickDataMenu(page, "数据工具", "分类汇总…");
    await expect(page.getByRole("dialog", { name: "分类汇总", exact: true })).toBeVisible();
    await page.screenshot({ path: `${outDir}/qa-04-subtotal-dialog.png`, animations: "disabled" });
    await page.keyboard.press("Escape");
  });
}
