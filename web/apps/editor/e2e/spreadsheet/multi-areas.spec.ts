import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";
import { readXlsxSheets } from "../support/workbookExport.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const ranges = [
  { startRow: 0, startColumn: 0, endRow: 1, endColumn: 0 },
  { startRow: 2, startColumn: 3, endRow: 3, endColumn: 3 },
];

async function selectBoth(page: Page) {
  const cell = (row: number, col: number) => page.locator('[data-cell="' + row + ':' + col + '"]');
  await cell(0, 0).click();
  await cell(1, 0).click({ modifiers: ["Shift"] });
  await cell(2, 3).click({ modifiers: ["ControlOrMeta"] });
  await cell(3, 3).click({ modifiers: ["Shift"] });
  await expect(page.getByText("已选 2 个区域")).toHaveAttribute("title", "A1:A2、D3:D4");
}

test("多区域统计、外框和撤销不改变间隔格，重叠选区只统计一次并禁止写入", async ({ page, sheet }, info) => {
  await sheet.write("3");
  await sheet.write("=A1+2", 1);
  await sheet.write("100", 1, 1);
  await sheet.write("7", 2, 3);
  await sheet.write("9", 3, 3);
  await selectBoth(page);
  const stats = page.getByLabel("选区统计").locator("strong");
  await expect(stats).toHaveText(["4", "24", "6", "9", "3"]);
  const border = async () => {
    await sheet.button("边框").click();
    await page.getByRole("menuitem", { name: "外侧框线", exact: true }).click();
  };
  const saved = await sheet.commit(border);
  for (const area of ranges) {
    const edges = (row: number) => saved.cells.find(c => c.row === row && c.column === area.startColumn)?.style?.borders;
    expect(edges(area.startRow)?.top?.style).toBe("thin");
    expect(edges(area.startRow)?.bottom).toBeFalsy();
    expect(edges(area.endRow)?.bottom?.style).toBe("thin");
  }
  expect(saved.cells.find(c => c.value === 100)?.style).toBeFalsy();
  await expect(stats).toHaveText(["4", "24", "6", "9", "3"]);
  await page.screenshot({ path: info.outputPath("multi-areas.png") });
  expect((await sheet.click("撤销")).cells.every(c => !c.style)).toBe(true);
  await sheet.select(0, 0, 1, 0);
  await sheet.cell(1, 0).click({ modifiers: ["ControlOrMeta"] });
  await expect(stats).toHaveText(["2", "8", "4", "5", "3"]);
  const before = await sheet.read();
  await border();
  await expect(page.getByText(/所选区域重叠/)).toBeVisible();
  expect(await sheet.read()).toEqual(before);
});

test("合并并居中和取消合并在两个区域同时生效", async ({ page, sheet }) => {
  await sheet.write("甲");
  await sheet.write("乙", 2, 3);
  await selectBoth(page);
  const merged = await sheet.commit(async () => {
    await sheet.button("合并选项").click();
    await page.getByRole("menuitem", { name: "合并并居中", exact: true }).click();
  });
  expect(merged.metadata.mergedRanges).toEqual(ranges);
  for (const c of merged.cells.filter(c => c.value)) expect(c.style?.alignment?.horizontal).toBe("center");
  expect((await sheet.click("合并")).metadata.mergedRanges).toEqual([]);
  expect((await sheet.click("撤销")).metadata.mergedRanges).toEqual(ranges);
});

test("条件格式以首个区域为基准平移公式并保留绝对地址", async ({ page, sheet }) => {
  await sheet.write("6", 0, 1);
  await sheet.write("7");
  await sheet.write("8", 2, 3);
  await selectBoth(page);
  const saved = await sheet.commit(async () => {
    await sheet.button("条件格式").click();
    const panel = page.locator(".ssr__cformat");
    await panel.getByRole("button", { name: "自定义公式 ›", exact: true }).click();
    await expect(panel.getByText(/首个区域的 A1/)).toBeVisible();
    await panel.getByLabel("条件公式").fill("=A1>$B$1");
    await panel.getByRole("button", { name: "应用", exact: true }).click();
  });
  expect(saved.metadata.conditionalFormats).toMatchObject(ranges.map((range, i) =>
    ({ range, predicate: { type: "formula", value: i ? "=D3>$B$1" : "=A1>$B$1" } })));
  for (const range of ranges) await expect(sheet.cell(range.startRow, range.startColumn)).toHaveCSS("background-color", "rgb(255, 241, 240)");
  if (await page.locator(".ssr__cformat").isVisible()) await page.keyboard.press("Escape");
  expect((await sheet.click("撤销")).metadata.conditionalFormats).toEqual([]);
});

test("链接跨区跳过空白，保留公式和数字，严格 XLSX 回读后位置一致", async ({ page, sheet, request }) => {
  await sheet.write("2");
  await sheet.write("=A1+1", 1);
  await sheet.write("间隔格", 1, 2);
  await sheet.write("资料", 3, 3);
  await selectBoth(page);
  const href = "https://example.org/guide";
  const saved = await sheet.commit(async () => {
    await page.keyboard.press("Control+k");
    const dialog = page.getByRole("dialog");
    await dialog.getByLabel("链接地址").fill(href);
    await dialog.getByLabel("跳过空白单元格").check();
    await dialog.getByRole("button", { name: "插入", exact: true }).click();
  });
  const response = await request.get(api + sheet.id + "/export/xlsx");
  expect(response.ok()).toBe(true);
  const [copy] = await readXlsxSheets(request, await response.body());
  for (const model of [saved, copy]) {
    expect(model.cells.filter(c => c.attrs.hyperlink === href)).toMatchObject([
      { row: 0, column: 0, value: 2 }, { row: 1, column: 0, formula: "=A1+1" },
      { row: 3, column: 3, value: "资料" },
    ]);
  }
  expect((await sheet.click("撤销")).cells.every(c => !c.attrs.hyperlink)).toBe(true);
});

test("多区表格样式保留原筛选，可以同时切换标题和清除样式", async ({ page, sheet }) => {
  await sheet.write("分类", 0, 5);
  await sheet.write("甲", 1, 5);
  await sheet.select(0, 5, 2, 5);
  const pick = (name: string) => page.getByRole("menuitem", { name, exact: true }).click();
  const original = await sheet.commit(async () => {
    await sheet.button("表格样式").click();
    await page.getByRole("checkbox", { name: "筛选按钮" }).check();
    await pick("绿色表格样式");
  });
  const filter = original.metadata.autoFilter;
  expect(filter?.range.startColumn).toBe(5);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await selectBoth(page);
  const saved = await sheet.commit(async () => {
    await sheet.button("表格样式").click();
    await expect(page.getByRole("checkbox", { name: "筛选按钮" })).toBeDisabled();
    await pick("蓝色表格样式");
  });
  const changed = await sheet.commit(() => page.getByRole("checkbox", { name: "标题行" }).uncheck());
  const cleared = await sheet.commit(() => page.getByRole("button", { name: "清除表格样式" }).click());
  for (const model of [saved, changed, cleared]) {
    expect(model.metadata.autoFilter).toEqual(filter);
    expect(model.cells.filter(c => c.column === 5)).toEqual(original.cells);
    for (const range of ranges) {
      const header = model.cells.find(c => c.row === range.startRow && c.column === range.startColumn);
      expect(header?.style?.fill?.background ?? null).toBe(model === saved ? "#165dff" : model === changed ? "#ffffff" : null);
    }
  }
});

test("重复项规则分区生效且取消规则不会清掉其他区域", async ({ page, sheet }) => {
  await sheet.write("甲");
  await sheet.write("甲", 1);
  await sheet.write("甲", 2, 3);
  await sheet.write("乙", 3, 3);
  const run = (name: string) => sheet.commit(async () => {
    await page.getByRole("tab", { name: "数据", exact: true }).click();
    const bar = page.getByRole("toolbar", { name: "数据", exact: true });
    await bar.getByRole("button", { name: "重复项", exact: true }).click();
    await page.getByRole("menuitem", { name, exact: true }).click();
  });
  await sheet.select(0, 5, 2, 5);
  const first = await run("高亮重复项");
  await selectBoth(page);
  const saved = await run("高亮重复项");
  expect(saved.metadata.conditionalFormats.slice(1).map(r => r.range)).toEqual(ranges);
  expect((await run("取消高亮重复项")).metadata.conditionalFormats).toEqual(first.metadata.conditionalFormats);
  const validated = await run("拒绝录入重复项");
  expect(validated.metadata.dataValidations.map(r => r.range)).toEqual(ranges);
  expect((await run("取消拒绝录入重复项")).metadata.dataValidations).toEqual([]);
});

test("协作编辑者首个区域含只读格时禁止对末区单独写入", async ({ request, sheet, browser }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "Requires distinct editor sessions");
  const base = api + sheet.id;
  const before = await sheet.read();
  const user = "batch-link-editor";
  expect((await request.put(base + "/collaborators/" + user, { data: { role: "editor" } })).ok()).toBe(true);
  const rule = { sheetId: "sheet-1", range: { ...ranges[0], endRow: 0 }, defaultAccess: "view", members: {} };
  expect((await request.put(base + "/spreadsheet-protections", {
    data: { expectedRevision: before.revision, expectedVersion: 0, rules: [rule] },
  })).ok()).toBe(true);
  const peer = await browser.newPage(sheetSession(user));
  try {
    await peer.goto("/?doc=" + sheet.id + "&shared=1");
    await expect(peer.locator('[data-cell="0:0"]')).toHaveAttribute("data-access", "view");
    await selectBoth(peer);
    const ribbon = peer.locator(".ssr__homebar");
    for (const name of ["边框", "合并", "表格样式"]) {
      await expect(ribbon.getByRole("button", { name, exact: true })).toBeDisabled();
    }
    await peer.keyboard.press("Control+k");
    await expect(peer.getByRole("dialog")).toHaveCount(0);
    await peer.keyboard.press("Delete");
    expect(await sheet.read()).toEqual(before);
  } finally {
    await peer.close();
  }
});

test("离屏公式随上游值重新求和，切换选区不复用过期统计", async ({ page, sheet }) => {
  const jump = async (address: string) => {
    await page.getByRole("button", { name: "名称框", exact: true }).click();
    const input = page.getByRole("textbox", { name: "名称框" });
    await input.fill(address);
    await input.press("Enter");
  };
  await sheet.write("1");
  await jump("A900");
  await expect(sheet.cell(899)).toBeInViewport();
  await sheet.write("=A1*3", 899);
  await jump("A1");
  await expect(sheet.cell()).toBeInViewport();
  await sheet.write("4");
  await expect(sheet.cell(899)).toHaveCount(0);
  const stats = page.getByLabel("选区统计").locator("strong");
  const selectColumn = () => page.locator(".ss-grid__colhead-cell[data-col='0']").click();
  await selectColumn();
  await expect(stats).toHaveText(["2", "16", "8", "12", "4"]);
  await sheet.write("6");
  await selectColumn();
  await sheet.cell().click();
  await expect(stats).toHaveText(["1", "6", "6", "6", "6"]);
  await selectColumn();
  await expect(stats).toHaveText(["2", "24", "12", "18", "6"]);
});

test("整列统计包含视口外的数组展开值", async ({ page, sheet }) => {
  await sheet.write("=SEQUENCE(100,1)");
  await expect(sheet.cell(1)).toHaveText("2");
  await expect(sheet.cell(99)).toHaveCount(0);
  await page.locator(".ss-grid__colhead-cell[data-col='0']").click();
  await expect(page.getByLabel("选区统计").locator("strong")).toHaveText(["100", "5,050", "50.5", "100", "1"]);
});

test("不连续区域不能只给末区设置筛选，复选框一次插入和撤销", async ({ page, sheet }) => {
  await sheet.write("保留", 1, 1);
  await selectBoth(page);
  const before = await sheet.read();
  await sheet.button("筛选").click();
  await expect(page.getByText("请选择一个连续区域进行筛选。")).toBeVisible();
  expect(await sheet.read()).toEqual(before);
  const saved = await sheet.commit(async () => {
    await sheet.button("快捷工具").click();
    await page.getByRole("menuitem", { name: "插入复选框", exact: true }).click();
  });
  expect(saved.cells.filter(c => c.attrs.widget === "checkbox").map(c => [c.row, c.column, c.value])).toEqual([
    [0, 0, false], [1, 0, false], [2, 3, false], [3, 3, false],
  ]);
  expect((await sheet.click("撤销")).cells).toEqual(before.sheet.cells);
});

test("企业名单整列统计只计入本人的数字，名单改派实时更新合计", async ({ request, browser, sheet }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "Requires distinct editor sessions");
  await sheet.write("数量");
  await sheet.write("7", 1);
  await sheet.write("42", 2);
  const url = api + sheet.id;
  const { revision } = await sheet.read();
  for (const user of ["writer", "second"]) {
    expect((await request.put(url + "/collaborators/" + user, { data: { role: "editor" } })).status()).toBe(204);
  }
  const assign = async (expectedVersion: number, first: string, second: string) => {
    const response = await request.patch(url + "/spreadsheet-protections", { data: {
      sheetId: "sheet-1", column: 0, enabled: true, wholeRow: true, publicHeader: true,
      expectedRevision: revision, expectedVersion,
      assignments: [{ row: 1, userId: first }, { row: 2, userId: second }],
    } });
    expect(response.status(), await response.text()).toBe(200);
  };
  await assign(0, "writer", "second");
  const writer = await browser.newPage(sheetSession("writer"));
  try {
    await writer.goto("/?doc=" + sheet.id);
    const col = writer.locator(".ss-grid__colhead-cell[data-col='0']");
    const stats = writer.getByLabel("选区统计").locator("strong");
    await expect(writer.locator('[data-cell="2:0"]')).toHaveAttribute("data-access", "hidden");
    await col.click();
    await expect(stats).toHaveText(["2", "7", "7", "7", "7"]);
    await assign(1, "second", "writer");
    await expect(writer.locator('[data-cell="1:0"]')).toHaveAttribute("data-access", "hidden");
    await expect(writer.locator('[data-cell="2:0"]')).toHaveText("42");
    await col.click();
    await expect(stats).toHaveText(["2", "42", "42", "42", "42"]);
  } finally {
    await writer.close();
  }
});
