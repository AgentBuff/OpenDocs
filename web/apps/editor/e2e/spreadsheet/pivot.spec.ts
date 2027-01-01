import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { pivotFixture as fixture } from "../support/pivotFixture.js";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SheetModel } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const api = "http://127.0.0.1:8788/api/artifacts";
const grid = (page: Page, key: string) => page.locator('[data-cell="' + key + '"]');
const panel = (page: Page) => page.getByRole("dialog", { name: "数据透视表" });
const mark = (area: string, ...labels: string[]) => labels.forEach(label => checkedControl("表格", area, label));
const guard = (area: string, ...labels: string[]) => labels.forEach(label => checkedGuard("表格", area, label));
const value = (sheet: SheetModel, row: number, col: number) => sheet.cells.find(c => c.row === row && c.column === col)?.value;

async function open(page: Page, tab = "插入") {
  await page.getByRole("tab", { name: tab, exact: true }).click();
  const bar = page.getByRole("toolbar", { name: tab, exact: true });
  if (tab === "开始") {
    await bar.getByRole("button", { name: "快捷工具", exact: true }).click();
    await page.getByRole("menuitem", { name: "数据透视表", exact: true }).click();
  } else await bar.getByRole("button", { name: tab === "常用工具" ? "数据透视表" : "透视表", exact: true }).click();
  await expect(panel(page).getByRole("table")).toBeVisible();
  return panel(page);
}

test("透视表源数据变更后重开，扩展范围、更新、撤销、重做和转换为普通区域", async ({ page, request }, info) => {
  const { snapshot, write, remove } = await fixture(request, page);
  try {
    const dialog = await open(page);
    await expect(dialog.getByLabel("数据范围", { exact: true })).toHaveValue("A1:D5");
    await expect(dialog.locator("tr").last()).toHaveText("总计300200500");
    await dialog.screenshot({ path: info.outputPath("pivot.png") });
    await dialog.getByText("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({ revision: 3, sheets: [{}, { name: "数据透视表", metadata: { pivots: [
      { source: { sheetId: "sheet-1", range: { endRow: 4 } }, fields: { aggregation: "sum", valueField: 3 } },
    ] } }] });
    const before = (await snapshot()).sheets[1];
    expect(value(before, 3, 3)).toBe(500);
    mark("插入", "透视表");
    mark("新表透视表", "生成到新工作表");
    await write(3, [{ row: 1, column: 3, value: 200 }]);
    await page.reload();
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "2:1").dblclick();
    await expect(page.locator(".ss-grid__editor")).toHaveCount(0);
    await expect(page.locator(".ss__formula-input")).toHaveJSProperty("readOnly", true);
    await page.getByRole("button", { name: "编辑透视表", exact: true }).click();
    await expect(dialog.locator("tr").last()).toHaveText("总计400200600");
    await dialog.getByText("取消").click();
    await expect(dialog).toHaveCount(0);
    expect((await snapshot()).revision).toBe(4);
    mark("透视表公式栏", "编辑透视表");
    mark("编辑透视表", "取消");
    await grid(page, "2:1").click({ button: "right" });
    await page.getByRole("menuitem", { name: "编辑或刷新透视表" }).click();
    await expect(dialog.locator("tr").last()).toHaveText("总计400200600");
    await dialog.getByLabel("数据范围", { exact: true }).fill("$A$1:$D$1201");
    await expect(dialog.locator("tr").last()).toHaveText("总计8002251025");
    await dialog.getByLabel("列字段", { exact: true }).selectOption("");
    await expect(dialog.locator("tr").last()).toHaveText("总计1025");
    await dialog.getByText("刷新并应用").click();
    await expect.poll(snapshot).toMatchObject({ revision: 5 });
    const after = (await snapshot()).sheets[1];
    expect(value(after, 4, 1)).toBe(1025);
    expect(after.cells).toHaveLength(10);
    expect(after.metadata.pivots![0].fields.columnField).toBeNull();
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await snapshot()).sheets[1]).toEqual(before);
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(async () => (await snapshot()).sheets[1]).toEqual(after);
    await grid(page, "0:0").click();
    await open(page, "数据");
    await expect(dialog.getByLabel("数据范围", { exact: true })).toHaveValue("A1:D1201");
    await dialog.getByText("转为普通区域").click();
    await expect.poll(snapshot).toMatchObject({ revision: 8 });
    const detached = (await snapshot()).sheets[1];
    expect(detached.metadata.pivots ?? []).toHaveLength(0);
    expect(detached.cells).toEqual(after.cells);
    mark("数据", "透视表");
    mark("透视表右键", "编辑或刷新透视表");
    mark("编辑透视表", "数据范围", "列字段", "刷新并应用", "转为普通区域");
  } finally { await remove(); }
});

test("当前表选择位置，交换行列，自定义名称和排序，空范围和覆盖均被阻止", async ({ page, request }) => {
  const { snapshot, remove } = await fixture(request, page);
  try {
    const dialog = await open(page, "开始");
    await dialog.getByLabel("插入位置").selectOption("current");
    const save = dialog.getByText("生成到当前表");
    const pos = dialog.getByLabel("起始单元格", { exact: true });
    await pos.fill("B2");
    await expect(dialog.getByRole("alert")).toContainText("不能重叠");
    await expect(save).toBeDisabled();
    await pos.fill("A6");
    await expect(dialog.getByRole("alert")).toContainText("已有内容");
    await pos.fill("XFE1");
    await expect(save).toBeDisabled();
    await dialog.getByLabel("选择起始单元格").click();
    await dialog.getByText("返回设置").click();
    await expect(pos).toHaveValue("XFE1");
    await dialog.getByLabel("选择起始单元格").click();
    await dialog.locator('[data-cell="1:5"]').click();
    await dialog.getByText("使用所选位置").click();
    await expect(pos).toHaveValue("F2");
    await dialog.getByLabel("数据范围", { exact: true }).fill("A1:D1");
    await expect(dialog.getByRole("alert")).toContainText("标题");
    await dialog.getByLabel("选择数据范围").click();
    await dialog.locator('[data-cell="0:0"]').click();
    await dialog.locator('[data-cell="5:3"]').click({ modifiers: ["Shift"] });
    await dialog.getByText("使用所选位置").click();
    await expect(dialog.getByLabel("数据范围", { exact: true })).toHaveValue("A1:D6");
    await expect(dialog.locator("tr").last()).toHaveText("总计300225525");
    await dialog.getByText("交换行列").click();
    await expect(dialog.getByLabel("行字段", { exact: true })).toHaveValue("1");
    await dialog.getByLabel("行字段排序").selectOption("ascending");
    await expect(dialog.locator("tr").nth(1)).toHaveText("A200025225");
    await dialog.getByLabel("列字段排序").selectOption("descending");
    await expect(dialog.locator("tr").nth(1)).toHaveText("A250200225");
    await dialog.getByText("自定义字段名称").click();
    await dialog.getByLabel("行名称").fill("机型");
    await dialog.getByLabel("列名称").fill("大区");
    await dialog.getByLabel("值名称").fill("销售额");
    await expect(dialog.locator("th").first()).toHaveText("机型 / 大区 · 求和(销售额)");
    await save.click();
    await expect.poll(snapshot).toMatchObject({ revision: 3, sheets: [{ metadata: { pivots: [
      { fields: { rowField: 1, columnField: 0, rowSort: "ascending", columnSort: "descending", valueLabel: "销售额" },
        output: { startRow: 1, startColumn: 5, endColumn: 9 } },
    ] } }] });
    const sheet = (await snapshot()).sheets[0];
    expect(value(sheet, 4, 9)).toBe(525);
    expect(value(sheet, 1, 3)).toBe(100);
    expect(value(sheet, 2, 6)).toBe(25);
    mark("开始 · 快捷工具", "数据透视表");
    mark("选取透视表区域", "返回设置", "使用所选位置");
    mark("创建透视表", "选择数据范围", "选择起始单元格", "插入位置", "起始单元格", "数据范围", "交换行列", "行字段排序", "列字段排序", "生成到当前表", "行名称", "列名称", "值名称");
  } finally { await remove(); }
});

test("拖入字段，筛选和五类汇总，取消与关闭不产生版本", async ({ page, request }) => {
  const { snapshot, remove } = await fixture(request, page);
  try {
    const dialog = await open(page, "常用工具");
    await dialog.getByLabel("值字段").selectOption("1");
    await dialog.getByLabel("汇总方式").selectOption("count");
    await expect(dialog.locator("tr").last()).toHaveText("总计314");
    await dialog.getByLabel("值字段").selectOption("3");
    await dialog.locator(".ss-pivot__chips span").filter({ hasText: "渠道" }).dragTo(dialog.locator(".ss-pivot__field").last());
    await expect(dialog.getByLabel("筛选字段")).toHaveValue("2");
    await dialog.getByLabel("筛选取值").selectOption({ label: "线上" });
    await expect(dialog.locator("tr").last()).toHaveText("总计33");
    for (const [key, total] of [["max", 150], ["min", 50], ["average", 100], ["sum", 300], ["count", 3]] as const) {
      await dialog.getByLabel("汇总方式").selectOption(key);
      await expect(dialog.locator("tr").last().locator("td").last()).toHaveText(String(total));
    }
    await dialog.getByLabel("筛选字段").selectOption("");
    await expect(dialog.locator("tr").last()).toHaveText("总计314");
    await dialog.getByLabel("行字段", { exact: true }).selectOption("2");
    await expect(dialog.locator("tr").nth(1)).toHaveText("线上303");
    await dialog.getByLabel("列字段", { exact: true }).selectOption("0");
    await expect(dialog.locator("tr").nth(1)).toHaveText("线上123");
    await dialog.getByText("取消").click();
    await expect(dialog).toHaveCount(0);
    await open(page);
    await dialog.getByLabel("关闭数据透视表").click();
    await expect(dialog).toHaveCount(0);
    expect((await snapshot()).revision).toBe(2);
    mark("常用工具", "数据透视表");
    mark("创建透视表", "行字段", "列字段", "值字段", "筛选字段", "筛选取值", "汇总方式", "关闭数据透视表");
    mark("新表透视表", "取消");
  } finally { await remove(); }
});

test("XLSX 严格重导保留透视表定义，重选工作表并修改汇总", async ({ page, request }, info) => {
  const { id, snapshot, remove } = await fixture(request, page);
  let imported: string | undefined;
  try {
    const dialog = await open(page);
    await dialog.getByText("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    const file = await request.get(api + "/" + id + "/export/xlsx");
    if (!file.ok()) throw new Error(await file.text());
    const buffer = await file.body();
    await (await import("node:fs/promises")).writeFile(info.outputPath("pivot.xlsx"), buffer);
    const result = await request.post(api + "/import", { multipart: { mode: "strict",
      file: { name: "销售.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer },
    } });
    expect(result.ok(), await result.text()).toBeTruthy();
    const data = await result.json();
    imported = data.id;
    expect(data.warnings).toEqual([]);
    await page.goto("/?doc=" + imported);
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "1:1").click();
    await open(page);
    await expect(dialog.getByLabel("来源工作表")).toHaveValue("sheet-1");
    await dialog.getByLabel("来源工作表").selectOption("sheet-2");
    await expect(dialog.getByRole("alert")).toContainText("不能重叠");
    await dialog.getByLabel("来源工作表").selectOption("sheet-1");
    await expect(dialog.getByRole("alert")).toHaveCount(0);
    await dialog.getByLabel("汇总方式").selectOption("average");
    await expect(dialog.locator("tr").last().locator("td").last()).toHaveText("125");
    await dialog.getByText("刷新并应用").click();
    const restored = async () => (await (await request.get(api + "/" + imported + "/snapshot")).json()).artifact.payload.data.sheets[1] as SheetModel;
    await expect.poll(async () => value(await restored(), 3, 3)).toBe(125);
    expect((await restored()).metadata.pivots![0].fields.aggregation).toBe("average");
    mark("编辑透视表", "来源工作表", "汇总方式");
  } finally {
    if (imported) await deleteFixture(request, { artifactId: imported, revision: 1 });
    await remove();
  }
});

test("透视结果内部禁止拆分和覆盖，边缘可整表位移，允许复制和建图", async ({ page, request }) => {
  const { snapshot, remove } = await fixture(request, page);
  try {
    const dialog = await open(page);
    await dialog.getByText("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({revision:3});
    await expect(page.locator(".ss__sheet-tab.is-active")).toHaveText(/数据透视表/);
    // Without data after the pivot, insertion below or to the right can be a no-op.
    await grid(page, "5:5").dblclick();
    const editor = page.locator("input.ss-grid__editor");
    await editor.fill("外围标记");
    await editor.press("Enter");
    await expect.poll(snapshot).toMatchObject({ revision: 4 });
    const original = await snapshot();
    const right = async (address: string) => {
      await grid(page,address).click({button:"right"});
      const menu = page.getByRole("menu",{name:"单元格菜单"});
      await expect(menu).toBeVisible();
      return (name:string) => menu.getByRole("menuitem",{ name,exact:true });
    };
    await page.evaluate(() => {
      let text="";
      Object.defineProperty(navigator,"clipboard",{ configurable:true,value:{
        writeText:async (next:string)=>{text=next;},readText:async()=>text,
      }});
    });
    await expect(grid(page,"1:1")).toHaveText("100");
    const copied = String(value(original.sheets[1],1,1));
    await (await right("1:1"))("复制").click();
    await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe(copied);
    mark("透视表右键","复制");
    const menu = await right("1:1");
    const disabled = ["剪切","粘贴","仅粘贴数值","仅粘贴格式","转置粘贴","清除内容","清除格式","插入单元格","删除单元格",
      "在上方插入行","在下方插入行","删除行","在左侧插入列","在右侧插入列","删除列","插入/切换复选框","合并相同单元格","升序排序","降序排序"];
    for (const name of disabled) {
      await expect(menu(name)).toBeDisabled();
      await menu(name).evaluate(node => (node as HTMLButtonElement).click());
      await expect(menu(name)).toBeVisible();
    }
    await menu("插入").click();
    await expect(page.getByRole("menu",{name:"插入"}).getByRole("menuitem",{name:"单元格图片"})).toBeDisabled();
    await page.keyboard.press("Escape");
    await grid(page,"1:1").click();
    await page.keyboard.press("Delete");
    expect(await snapshot()).toEqual(original);
    mark("透视表右键","插入");
    guard("透视表右键",...disabled);
    const edges = [
      ["在上方插入行", "0:0", 1, 0],
      ["在左侧插入列", "0:0", 0, 1],
      ["在下方插入行", "3:3", 0, 0],
      ["在右侧插入列", "3:3", 0, 0],
    ] as const;
    for (const [i, [label, address, startRow, startColumn]] of edges.entries()) {
      const operation = (await right(address))(label);
      await expect(operation).toBeEnabled();
      await operation.click();
      await expect.poll(snapshot).toMatchObject({revision:5+i*2});
      const moved = (await snapshot()).sheets[1];
      expect(moved.metadata.pivots![0].output).toEqual({ startRow, startColumn, endRow: startRow + 3, endColumn: startColumn + 3 });
      expect(value(moved, startRow + 3, startColumn + 3)).toBe(500);
      const rowInsertion = label.endsWith("行");
      expect(value(moved, rowInsertion ? 6 : 5, rowInsertion ? 5 : 6)).toBe("外围标记");
      expect(value(moved, 5, 5)).toBeUndefined();
      await page.getByTitle("撤销",{exact:true}).click();
      await expect.poll(snapshot).toMatchObject({revision:6+i*2,sheets:original.sheets});
      mark("透视表右键",label);
    }
    await (await right("2:1"))("创建图表").click();
    await expect.poll(snapshot).toMatchObject({revision: 5 + edges.length * 2});
    const chartSheet = (await snapshot()).sheets[1];
    expect(chartSheet.metadata.charts).toHaveLength(1);
    expect(chartSheet.metadata.pivots).toEqual(original.sheets[1].metadata.pivots);
    expect(chartSheet.cells).toEqual(original.sheets[1].cells);
    mark("透视表右键","创建图表");
  } finally {await remove();}
});

test("编辑透视表时重选范围、移动输出、切换字段并保存筛选与排序", async ({ page, request }) => {
  const { snapshot, remove } = await fixture(request, page);
  try {
    const dialog = await open(page);
    await dialog.getByLabel("插入位置").selectOption("current");
    await dialog.getByText("取消",{exact:true}).click();
    await expect(dialog).toHaveCount(0);
    expect((await snapshot()).revision).toBe(2);
    mark("创建透视表","取消");
    await open(page);
    await dialog.getByText("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({revision:3});
    await grid(page,"1:1").click();
    const edit = page.getByRole("button",{name:"编辑透视表",exact:true});
    await edit.click();
    const placement = dialog.getByLabel("插入位置");
    await expect(placement).toBeDisabled();
    await placement.evaluate(node => (node as HTMLElement).click());
    await expect(placement).toHaveValue("current");
    await dialog.getByLabel("起始单元格",{exact:true}).fill("G9");
    await dialog.getByLabel("关闭数据透视表").click();
    await expect(dialog).toHaveCount(0);
    await edit.click();
    const position=dialog.getByLabel("起始单元格",{exact:true});
    await expect(position).toHaveValue("A1");
    expect((await snapshot()).revision).toBe(3);
    mark("编辑透视表","关闭数据透视表");
    guard("编辑透视表","插入位置");
    await dialog.getByLabel("选择数据范围").click();
    await dialog.locator('[data-cell="0:0"]').click();
    await dialog.locator('[data-cell="5:3"]').click({modifiers:["Shift"]});
    await dialog.getByText("使用所选位置").click();
    await expect(dialog.locator("tr").last()).toHaveText("总计300225525");
    await dialog.getByLabel("选择起始单元格").click();
    await dialog.locator('[data-cell="1:5"]').click();
    await dialog.getByText("使用所选位置").click();
    await expect(position).toHaveValue("F2");
    await position.fill("G3");
    await dialog.getByText("交换行列").click();
    const field = (name:string) => dialog.getByLabel(name,{exact:true});
    await expect(field("行字段")).toHaveValue("1");
    await expect(field("列字段")).toHaveValue("0");
    await field("行字段").selectOption("2");
    await expect(dialog.locator("tr").nth(1)).toContainText("线上");
    await field("值字段").selectOption("1");
    await field("汇总方式").selectOption("count");
    await expect(dialog.locator("tr").last().locator("td").last()).toHaveText("5");
    await field("值字段").selectOption("3");
    await field("汇总方式").selectOption("sum");
    await field("行字段排序").selectOption("ascending");
    await field("列字段排序").selectOption("descending");
    await field("筛选字段").selectOption("1");
    await field("筛选取值").selectOption({label:"B"});
    await expect(dialog.locator("tr").last().locator("td").last()).toHaveText("300");
    await dialog.getByText("刷新并应用").click();
    await expect.poll(snapshot).toMatchObject({revision:4,sheets:[{},{metadata:{pivots:[{
      source:{range:{endRow:5}},output:{startRow:2,startColumn:6},fields:{
        rowField:2,columnField:0,valueField:3,rowSort:"ascending",columnSort:"descending",filterField:1,filterValue:"B"
      },
    }]}}]});
    const updated=(await snapshot()).sheets[1];
    expect(value(updated,0,0)).toBeUndefined();
    expect(value(updated,4,9)).toBe(300);
    mark("编辑透视表","选择数据范围","起始单元格","选择起始单元格","交换行列","行字段","行字段排序","列字段排序","值字段","筛选字段","筛选取值");
    await grid(page,"0:0").click();
    await grid(page,"4:3").click({modifiers:["Shift"]});
    await page.getByRole("tab",{name:"插入",exact:true}).click();
    await page.getByRole("toolbar",{name:"插入",exact:true}).getByRole("button",{name:"透视表",exact:true}).click();
    await field("来源工作表").selectOption("sheet-1");
    await expect(dialog.locator("tr").last()).toHaveText("总计300200500");
    await dialog.getByText("取消",{exact:true}).click();
    expect((await snapshot()).revision).toBe(4);
    mark("创建透视表","来源工作表");
  } finally {await remove();}
});

test("隐藏来源后协作者看不到跨表汇总，解除后可重新编辑透视表", async ({ page, request, browser, baseURL }, info) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const { id, snapshot, remove } = await fixture(request, page);
  const url = api + "/" + id;
  const headers = sheetHeaders("pivot-writer");
  const writer = await browser.newPage({ baseURL, ...sheetSession("pivot-writer") });
  const protect = async (expectedVersion: number, rules: object[]) => {
    const response = await request.put(url + "/spreadsheet-protections", { data: { expectedVersion, expectedRevision: 3, rules } });
    expect(response.ok(), await response.text()).toBeTruthy();
  };
  try {
    await (await open(page)).getByText("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    const original = await snapshot();
    const target = original.sheets[1];
    const pivot = target.metadata.pivots![0];
    expect(value(target, 3, 3)).toBe(500);
    expect((await request.put(url + "/collaborators/pivot-writer", { data: { role: "editor" } })).ok()).toBeTruthy();
    await protect(0, [{ sheetId: pivot.source.sheetId, range: { startRow: 1, endRow: 1, startColumn: 3, endColumn: 3 }, defaultAccess: "hidden", members: {} }]);
    const response = await request.get(url + "/snapshot", { headers });
    expect(response.ok()).toBeTruthy();
    const sheets = (await response.json()).artifact.payload.data.sheets as SheetModel[];
    expect(value(sheets[0], 1, 3)).toBeUndefined();
    expect(value(sheets[0], 2, 3)).toBe(200);
    expect(sheets[1].metadata.pivots ?? []).toEqual([]);
    expect(sheets[1].cells).toEqual([]);
    const { unzipSync, strFromU8 } = await import("fflate");
    const ownerBook = await request.get(url + "/export/xlsx");
    expect(ownerBook.ok()).toBeTruthy();
    expect(unzipSync(await ownerBook.body())["xl/pivotCache/pivotCacheRecords1.xml"]).toBeDefined();
    for (const suffix of ["", "?valuesOnly=true"]) {
      const restricted = await request.get(url + "/export/xlsx" + suffix, { headers });
      expect(restricted.ok()).toBeTruthy();
      const parts = unzipSync(await restricted.body());
      expect(Object.keys(parts).filter(p => p.startsWith("xl/pivot"))).toEqual([]);
      const xml = Object.values(parts).map(bytes => strFromU8(bytes)).join("\n");
      expect(xml).not.toMatch(/pivotCache|pivotTable|ab:pivots/);
      expect(strFromU8(parts["xl/worksheets/sheet1.xml"])).not.toContain('r="D2"');
      expect(strFromU8(parts["xl/worksheets/sheet2.xml"])).not.toContain('r="D4"');
    }
    await writer.goto("/?doc=" + id + "&shared=1");
    await expect(grid(writer, "1:3")).toHaveAttribute("data-access", "hidden");
    await writer.locator(".ss__sheet-tab").last().click();
    await expect(grid(writer, "3:3")).toHaveAttribute("data-access", "hidden");
    await expect(grid(writer, "3:3")).not.toContainText("500");
    for (const tab of ["插入", "数据", "常用工具"]) {
      const label = tab === "常用工具" ? "数据透视表" : "透视表";
      await writer.getByRole("tab", { name: tab, exact: true }).click();
      const button = writer.getByRole("toolbar", { name: tab, exact: true }).getByRole("button", { name: label, exact: true });
      await expect(button).toBeDisabled();
      await button.evaluate(element => (element as HTMLElement).click());
      await expect(panel(writer)).toHaveCount(0);
      guard(tab, label);
    }
    await info.attach("pivot-protected.png", { body: await writer.screenshot({ animations: "disabled" }), contentType: "image/png" });
    for (const payload of [
      { type: "upsertPivot", sheetId: target.id, pivotId: pivot.id, source: pivot.source, fields: pivot.fields, row: 0, column: 0 },
      { type: "detachPivot", sheetId: target.id, pivotId: pivot.id },
    ]) {
      const transactionId = crypto.randomUUID();
      const result = await request.post(url + "/transactions", {
        headers: { ...headers, "if-match": '"3"', "x-transaction-id": transactionId },
        data: { protocolVersion: 1, artifactId: id, baseRevision: 3, actorId: "pivot-writer", origin: "local", transactionId,
          intentId: crypto.randomUUID(), commands: [{ commandId: crypto.randomUUID(), typeId: "spreadsheet." + payload.type, payload }] },
      });
      expect(result.status(), await result.text()).toBe(403);
      expect(await snapshot()).toEqual(original);
    }
    // Whole-sheet rules have no explicit range but still affect other worksheets.
    await protect(1, [{ sheetId: pivot.source.sheetId, range: null, defaultAccess: "hidden", members: {} }]);
    const effective = await request.get(url + "/spreadsheet-protections", { headers });
    expect(effective.ok()).toBeTruthy();
    expect((await effective.json()).rules).toEqual(expect.arrayContaining([
      expect.objectContaining({ sheetId: target.id, range: pivot.output, defaultAccess: "hidden" }),
    ]));
    await protect(2, []);
    await writer.reload();
    await writer.locator(".ss__sheet-tab").last().click();
    await expect(grid(writer, "3:3")).toHaveText("500");
    await grid(writer, "3:3").click();
    await writer.getByRole("button", { name: "编辑透视表", exact: true }).click();
    await expect(panel(writer).getByRole("button", { name: "刷新并应用" })).toBeEnabled();
    await panel(writer).getByLabel("关闭数据透视表").click();
    for (const tab of ["插入", "数据", "常用工具"]) {
      const dialog = await open(writer, tab);
      await expect(dialog.getByLabel("数据范围", { exact: true })).toHaveValue("A1:D5");
      await expect(dialog.locator("tr").last()).toHaveText("总计300200500");
      await dialog.getByLabel("关闭数据透视表").click();
      await expect(dialog).toHaveCount(0);
      mark(tab, tab === "常用工具" ? "数据透视表" : "透视表");
    }
    expect(await snapshot()).toEqual(original);
  } finally {
    await writer.close();
    await remove();
  }
});

async function changeSalesAmount(request: APIRequestContext, id: string, sheetId: string) {
  const url = api + "/" + id;
  const transactionId = crypto.randomUUID();
  const changed = await request.post(url + "/transactions", {
    headers: { "if-match": '"1"', "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: 1, actorId: "pivot-test", origin: "local", transactionId,
      intentId: crypto.randomUUID(), commands: [{commandId:crypto.randomUUID(), typeId:"spreadsheet.setCell",
        payload:{ type:"setCell",sheetId,row:1,column:3,value:200,attrs:{} }}] },
  });
  expect(changed.ok(), await changed.text()).toBeTruthy();
}

test("多层行列、并排指标和逐层排序经过 XLSX 严格重导后仍可编辑和缩减", async ({ page, request }, info) => {
  const { id, write, snapshot, remove } = await fixture(request, page);
  let imported: string | undefined;
  try {
    await write(2, ["季度", "Q1", "Q1", "Q1", "Q2"].map((value, row) => ({ row, column: 4, value })));
    await page.reload();
    await grid(page, "0:0").click();
    await grid(page, "4:4").click({ modifiers: ["Shift"] });
    const dialog = await open(page);
    const button = (name: string) => dialog.getByRole("button", { name, exact: true });
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    const last = dialog.locator("tbody tr").last().locator("td");
    const headers = dialog.locator("thead tr");
    const types = ["行分组", "列分组", "汇总指标"];
    for (const name of types) await button("添加" + name).click();
    await expect(field("行分组 2字段")).toHaveValue("2");
    await expect(field("列分组 2字段")).toHaveValue("4");
    await expect(field("汇总指标 2方式")).toHaveValue("count");
    await expect(last.last()).toHaveText("4");
    mark("创建透视表", ...types.map(name => "添加" + name));

    // An invalid combination must not leave the previous preview actionable.
    await field("行分组 2字段").selectOption("0");
    await expect(dialog.getByRole("alert")).toContainText("重复");
    await expect(button("生成到新工作表")).toBeDisabled();
    await field("行分组 2字段").selectOption("2");
    await field("列分组 2字段").selectOption("2");
    await expect(headers.nth(1)).toContainText("线上");
    await dialog.locator(".ss-pivot__chips span").filter({ hasText: "季度" }).dragTo(dialog.getByRole("group", { name: "列分组 2", exact: true }));
    await expect(field("列分组 2字段")).toHaveValue("4");
    await field("汇总指标 2字段").selectOption("1");
    await expect(headers.last()).toContainText("计数(产品)");
    await field("汇总指标 2字段").selectOption("3");
    await field("汇总指标 2方式").selectOption("sum");
    await expect(dialog.getByRole("alert")).toContainText("重复");
    await expect(button("生成到新工作表")).toBeDisabled();
    await field("汇总指标 2方式").selectOption("average");
    await field("行分组 2排序").selectOption("descending");
    await field("列分组 2排序").selectOption("descending");
    await field("行分组 2名称").fill("销售渠道");
    await field("列分组 2名称").fill("销售季度");
    await field("汇总指标 2名称").fill("订单额");
    await expect(headers.last()).toContainText("平均值(订单额)");
    await expect(headers.nth(1)).toContainText("销售季度");
    await expect(headers.first().getByText("B", { exact: true })).toHaveAttribute("colspan", "4");
    await expect(headers.first().getByText("总计", { exact: true })).toHaveAttribute("rowspan", "2");
    await expect(headers.nth(1).locator("th")).toHaveText(["销售季度", "Q2", "Q1", "Q1"]);
    await expect(dialog.locator("tbody tr").first().locator("td").nth(1)).toHaveText("门店");
    const totals = ["总计", "", "50", "50", "250", "125", "200", "200", "500", "125"];
    await expect(last).toHaveText(totals);
    for (const [index, name] of types.entries()) {
      const main = ["行字段", "列字段", "汇总方式"][index];
      const promote = button("上移" + name + " 2");
      await promote.click();
      await expect(field(main)).toHaveValue(["2", "4", "average"][index]);
      await promote.click();
      await expect(field(main)).toHaveValue(["0", "1", "sum"][index]);
      mark("透视表多字段", "上移" + name + " 2");
    }
    await button("交换行列").click();
    await expect(field("行分组 2名称")).toHaveValue("销售季度");
    await expect(field("列分组 2名称")).toHaveValue("销售渠道");
    await button("交换行列").click();
    await expect(last).toHaveText(totals);
    await expect(button("生成到新工作表")).toBeEnabled();
    await info.attach("pivot-nested.png", { body: await dialog.screenshot({ animations: "disabled" }), contentType: "image/png" });
    await button("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({ revision: 4 });
    const target = (await snapshot()).sheets[1];
    const pivot = target.metadata.pivots![0];
    expect(pivot.fields).toMatchObject({
      rowLevels: [{ field: 2, sort: "descending", label: "销售渠道" }],
      columnLevels: [{ field: 4, sort: "descending", label: "销售季度" }],
      additionalValues: [{ field: 3, aggregation: "average", label: "订单额" }],
    });
    expect(pivot.output).toEqual({ startRow: 0, endRow: 6, startColumn: 0, endColumn: 9 });
    expect(value(target, 6, 9)).toBe(125);
    for (const name of types) mark("透视表多字段", name + " 2字段", name + " 2名称", name + (name === "汇总指标" ? " 2方式" : " 2排序"));
    const file = await request.get(api + "/" + id + "/export/xlsx");
    expect(file.ok()).toBeTruthy();
    const buffer = await file.body();
    await info.attach("pivot-nested.xlsx", { body: buffer, contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const fs = await import("node:fs/promises");
    await fs.writeFile(info.outputPath("browser-nested.xlsx"), buffer);
    const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
    const parts = unzipSync(buffer);
    const xml = strFromU8(parts["xl/pivotTables/pivotTable1.xml"]);
    expect(xml).toContain('<rowFields count="2"><field x="0"/><field x="2"/></rowFields>');
    expect(xml).toContain('<colFields count="3"><field x="1"/><field x="4"/><field x="-2"/></colFields>');
    const sheet = "xl/worksheets/sheet2.xml";
    parts[sheet] = strToU8(strFromU8(parts[sheet]).replace(/<extLst>.*<\/extLst>/s, ""));
    const copies = [Buffer.from(zipSync(parts)) as Buffer];
    if (process.env.OO_PIVOT_NESTED_RESAVED) copies.push(await fs.readFile(process.env.OO_PIVOT_NESTED_RESAVED));
    for (const copy of copies) {
      const response = await request.post(api + "/import", { multipart: { mode: "audit",
        file: { name: "多层原生.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: copy },
      } });
      expect(response.ok(), await response.text()).toBeTruthy();
      const native = await response.json();
      try {
        expect(native.warnings).toContainEqual(expect.stringContaining("已恢复原生透视表"));
        const sheets = async () => (await (await request.get(api + "/" + native.id + "/snapshot")).json()).artifact.payload.data.sheets as SheetModel[];
        const original = await sheets();
        expect(original[1].metadata.pivots![0]).toMatchObject({ fields: pivot.fields, output: pivot.output });
        await changeSalesAmount(request, native.id, original[0].id);
        await page.goto("/?doc=" + native.id);
        await page.locator(".ss__sheet-tab").last().click();
        await grid(page, "6:9").click();
        await page.getByRole("button", { name: "编辑透视表", exact: true }).click();
        await expect(field("汇总指标 2名称")).toHaveValue("订单额");
        await button("刷新并应用").click();
        await expect.poll(async () => value((await sheets())[1], 6, 8)).toBe(600);
        await page.reload();
        await page.locator(".ss__sheet-tab").last().click();
        await expect(grid(page, "6:9")).toHaveText("150");
      } finally { await deleteFixture(request, { artifactId: native.id, revision: 1 }); }
    }
    const result = await request.post(api + "/import", { multipart: { mode: "strict",
      file: { name: "季度多指标.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer },
    } });
    expect(result.ok(), await result.text()).toBeTruthy();
    const data = await result.json();
    imported = data.id;
    expect(data.warnings).toEqual([]);
    const restored = async () => (await (await request.get(api + "/" + imported + "/snapshot")).json()).artifact.payload.data.sheets[1] as SheetModel;
    expect((await restored()).metadata.pivots![0].fields).toEqual(pivot.fields);
    await page.goto("/?doc=" + imported);
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "6:9").click();
    await page.getByRole("button", { name: "编辑透视表", exact: true }).click();
    await expect(last).toHaveText(totals);
    for (const name of types) {
      const remove = button("移除" + name + " 2");
      await remove.click();
      await expect(remove).toHaveCount(0);
      mark("透视表多字段", "移除" + name + " 2");
    }
    await expect(last).toHaveText(["总计", "300", "200", "500"]);
    for (const name of types) {
      await button("添加" + name).click();
      await expect(button("移除" + name + " 2")).toBeVisible();
      await expect(button("刷新并应用")).toBeEnabled();
      await button("移除" + name + " 2").click();
      await expect(last).toHaveText(["总计", "300", "200", "500"]);
      mark("编辑透视表", "添加" + name);
    }
    await button("刷新并应用").click();
    await expect.poll(async () => (await restored()).cells.length).toBe(16);
    expect(value(await restored(), 6, 9)).toBeUndefined();
    expect(value(await restored(), 3, 3)).toBe(500);
  } finally {
    if (imported) await deleteFixture(request, { artifactId: imported, revision: 1 });
    await remove();
  }
});

test("多选跨页保留勾选，清空和取消不改预览，空白值与新增值分别处理", async ({ page, request }, info) => {
  const { remove, snapshot } = await fixture(request, page, 83);
  const area = "透视表多选筛选";
  try {
    const dialog = await open(page);
    const multi = dialog.getByRole("button", { name: "多选筛选值" });
    const options = page.getByRole("dialog", { name: "多选筛选值" });
    const button = (name: string) => options.getByRole("button", { name, exact: true });
    const checkbox = (name: string) => options.getByRole("checkbox", { name: "选择取值 " + name, exact: true });
    const search = options.getByLabel("搜索筛选值");
    await dialog.getByLabel("数据范围", { exact: true }).fill("A1:D1201");
    await dialog.getByLabel("筛选字段", { exact: true }).selectOption("2");
    await expect(dialog.getByText("89 条记录 · 4 个字段")).toBeVisible();
    await multi.click();
    await expect(options).toContainText("已选 86 项");
    mark("创建透视表", "多选筛选值");
    await expect(button("上一页")).toBeDisabled();
    await button("上一页").evaluate(el => (el as HTMLElement).click());
    await expect(checkbox("线上")).toBeVisible();
    guard(area, "上一页");
    await button("清空勾选").click();
    await expect(options).toContainText("已选 0 项");
    await expect(button("应用筛选")).toBeDisabled();
    await button("应用筛选").evaluate(el => (el as HTMLElement).click());
    await expect(options).toBeVisible();
    guard(area, "应用筛选");
    await checkbox("线上").check();
    await button("下一页").click();
    await expect(checkbox("渠道-83")).toBeVisible();
    await expect(button("下一页")).toBeDisabled();
    await button("下一页").evaluate(el => (el as HTMLElement).click());
    await expect(options).toContainText("2 / 2");
    guard(area, "下一页");
    await checkbox("渠道-83").check();
    await button("上一页").click();
    await expect(checkbox("线上")).toBeChecked();
    await expect(options).toContainText("已选 2 项");
    mark(area, "上一页", "下一页", "清空勾选", "勾选筛选项");
    await search.fill("找不到");
    await expect(options).toContainText("没有匹配的取值");
    await expect(button("勾选搜索结果")).toBeDisabled();
    await button("勾选搜索结果").evaluate(el => (el as HTMLElement).click());
    await expect(options).toContainText("已选 2 项");
    guard(area, "勾选搜索结果");
    await search.fill("空白");
    await expect(options.getByRole("checkbox")).toHaveCount(1);
    await button("勾选搜索结果").click();
    await expect(checkbox("（空白）")).toBeChecked();
    await expect(options).toContainText("已选 3 项");
    mark(area, "搜索筛选值", "勾选搜索结果");
    await button("应用筛选").click();
    await expect(dialog).toContainText("筛选后 5 / 89");
    await expect(dialog.locator("tbody tr").last().locator("td").last()).toHaveText("500");
    mark(area, "应用筛选");
    await multi.click();
    await button("清空勾选").click();
    await checkbox("门店").check();
    await button("取消多选").click();
    await expect(dialog).toContainText("筛选后 5 / 89");
    await multi.click();
    await expect(checkbox("线上")).toBeChecked();
    await expect(checkbox("门店")).not.toBeChecked();
    await expect(options).toContainText("已选 3 项");
    await info.attach("pivot-filter.png", { body: await options.screenshot({ animations: "disabled" }), contentType: "image/png" });
    await page.keyboard.press("Escape");
    await expect(options).toHaveCount(0);
    await expect(dialog).toBeVisible();
    mark(area, "取消多选");
    await dialog.getByLabel("筛选取值", { exact: true }).selectOption("");
    await expect(dialog.locator("tr").last().locator("td").last()).toHaveText("725");
    await dialog.getByRole("button", { name: "取消", exact: true }).click();
    expect((await snapshot()).revision).toBe(2);
  } finally { await remove(); }
});

test("行列小计交叉、两种汇总和筛选集合经过严格重导后可刷新及撤销", async ({ page, request }, info) => {
  const { id, write, snapshot, remove } = await fixture(request, page);
  let imported: string | undefined;
  try {
    await write(2, [
      ...["季度", "Q1", "Q1", "Q2", "Q1", "Q3"].map((value, row) => ({ row, column: 4, value })),
      ...["门店", "华东店", "华北店", "华东店", "华北店", "临时店"].map((value, row) => ({ row, column: 5, value })),
    ]);
    await page.reload();
    await grid(page, "0:0").click();
    await grid(page, "5:5").click({ modifiers: ["Shift"] });
    const dialog = await open(page);
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    const button = (name: string) => dialog.getByRole("button", { name, exact: true });
    const options = page.getByRole("dialog", { name: "多选筛选值" });
    await button("添加行分组").click();
    await button("添加列分组").click();
    await button("添加汇总指标").click();
    await field("汇总指标 2方式").selectOption("average");
    await field("显示行小计").check();
    await button("交换行列").click();
    await expect(field("显示行小计")).not.toBeChecked();
    await expect(field("显示列小计")).toBeChecked();
    await button("交换行列").click();
    await field("显示列小计").check();
    await field("筛选字段").selectOption("5");
    await button("多选筛选值").click();
    await options.getByRole("button", { name: "清空勾选" }).click();
    await options.getByLabel("搜索筛选值").fill("华");
    await options.getByRole("button", { name: "勾选搜索结果" }).click();
    await options.getByRole("button", { name: "应用筛选" }).click();
    await expect(dialog).toContainText("筛选后 4 / 5");
    await expect(dialog.locator("tbody tr.is-subtotal")).toHaveCount(2);
    await expect(dialog.locator("tbody tr").last().locator("td.is-subtotal")).toHaveText(["300", "100", "200", "200"]);
    await expect(dialog.locator("tbody tr.is-subtotal").first().locator("td.is-total")).toHaveText(["300", "150"]);
    await expect(dialog.locator("tbody tr").last().locator("td.is-total")).toHaveText(["500", "125"]);
    await expect(dialog).toContainText("A1:N9");
    await expect(dialog.getByText("实时预览")).toBeInViewport();
    await dialog.locator(".ss-pivot__config").evaluate(el => { el.scrollTop = 0; });
    await info.attach("pivot-subtotals.png", { body: await dialog.screenshot({ animations: "disabled" }), contentType: "image/png" });
    await button("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({ revision: 4 });
    const target = (await snapshot()).sheets[1];
    const pivot = target.metadata.pivots![0];
    expect(pivot.fields).toMatchObject({ rowSubtotals: true, columnSubtotals: true,
      filterField: 5, filterValue: "华东店", additionalFilterValues: ["华北店"] });
    expect(target.cells).toHaveLength(126);
    expect(value(target, 5, 6)).toBe(100);
    expect(value(target, 8, 13)).toBe(125);
    mark("透视表多字段", "显示行小计", "显示列小计");
    const file = await request.get(api + "/" + id + "/export/xlsx");
    expect(file.ok()).toBeTruthy();
    const buffer = await file.body();
    const mimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    await info.attach("pivot-subtotals.xlsx", { body: buffer, contentType: mimeType });
    const result = await request.post(api + "/import", { multipart: { mode: "strict",
      file: { name: "门店小计.xlsx", mimeType, buffer } } });
    expect(result.ok(), await result.text()).toBeTruthy();
    const data = await result.json();
    imported = data.id;
    expect(data.warnings).toEqual([]);
    const restored = async () => (await (await request.get(api + "/" + imported + "/snapshot")).json()).artifact.payload.data.sheets[1] as SheetModel;
    expect((await restored()).metadata.pivots![0].fields).toEqual(pivot.fields);
    const quickFilter = grid(page, "0:0").getByRole("button", { name: "筛选透视表", exact: true });
    await grid(page, "10:4").click();
    await quickFilter.click();
    await expect(options.getByLabel("选择取值 华北店")).toBeChecked();
    await options.getByLabel("选择取值 华北店").uncheck();
    await options.getByRole("button", { name: "取消多选" }).click();
    await expect(dialog).toHaveCount(0);
    expect((await snapshot()).revision).toBe(4);
    await write(4, [1, 3].map(row => ({ row, column: 5, value: "新店" })));
    await page.reload();
    await page.locator(".ss__sheet-tab").last().click();
    await quickFilter.focus();
    await page.keyboard.press("Enter");
    await expect(options.getByLabel("选择取值 华东店")).toBeChecked();
    await expect(options.locator("label").filter({ hasText: "华东店" })).toContainText("来源中已不存在");
    await expect(options.getByLabel("选择取值 新店")).not.toBeChecked();
    await options.getByRole("button", { name: "应用筛选" }).click();
    await expect(dialog).toContainText("筛选后 2 / 5");
    await expect(dialog.locator("tbody tr").last().locator("td.is-total")).toHaveText(["250", "125"]);
    await button("刷新并应用").click();
    await expect.poll(snapshot).toMatchObject({ revision: 6 });
    const filtered = (await snapshot()).sheets[1];
    const { endRow, endColumn } = filtered.metadata.pivots![0].output;
    expect(value(filtered, endRow, endColumn - 1)).toBe(250);
    expect(value(filtered, endRow, endColumn)).toBe(125);
    await expect(quickFilter).toBeEnabled();
    await info.attach("pivot-corner.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
    await quickFilter.click();
    await options.getByLabel("选择取值 华东店").uncheck();
    await options.getByLabel("选择取值 新店").check();
    await options.getByRole("button", { name: "应用筛选" }).click();
    await expect(dialog).toContainText("筛选后 4 / 5");
    await button("刷新并应用").click();
    await expect.poll(snapshot).toMatchObject({ revision: 7 });
    const refreshed = (await snapshot()).sheets[1];
    expect(refreshed.metadata.pivots![0].fields).toMatchObject({ filterValue: "华北店", additionalFilterValues: ["新店"] });
    expect(value(refreshed, 8, 12)).toBe(500);
    mark("透视表结果区", "筛选透视表");
    await page.goto("/?doc=" + imported);
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "5:6").click();
    await page.getByRole("button", { name: "编辑透视表", exact: true }).click();
    await expect(field("显示行小计")).toBeChecked();
    await expect(field("显示列小计")).toBeChecked();
    await button("多选筛选值").click();
    await expect(options.getByLabel("选择取值 华北店")).toBeChecked();
    await expect(options.getByLabel("选择取值 临时店")).not.toBeChecked();
    await options.getByRole("button", { name: "取消多选" }).click();
    mark("编辑透视表", "多选筛选值");
    await button("移除行分组 2").click();
    await expect(field("显示行小计")).toHaveCount(0);
    await field("显示列小计").uncheck();
    await expect(dialog).toContainText("A1:I6");
    await button("刷新并应用").click();
    await expect.poll(async () => (await restored()).cells.length).toBe(54);
    expect(value(await restored(), 8, 13)).toBeUndefined();
    await expect(page.locator(".ss-grid__viewport")).toBeFocused();
    await expect(page.getByRole("button", { name: "撤销", exact: true })).toBeEnabled();
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(async () => (await restored()).cells.length).toBe(126);
    expect((await restored()).metadata.pivots![0].fields).toEqual(pivot.fields);
  } finally {
    if (imported) await deleteFixture(request, { artifactId: imported, revision: 1 });
    await remove();
  }
});

test("三级行列独立小计跟随字段上移、交换、XLSX 重导和撤销", async ({ page, request }) => {
  const { id, snapshot, remove } = await fixture(request, page);
  let imported: string | undefined;
  try {
    const dialog = await open(page);
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    const click = (name: string) => dialog.getByRole("button", { name, exact: true }).click();
    for (const axis of ["行", "列"]) {
      await click("添加" + axis + "分组");
      await click("添加" + axis + "分组");
      await field(axis + "分组 2字段").selectOption("2");
      await field(axis + "分组 3字段").selectOption(axis === "行" ? "1" : "0");
      await field("显示" + axis + "小计").check();
    }
    await field("行小计 2 渠道").uncheck();
    await field("列小计 1 产品").uncheck();
    await expect(field("显示行小计")).toHaveJSProperty("indeterminate", true);
    await click("上移行分组 2");
    await expect(field("行小计 1 渠道")).not.toBeChecked();
    await expect(field("行小计 2 地区")).toBeChecked();
    await click("上移行分组 2");
    await click("交换行列");
    await expect(field("行小计 1 产品")).not.toBeChecked();
    await expect(field("列小计 2 渠道")).not.toBeChecked();
    await click("交换行列");
    await expect(dialog.locator("tbody tr.is-subtotal td.is-total")).toHaveText(["300", "200"]);
    await expect(dialog.locator("tbody tr").last().locator("td.is-subtotal")).toHaveText(["300", "200"]);
    await expect(dialog).toContainText("A1:I9");
    await click("生成到新工作表");
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    const sheet = (await snapshot()).sheets[1];
    const fields = sheet.metadata.pivots![0].fields;
    expect(fields).toMatchObject({ hiddenRowSubtotals: [1], hiddenColumnSubtotals: [0] });
    expect(value(sheet, 8, 8)).toBe(500);
    const file = await request.get(api + "/" + id + "/export/xlsx");
    expect(file.ok()).toBeTruthy();
    const result = await request.post(api + "/import", { multipart: { mode: "strict",
      file: { name: "逐层小计.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: await file.body() } } });
    expect(result.ok(), await result.text()).toBeTruthy();
    const data = await result.json();
    imported = data.id;
    expect(data.warnings).toEqual([]);
    const restored = async () => (await (await request.get(api + "/" + imported + "/snapshot")).json()).artifact.payload.data.sheets[1] as SheetModel;
    expect((await restored()).metadata.pivots![0].fields).toEqual(fields);
    expect(value(await restored(), 8, 8)).toBe(500);
    await page.goto("/?doc=" + imported);
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "5:5").click();
    await page.getByRole("button", { name: "编辑透视表", exact: true }).click();
    await expect(field("行小计 2 渠道")).not.toBeChecked();
    await field("行小计 1 地区").uncheck();
    await expect(field("显示行小计")).not.toBeChecked();
    await expect(dialog).toContainText("A1:I7");
    await click("刷新并应用");
    await expect.poll(async () => (await restored()).cells.length).toBe(63);
    await expect(page.getByRole("button", { name: "撤销", exact: true })).toBeEnabled();
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(async () => (await restored()).cells.length).toBe(81);
    expect((await restored()).metadata.pivots![0].fields).toEqual(fields);
  } finally {
    if (imported) await deleteFixture(request, { artifactId: imported, revision: 1 });
    await remove();
  }
});

test("值显示方式支持原值与占比并排、指标上移，刷新、撤销和 XLSX 严格重导保留数值及格式", async ({ page, request }, info) => {
  const { id, snapshot, write, remove } = await fixture(request, page);
  let imported: string | undefined;
  try {
    const dialog = await open(page);
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    const click = (name: string) => dialog.getByRole("button", { name, exact: true }).click();
    const first = dialog.locator("tbody tr").first().locator("td");
    await expect(field("值显示方式")).toHaveValue("normal");
    await expect(field("值显示方式").locator("option")).toHaveText(["原值","总计占比","行占比","列占比","父行占比","父列占比","指数",
      "累计值","累计占比","升序排名","降序排名","差异","差异百分比","基准项占比"]);
    await click("并排显示总计占比");
    await expect(first).toHaveText(["华东", "100", "20.00%", "200", "40.00%", "300", "60.00%"]);
    await expect(field("汇总指标 2方式")).toHaveValue("sum");
    await expect(field("汇总指标 2值显示方式")).toHaveValue("percentOfGrandTotal");
    await field("汇总指标 2值显示方式").selectOption("normal");
    await expect(dialog.getByRole("alert")).toContainText("重复");
    await expect(dialog.getByRole("button", { name: "生成到新工作表" })).toBeDisabled();
    await field("汇总指标 2值显示方式").selectOption("percentOfRow");
    await expect(first).toHaveText(["华东", "100", "33.33%", "200", "66.67%", "300", "100.00%"]);
    await click("上移汇总指标 2");
    await expect(field("值显示方式")).toHaveValue("percentOfRow");
    await expect(field("汇总指标 2值显示方式")).toHaveValue("normal");
    await expect(first).toHaveText(["华东", "33.33%", "100", "66.67%", "200", "100.00%", "300"]);
    await field("值显示方式").selectOption("percentOfColumn");
    await expect(first).toHaveText(["华东", "33.33%", "100", "100.00%", "200", "60.00%", "300"]);
    await dialog.screenshot({ path: info.outputPath("pivot-values.png") });
    await click("生成到新工作表");
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    const out = (await snapshot()).sheets[1];
    const fields = out.metadata.pivots![0].fields;
    expect(fields.showAs).toBe("percentOfColumn");
    expect(fields.additionalValues?.[0].showAs).toBeUndefined();
    const format = (s: SheetModel, col: number) => s.cells.find(c => c.row === 2 && c.column === col)?.style?.numberFormat;
    expect(value(out, 2, 1)).toBeCloseTo(1 / 3, 12);
    expect(format(out, 1)).toBe("0.00%");
    expect(value(out, 2, 2)).toBe(100);
    expect(format(out, 2)).toBeFalsy();
    await expect(grid(page, "2:1")).toHaveText("33.33%");
    mark("创建透视表","值显示方式","并排显示总计占比");
    mark("透视表多字段","汇总指标 2值显示方式");
    const file = await request.get(api + "/" + id + "/export/xlsx");
    expect(file.ok()).toBeTruthy();
    const buffer = await file.body();
    await (await import("node:fs/promises")).writeFile(info.outputPath("pivot-display.xlsx"), buffer);
    // Validate the worksheet independently of the AgentBuff extension and importer.
    const { strFromU8, unzipSync } = await import("fflate");
    const zip = unzipSync(buffer);
    const exported = await page.evaluate(([xml, styles]) => {
      const parser = new DOMParser();
      const sheet = parser.parseFromString(xml, "application/xml");
      const formats = parser.parseFromString(styles, "application/xml").querySelectorAll("cellXfs > xf");
      return Array.from(sheet.querySelectorAll("c")).filter(c => /^[B-G][3-5]$/.test(c.getAttribute("r") ?? "")).map(c => ({
        address: c.getAttribute("r"), type: c.getAttribute("t") ?? "n",
        value: Number(c.querySelector("v")?.textContent),
        format: Number(formats[Number(c.getAttribute("s"))].getAttribute("numFmtId")),
      }));
    }, [strFromU8(zip["xl/worksheets/sheet2.xml"]), strFromU8(zip["xl/styles.xml"])]);
    expect(exported).toHaveLength(18);
    const amounts = [[100,200,300],[200,0,200],[300,200,500]];
    for (const [row, values] of amounts.entries()) for (const [col, amount] of values.entries()) {
      const ratio = exported.find(c => c.address === "BDF"[col] + (row + 3));
      expect(ratio).toMatchObject({ type:"n", format:10 });
      expect(ratio?.value).toBeCloseTo(amount / amounts[2][col], 12);
      expect(exported.find(c => c.address === "CEG"[col] + (row + 3))).toMatchObject({type:"n", format:0, value:amount});
    }
    const result = await request.post(api + "/import", { multipart: { mode: "strict",
      file: { name: "销售占比.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer },
    } });
    expect(result.ok(), await result.text()).toBeTruthy();
    const data = await result.json();
    imported = data.id;
    expect(data.warnings).toEqual([]);
    const restored = (await (await request.get(api + "/" + imported + "/snapshot")).json()).artifact.payload.data.sheets[1] as SheetModel;
    expect(restored.metadata.pivots![0].fields).toEqual(fields);
    expect(format(restored, 1)).toBe("0.00%");
    expect(value(restored, 2, 1)).toBeCloseTo(1 / 3, 12);
    await write(3, [{ row: 1, column: 3, value: 200 }]);
    await page.reload();
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "2:1").click();
    await page.getByRole("button", { name: "编辑透视表", exact: true }).click();
    await expect(field("值显示方式")).toHaveValue("percentOfColumn");
    await expect(first.nth(1)).toHaveText("50.00%");
    await click("刷新并应用");
    await expect.poll(snapshot).toMatchObject({ revision: 5 });
    await expect(grid(page, "2:1")).toHaveText("50.00%");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(snapshot).toMatchObject({ revision: 6 });
    await expect(grid(page, "2:1")).toHaveText("33.33%");
    mark("编辑透视表","值显示方式");
  } finally {
    if (imported) await deleteFixture(request, { artifactId: imported, revision: 1 });
    await remove();
  }
});

test("父行和父列占比按同一交叉点计算，隐藏小计与筛选后仍使用正确分母", async ({ page, request }) => {
  const { snapshot, write, remove } = await fixture(request, page);
  try {
    const rows = [
      ["地区","产品","渠道","金额","季度"], ["华东","B","线上",100,"Q1"], ["华东","A","线上",200,"Q1"],
      ["华东","B","线上",300,"Q2"], ["华北","B","门店",100,"Q1"], ["华东","A","线上",600,"Q2"],
    ];
    await write(2, rows.flatMap((line,row) => line.map((value,column) => ({ row,column,value }))));
    await page.reload();
    await grid(page, "0:0").click();
    await grid(page, "5:4").click({ modifiers: ["Shift"] });
    const dialog = await open(page);
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    const click = (name: string) => dialog.getByRole("button", { name, exact: true }).click();
    const body = dialog.locator("tbody tr");
    const first = body.first().locator("td");
    await field("列字段").selectOption("2");
    await click("添加行分组");
    await click("添加列分组");
    await expect(field("行分组 2字段")).toHaveValue("1");
    await expect(field("列分组 2字段")).toHaveValue("4");
    await field("值显示方式").selectOption("percentOfParentRow");
    await click("并排显示原值");
    await field("汇总指标 2值显示方式").selectOption("percentOfParentColumn");
    // 100 / (100 + 200) and 100 / (100 + 300), even with both subtotal axes hidden.
    await expect(first).toHaveText(["华东","B","33.33%","25.00%","33.33%","75.00%","#DIV/0!","#DIV/0!","33.33%","100.00%"]);
    await field("显示行小计").check();
    await field("显示列小计").check();
    await expect(dialog.locator("tbody tr.is-subtotal")).toHaveCount(2);
    await expect(first.nth(2)).toHaveText("33.33%");
    await expect(first.nth(3)).toHaveText("25.00%");
    await expect(first.nth(6)).toHaveText("33.33%");
    await expect(first.nth(7)).toHaveText("100.00%");
    await field("显示行小计").uncheck();
    await field("显示列小计").uncheck();
    await field("筛选字段").selectOption("1");
    await field("筛选取值").selectOption(":B");
    await expect(dialog).toContainText("筛选后 3 / 5");
    await expect(first.nth(2)).toHaveText("100.00%");
    await expect(first.nth(3)).toHaveText("25.00%");
    await expect(dialog.locator("tbody tr.is-subtotal")).toHaveCount(0);
    await click("生成到新工作表");
    await expect.poll(snapshot).toMatchObject({ revision: 4 });
    const out = (await snapshot()).sheets[1];
    expect(value(out,3,2)).toBe(1);
    expect(value(out,3,3)).toBe(0.25);
    expect(out.metadata.pivots![0].fields).toMatchObject({ showAs:"percentOfParentRow",filterValue:"B",
      additionalValues:[{showAs:"percentOfParentColumn"}] });
    await page.reload();
    await page.locator(".ss__sheet-tab").last().click();
    await expect(grid(page,"3:3")).toHaveText("25.00%");
    await grid(page,"3:3").click();
    await open(page);
    await expect(field("值显示方式")).toHaveValue("percentOfParentRow");
    await expect(field("汇总指标 2值显示方式")).toHaveValue("percentOfParentColumn");
    await expect(field("显示行小计")).not.toBeChecked();
    await expect(field("显示列小计")).not.toBeChecked();
    await click("取消");
    expect((await snapshot()).revision).toBe(4);
  } finally { await remove(); }
});

test("透视表指数保留数值，分母为零时仅受影响的单元格显示错误", async ({ page, request }) => {
  const { snapshot, write, remove } = await fixture(request, page);
  try {
    const dialog = await open(page);
    const field = dialog.getByLabel("值显示方式", { exact: true });
    const first = dialog.locator("tbody tr").first().locator("td");
    await field.selectOption("index");
    await expect(dialog.locator("thead")).toContainText("指数");
    await expect.poll(async () => Number(await first.nth(1).innerText())).toBeCloseTo(100 * 500 / (300 * 300), 12);
    await expect(first.last()).toHaveText("1");
    await dialog.getByText("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({ revision:3 });
    const out = (await snapshot()).sheets[1];
    expect(value(out,1,1)).toBeCloseTo(5/9,12);
    expect(out.cells.find(c => c.row===1 && c.column===1)?.style?.numberFormat).toBeFalsy();
    await write(3,[{row:2,column:3,value:-100}]);
    await page.reload();
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page,"1:1").click();
    await open(page);
    await expect(field).toHaveValue("index");
    await expect(first).toHaveText(["华东","#DIV/0!","#DIV/0!","#DIV/0!"]);
    await expect(dialog.locator("tbody tr").last().locator("td")).toHaveText(["总计","1","1","1"]);
    await field.selectOption("percentOfRow");
    await expect(dialog.locator("tbody tr").nth(1).locator("td")).toHaveText(["华北","100.00%","0.00%","100.00%"]);
    await dialog.getByText("刷新并应用").click();
    await expect.poll(snapshot).toMatchObject({ revision:5 });
    await expect(grid(page,"1:1")).toHaveText("#DIV/0!");
    await expect(grid(page,"2:1")).toHaveText("100.00%");
    const refreshed=(await snapshot()).sheets[1];
    expect(value(refreshed,1,1)).toBe("#DIV/0!");
    expect(value(refreshed,2,1)).toBe(1);
    expect(refreshed.cells.find(c=>c.row===2 && c.column===1)?.style?.numberFormat).toBe("0.00%");
  } finally { await remove(); }
});

test("协作者改源数据后拦截旧占比预览，重新打开按最新汇总生成", async ({ page, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "需要独立的 Core 测试身份");
  const { id, snapshot, remove } = await fixture(request, page);
  const url = api + "/" + id;
  try {
    expect((await request.put(url + "/collaborators/design-01", { data: { role: "editor" } })).ok()).toBeTruthy();
    const dialog = await open(page);
    const display = dialog.getByLabel("值显示方式", { exact: true });
    const first = dialog.locator("tbody tr").first().locator("td").nth(1);
    const create = dialog.getByRole("button", { name: "生成到新工作表" });
    await display.selectOption("percentOfGrandTotal");
    await expect(first).toHaveText("20.00%");
    const transactionId = crypto.randomUUID();
    const remote = await request.post(url + "/transactions", {
      headers: { ...sheetHeaders("design-01"), "if-match": '"2"', "x-transaction-id": transactionId },
      data: { protocolVersion: 1, artifactId: id, baseRevision: 2, actorId: "pivot-editor", origin: "local",
        transactionId, intentId: crypto.randomUUID(), commands: [{ commandId: crypto.randomUUID(), typeId: "spreadsheet.setCell",
          payload: { type: "setCell", sheetId: "sheet-1", row: 1, column: 3, attrs: {}, value: 400 } }] },
    });
    expect(remote.ok(), await remote.text()).toBeTruthy();
    await expect(dialog.getByRole("alert")).toContainText("工作簿已更新");
    await expect(create).toBeDisabled();
    await expect(dialog.getByRole("table")).toHaveCount(0);
    await dialog.getByRole("button", { name: "取消", exact: true }).click();
    expect((await snapshot()).sheets).toHaveLength(1);
    await grid(page, "0:0").click();
    await grid(page, "4:3").click({ modifiers: ["Shift"] });
    await open(page);
    await display.selectOption("percentOfGrandTotal");
    await expect(first).toHaveText("50.00%");
    await create.click();
    await expect.poll(snapshot).toMatchObject({ revision: 4 });
    await expect(grid(page,"1:1")).toHaveText("50.00%");
    await grid(page,"1:1").click();
    await open(page);
    await display.selectOption("normal");
    await dialog.getByRole("button", { name: "并排显示总计占比", exact: true }).click();
    await expect(dialog.locator("tbody tr").first().locator("td").nth(2)).toHaveText("50.00%");
    mark("编辑透视表","并排显示总计占比");
    await dialog.getByRole("button", { name: "取消", exact: true }).click();
    expect((await snapshot()).revision).toBe(4);
  } finally { await remove(); }
});

test("基准字段随行列和指标移动，累计值与指定产品差异百分比可刷新和严格重导", async ({ page, request }, info) => {
  const { id, snapshot, write, remove } = await fixture(request, page);
  let imported: string | undefined;
  try {
    const dialog = await open(page);
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    const click = (name: string) => dialog.getByRole("button", { name, exact: true }).click();
    const line = (i: number) => dialog.locator("tbody tr").nth(i).locator("td");
    await field("值显示方式").selectOption("runningTotal");
    await expect(field("基准字段")).toHaveValue("row:0");
    await expect(line(1)).toHaveText(["华北","300","","500"]);
    await click("并排显示原值");
    await field("汇总指标 2值显示方式").selectOption("percentDifferenceFrom");
    await field("汇总指标 2基准字段").selectOption("column:1");
    await expect(field("汇总指标 2基准项").locator("option")).toHaveText(["上一项","下一项","「B」","「A」"]);
    await field("汇总指标 2基准项").selectOption(":B");
    await expect(line(0)).toHaveText(["华东","100","","200","100.00%","300",""]);
    await click("交换行列");
    await expect(field("基准字段")).toHaveValue("column:0");
    await expect(field("汇总指标 2基准字段")).toHaveValue("row:1");
    await expect(line(1)).toHaveText(["A","200","100.00%","","","","-33.33%"]);
    await click("交换行列");
    await click("上移汇总指标 2");
    await expect(field("基准项")).toHaveValue(":B");
    await expect(field("汇总指标 2基准字段")).toHaveValue("row:0");
    await expect(line(0)).toHaveText(["华东","","100","100.00%","200","","300"]);
    await expect(line(1)).toHaveText(["华北","","300","","","","500"]);
    await expect(line(2)).toHaveText(["总计","","","-33.33%","","",""]);
    await field("基准项").scrollIntoViewIfNeeded();
    await dialog.screenshot({ path: info.outputPath("pivot-series.png") });
    await click("生成到新工作表");
    await expect.poll(snapshot).toMatchObject({ revision: 3 });
    const sheet = (await snapshot()).sheets[1];
    const fields = sheet.metadata.pivots![0].fields;
    expect(fields).toMatchObject({ showAs: "percentDifferenceFrom", base: { axis:"column", field:1, item:{value:"B"} },
      additionalValues:[{ showAs:"runningTotal", base:{axis:"row",field:0} }] });
    const file = await request.get(api + "/" + id + "/export/xlsx");
    expect(file.ok()).toBeTruthy();
    const buffer = await file.body();
    await (await import("node:fs/promises")).writeFile(info.outputPath("pivot-series.xlsx"), buffer);
    const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
    const parts = unzipSync(buffer);
    const xml = (part: string) => strFromU8(parts["xl/" + part]);
    const table = xml("pivotTables/pivotTable1.xml");
    expect(table).toContain('showDataAs="percentDiff" numFmtId="10" baseField="1" baseItem="0"');
    expect(table).toContain('showDataAs="runTotal" baseField="0"');
    expect(xml("pivotCache/pivotCacheDefinition1.xml")).toContain('ref="A1:D5" sheet="Sheet 1"');
    expect(xml("pivotCache/pivotCacheRecords1.xml").match(/<r>/g)).toHaveLength(4);
    // Import the standard parts alone, with no proprietary definition to rely on.
    parts["xl/worksheets/sheet2.xml"] = strToU8(xml("worksheets/sheet2.xml").replace(/<extLst>.*<\/extLst>/s, ""));
    const native = await request.post(api + "/import", { multipart: { mode: "audit",
      file: { name: "原生透视表.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        buffer: Buffer.from(zipSync(parts)) },
    } });
    expect(native.ok(), await native.text()).toBeTruthy();
    const recovered = await native.json();
    try {
      expect(recovered.warnings).toEqual([expect.stringContaining("已恢复原生透视表")]);
      const saved = await (await request.get(api + "/" + recovered.id + "/snapshot")).json();
      expect(saved.artifact.payload.data.sheets[1].metadata.pivots[0].fields).toEqual(fields);
    } finally {
      await deleteFixture(request, { artifactId: recovered.id, revision: 1 });
    }
    const result = await request.post(api + "/import", { multipart: { mode: "strict",
      file: { name: "产品对比.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer },
    } });
    expect(result.ok(), await result.text()).toBeTruthy();
    const data = await result.json();
    imported = data.id;
    expect(data.warnings).toEqual([]);
    const restored = (await (await request.get(api + "/" + imported + "/snapshot")).json()).artifact.payload.data.sheets[1] as SheetModel;
    expect(restored.metadata.pivots![0].fields).toEqual(fields);
    for (const out of [sheet, restored]) {
      expect(value(out, 2, 3)).toBe(1);
      expect(value(out, 4, 3)).toBeCloseTo(-1 / 3, 12);
      expect(value(out, 3, 6)).toBe(500);
      expect(out.cells.find(c => c.row === 2 && c.column === 3)?.style?.numberFormat).toBe("0.00%");
      expect(out.cells.find(c => c.row === 3 && c.column === 6)?.style?.numberFormat).toBeFalsy();
    }
    await write(3, [{ row: 1, column: 3, value: 200 }]);
    await page.reload();
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "2:3").click();
    await page.getByRole("button", { name: "编辑透视表", exact: true }).click();
    await expect(field("基准项")).toHaveValue(":B");
    await expect(line(0).nth(3)).toHaveText("0.00%");
    await click("刷新并应用");
    await expect.poll(snapshot).toMatchObject({revision:5});
    await expect(grid(page, "3:6")).toHaveText("600");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(grid(page, "3:6")).toHaveText("500");
  } finally {
    if (imported) await deleteFixture(request, { artifactId: imported, revision: 1 });
    await remove();
  }
});

test("基准字段移除时阻止保存，排序决定相邻项，排名和累计占比忽略缺项", async ({ page, request }) => {
  const { remove } = await fixture(request, page);
  try {
    const dialog = await open(page);
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    const first = dialog.locator("tbody tr").first().locator("td");
    await field("值显示方式").selectOption("differenceFrom");
    await field("基准字段").selectOption("column:1");
    await expect(first).toHaveText(["华东","","100",""]);
    await field("列字段排序").selectOption("ascending");
    await expect(first).toHaveText(["华东","","-100",""]);
    await field("基准项").selectOption("next");
    await expect(first).toHaveText(["华东","100","",""]);
    await field("值显示方式").selectOption("percentOfBase");
    await expect(first).toHaveText(["华东","200.00%","",""]);
    await field("列字段").selectOption("");
    await expect(dialog.getByRole("alert")).toContainText("重新选择基准字段");
    await expect(dialog.getByRole("button", {name:"生成到新工作表"})).toBeDisabled();
    await field("基准字段").selectOption("row:0");
    await field("值显示方式").selectOption("rankAscending");
    await expect(first).toHaveText(["华东","2"]);
    await field("值显示方式").selectOption("rankDescending");
    await expect(first).toHaveText(["华东","1"]);
    await field("值显示方式").selectOption("percentRunningTotal");
    await expect(first).toHaveText(["华东","60.00%"]);
    await field("值显示方式").selectOption("normal");
    await expect(field("基准字段")).toHaveCount(0);
    await expect(first).toHaveText(["华东","300"]);
  } finally { await remove(); }
});

test("基准项超过两百个时可搜索后选中，缩小源范围保留原选择并提示缺失", async ({ page, request }) => {
  const { remove } = await fixture(request, page, 210);
  try {
    const dialog = await open(page);
    const field = (name: string) => dialog.getByLabel(name, { exact: true });
    await field("数据范围").fill("A1:D220");
    await field("列字段").selectOption("");
    await field("行字段").selectOption("2");
    await field("值字段").selectOption("2");
    await field("汇总方式").selectOption("count");
    await field("值显示方式").selectOption("percentOfBase");
    const choices = field("基准项").locator("option");
    await expect(choices).toHaveCount(202);
    await field("查找基准项").fill("渠道-210");
    await expect(choices).toHaveCount(3);
    await field("基准项").selectOption(":渠道-210");
    await field("查找基准项").fill("");
    await expect(field("基准项")).toHaveValue(":渠道-210");
    await expect(dialog.locator("tbody tr").first().locator("td")).toHaveText(["线上", "300.00%"]);
    await field("数据范围").fill("A1:D5");
    await expect(dialog.getByText("当前分组中没有此项，比较结果将留空。")).toBeVisible();
    await expect(field("基准项")).toHaveValue(":渠道-210");
    await expect(dialog.locator("tbody tr").first().locator("td")).toHaveText(["线上", ""]);
  } finally { await remove(); }
});

// Optional independent reader/writer round trip. Use the sales workbook from
// the series test after an actual openpyxl load/save, which strips extLst.
if (process.env.OO_PIVOT_RESAVED) test("第三方另存后从原生透视表恢复字段并刷新，旧缓存不会覆盖修改", async ({page, request}) => {
  const buffer = await (await import("node:fs/promises")).readFile(process.env.OO_PIVOT_RESAVED!);
  const result = await request.post(api + "/import", { multipart: { mode: "audit",
    file: { name: "外部另存.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer },
  } });
  expect(result.ok(), await result.text()).toBeTruthy();
  const data = await result.json();
  try {
    expect(data.warnings).toContainEqual(expect.stringContaining("已恢复原生透视表"));
    const url = api + "/" + data.id;
    const snapshot = async () => (await (await request.get(url + "/snapshot")).json()).artifact.payload.data.sheets as SheetModel[];
    const sheets = await snapshot();
    await changeSalesAmount(request, data.id, sheets[0].id);
    await page.goto("/?doc=" + data.id);
    await page.locator(".ss__sheet-tab").last().click();
    await grid(page, "2:3").click();
    await page.getByRole("button", { name:"编辑透视表",exact:true }).click();
    const dialog = panel(page);
    await expect(dialog.getByLabel("基准项",{exact:true})).toHaveValue(":B");
    await expect(dialog.getByLabel("汇总指标 2值显示方式",{exact:true})).toHaveValue("runningTotal");
    await dialog.getByRole("button",{name:"刷新并应用"}).click();
    await expect.poll(async()=>value((await snapshot())[1],3,6)).toBe(600);
    await expect(grid(page,"2:3")).toHaveText("0.00%");
    await page.reload();
    await page.locator(".ss__sheet-tab").last().click();
    await expect(grid(page,"3:6")).toHaveText("600");
  } finally { await deleteFixture(request, {artifactId:data.id,revision:1}); }
});

test("完整交叉表导出原生汇总和原值并排列占比，缓存只包含选定范围", async ({ page, request }, info) => {
  const { id, snapshot, write, remove } = await fixture(request, page);
  try {
    await write(2,[{ row:4,column:1,value:"A" }]);
    await page.reload();
    await grid(page,"0:0").click();
    await grid(page,"4:3").click({modifiers:["Shift"]});
    const dialog = await open(page);
    const click = (name:string) => dialog.getByRole("button",{name,exact:true}).click();
    await click("生成到新工作表");
    await expect.poll(snapshot).toMatchObject({revision:4});
    const {unzipSync, strFromU8} = await import("fflate");
    const exportFile = async (name:string) => {
      const response=await request.get(api + "/" + id + "/export/xlsx");
      expect(response.ok()).toBeTruthy();
      const buffer=await response.body();
      await (await import("node:fs/promises")).writeFile(info.outputPath(name + ".xlsx"),buffer);
      const parts=unzipSync(buffer);
      const cache=strFromU8(parts["xl/pivotCache/pivotCacheDefinition1.xml"]);
      expect(cache).toContain('ref="A1:D5"');
      expect(cache).not.toContain("华南");
      expect(strFromU8(parts["xl/pivotCache/pivotCacheRecords1.xml"]).match(/<r>/g)).toHaveLength(4);
      return strFromU8(parts["xl/pivotTables/pivotTable1.xml"]);
    };
    expect(await exportFile("pivot-sum")).toContain('ref="A1:D4"');
    await grid(page,"1:1").click();
    await page.getByRole("button",{name:"编辑透视表",exact:true}).click();
    await click("并排显示总计占比");
    await dialog.getByLabel("汇总指标 2值显示方式",{exact:true}).selectOption("percentOfColumn");
    await click("刷新并应用");
    await expect.poll(snapshot).toMatchObject({revision:5});
    expect(await exportFile("pivot-column-share")).toContain('showDataAs="percentOfCol"');
  } finally { await remove(); }
});

test("原生报表筛选行保留单选、多选、重导刷新和撤销，筛选不改变获准导出的明细", async ({page,request}, info) => {
  const { id, write, snapshot, remove } = await fixture(request,page);
  const imports:string[]=[];
  try {
    await write(2,[{row:3,column:2,value:"分销"}]);
    await page.reload();
    await grid(page,"0:0").click();
    await grid(page,"4:3").click({modifiers:["Shift"]});
    const dialog=await open(page);
    const field=(label:string)=>dialog.getByLabel(label,{exact:true});
    const click=(name:string)=>dialog.getByRole("button",{name,exact:true}).click();
    const header=field("显示报表筛选行");
    await field("筛选字段").selectOption("2");
    await expect(header).toBeChecked();
    await field("筛选取值").selectOption(":线上");
    await expect(dialog).toContainText("A1:C6");
    await expect(dialog.locator(".ss-pivot__report th")).toHaveText(["渠道","线上"]);
    await header.uncheck();
    await expect(dialog).toContainText("A1:C4");
    await header.check();
    await expect(dialog).toContainText("A1:C6");
    await expect(dialog.locator("tbody tr").last()).toHaveText("总计150150");
    await dialog.screenshot({path:info.outputPath("report-filter.png")});
    await click("生成到新工作表");
    await expect.poll(snapshot).toMatchObject({revision:4});
    await expect(grid(page,"0:1")).toHaveText("线上");
    await expect(grid(page,"5:2")).toHaveText("150");
    const { unzipSync, zipSync, strFromU8, strToU8 }=await import("fflate");
    const check=async (name:string, multiple:boolean) => {
      const res=await request.get(api+"/"+id+"/export/xlsx");
      expect(res.ok()).toBeTruthy();
      const buffer=await res.body();
      await (await import("node:fs/promises")).writeFile(info.outputPath(name+".xlsx"),buffer);
      const parts=unzipSync(buffer);
      const table=strFromU8(parts["xl/pivotTables/pivotTable1.xml"]);
      expect(table).toContain('ref="A3:C6"');
      expect(table).toContain('axis="axisPage"');
      expect(table).toContain('rowPageCount="1" colPageCount="1"');
      const filter=table.match(/<pageField [^>]+>/)?.[0];
      expect(filter).toContain('fld="2"');
      if (multiple) {
        expect(filter).not.toContain("item=");
        expect(table).toContain('multipleItemSelectionAllowed="1"');
        expect(table).toContain('<item x="1" h="1"/>');
      } else expect(filter).toContain('item="0"');
      expect(strFromU8(parts["xl/pivotCache/pivotCacheRecords1.xml"]).match(/<r>/g)).toHaveLength(4);
      const externalDir = process.env.OO_PIVOT_FILTER_DIR;
      const versions = externalDir ? ["strict", "audit", "resaved"] : ["strict", "audit"];
      for (const version of versions) {
        const mode = version === "strict" ? "strict" : "audit";
        if(mode==="audit") {
          const path="xl/worksheets/sheet2.xml";
          parts[path]=strToU8(strFromU8(parts[path]).replace(/<extLst>.*<\/extLst>/s,""));
        }
        const imported=await request.post(api+"/import",{multipart:{mode,file:{
          name:name+".xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          buffer: version === "resaved"
            ? await (await import("node:fs/promises")).readFile(externalDir + "/" + name + "-external.xlsx")
            : mode === "strict" ? buffer : Buffer.from(zipSync(parts)),
        }}});
        expect(imported.ok(),await imported.text()).toBeTruthy();
        const data=await imported.json();
        imports.push(data.id);
        if (version === "resaved") {
          expect(data.warnings).toContainEqual(expect.stringContaining("已恢复原生透视表"));
        } else {
          expect(data.warnings).toEqual(mode === "strict" ? [] : [expect.stringContaining("已恢复原生透视表")]);
        }
        const copy=(await (await request.get(api+"/"+data.id+"/snapshot")).json()).artifact.payload.data.sheets[1] as SheetModel;
        const actual=copy.metadata.pivots![0];
        expect(actual.output).toEqual({startRow:0,startColumn:0,endRow:5,endColumn:2});
        expect(actual.fields).toEqual((await snapshot()).sheets[1].metadata.pivots![0].fields);
      }
    };
    await check("report-single",false);
    await grid(page,"0:0").getByRole("button",{name:"筛选透视表"}).click();
    const choices=page.getByRole("dialog",{name:"多选筛选值"});
    await choices.getByLabel("选择取值 分销").check();
    await choices.getByRole("button",{name:"应用筛选"}).click();
    await expect(dialog.locator(".ss-pivot__report th")).toHaveText(["渠道","已选 2 项"]);
    await click("刷新并应用");
    await expect.poll(snapshot).toMatchObject({revision:5});
    await expect(grid(page,"5:2")).toHaveText("300");
    await check("report-multi",true);
    await page.getByRole("button",{name:"撤销",exact:true}).click();
    await expect(grid(page,"5:2")).toHaveText("150");
    await expect(grid(page,"0:1")).toHaveText("线上");
    mark("创建透视表","显示报表筛选行");
  } finally {
    for (const artifactId of imports) await deleteFixture(request,{artifactId,revision:1});
    await remove();
  }
});
