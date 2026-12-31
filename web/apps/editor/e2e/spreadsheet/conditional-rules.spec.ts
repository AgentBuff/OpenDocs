import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";
import { readXlsxSheets } from "../support/workbookExport.js";

const base = "http://127.0.0.1:8788/api/artifacts/";
const panel = (page: Page) => page.locator(".ssr__cformat");
const action = (page: Page, name: string) => panel(page).getByRole("button", { name, exact: true });
const entries = (page: Page) => page.getByRole("list", { name: "现有规则" }).getByRole("listitem");
const choose = (page: Page, index: number, name: string) =>
  entries(page).nth(index).getByRole("button", { name, exact: true }).click();

async function close(page: Page) {
  if (await panel(page).isVisible()) await page.keyboard.press("Escape");
  await expect(panel(page)).toBeHidden();
}
async function menu(page: Page, label = "管理条件格式") {
  await close(page);
  await page.locator(".ssr__homebar").getByRole("button", { name: "条件格式", exact: true }).click();
  await action(page, label).click();
}
async function threshold(page: Page, limit: number, swatch = "浅红") {
  await menu(page, "新建条件格式");
  await panel(page).getByRole("spinbutton").fill(String(limit));
  await action(page, swatch).click();
  await action(page, "应用").click();
}
const red = "rgb(255, 241, 240)";
const blue = "rgb(232, 243, 255)";

test("规则按优先级叠加，移动、停止、删除撤销及严格 XLSX 重开保持一致", async ({ sheet, page, request }, info) => {
  await sheet.write("10");
  await sheet.write("3", 1);
  await sheet.select(0, 0, 1, 0);
  await sheet.commit(() => threshold(page, 1));
  const before = await sheet.commit(() => threshold(page, 5, "浅蓝"));
  const rules = before.metadata.conditionalFormats;
  expect(rules.map(r => r.predicate.value)).toEqual([{ operator: "greaterThan", value: 5 }, { operator: "greaterThan", value: 1 }]);
  await expect(sheet.cell()).toHaveCSS("background-color", blue);
  await expect(sheet.cell(1)).toHaveCSS("background-color", red);
  await menu(page);
  await expect(entries(page)).toHaveCount(2);
  await expect(entries(page).first()).toContainText("A1:A2");
  const moved = await sheet.commit(() => choose(page, 0, "下移"));
  expect(moved.metadata.conditionalFormats).toEqual([rules[1], rules[0]]);
  await expect(sheet.cell()).toHaveCSS("background-color", red);
  await close(page);
  expect((await sheet.click("撤销")).metadata.conditionalFormats).toEqual(rules);
  await menu(page);
  await choose(page, 0, "编辑");
  await panel(page).getByLabel("填充色", { exact: true }).uncheck();
  await panel(page).getByLabel("粗体").uncheck();
  await panel(page).getByLabel("下划线").check();
  await sheet.commit(() => action(page, "保存规则").click());
  await expect(sheet.cell()).toHaveCSS("color", "rgb(22, 93, 255)");
  await expect(sheet.cell()).toHaveCSS("text-decoration-line", "underline");
  await expect(sheet.cell()).toHaveCSS("background-color", red);
  await expect(sheet.cell()).toHaveCSS("font-weight", "700");
  await choose(page, 0, "编辑");
  await panel(page).getByLabel("条件成立时停止后续规则").check();
  const stopped = await sheet.commit(() => action(page, "保存规则").click());
  await expect(entries(page).first()).toContainText("成立后停止");
  await expect(sheet.cell()).not.toHaveCSS("background-color", red);
  await expect(sheet.cell()).not.toHaveCSS("font-weight", "700");
  await expect(sheet.cell(1)).toHaveCSS("background-color", red);
  await page.screenshot({ path: info.outputPath("conditional-manager.png") });
  await sheet.commit(() => choose(page, 0, "删除"));
  await expect(sheet.cell()).toHaveCSS("background-color", red);
  await close(page);
  expect((await sheet.click("撤销")).metadata.conditionalFormats).toEqual(stopped.metadata.conditionalFormats);
  await page.reload();
  await expect(sheet.cell()).not.toHaveCSS("background-color", red);
  await expect(sheet.cell()).toHaveCSS("text-decoration-line", "underline");
  const response = await request.get(base + sheet.id + "/export/xlsx");
  expect(response.ok(), response.statusText()).toBe(true);
  const [copy] = await readXlsxSheets(request, await response.body());
  const withoutIds = (model: typeof stopped) => model.metadata.conditionalFormats.map(({id: _id, ...rest}) => rest);
  expect(withoutIds(copy)).toEqual(withoutIds(stopped));
});

test("只清除选中区域，公式随剩余区域移动，整批撤销和重做", async ({ sheet, page }) => {
  for (let row = 0; row < 5; row++) await sheet.write(String(10 + row), row);
  await sheet.write("5", 0, 1);
  await sheet.select(0, 0, 4, 0);
  const initial = await sheet.commit(async () => {
    await menu(page, "自定义公式 ›");
    await panel(page).getByLabel("条件公式").fill("=A1>$B$1");
    await action(page, "应用").click();
  });
  await close(page);
  await sheet.cell(1).click();
  await sheet.cell(3).click({ modifiers: ["ControlOrMeta"] });
  const changed = await sheet.commit(() => menu(page, "清除所选区域规则"));
  expect(changed.metadata.conditionalFormats.map(r => [r.range.startRow, r.range.endRow, r.predicate.value]))
    .toEqual([[0, 0, "=A1>$B$1"], [2, 2, "=A3>$B$1"], [4, 4, "=A5>$B$1"]]);
  await close(page);
  for (const row of [0, 2, 4]) await expect(sheet.cell(row)).toHaveCSS("background-color", red);
  for (const row of [1, 3]) await expect(sheet.cell(row)).not.toHaveCSS("background-color", red);
  expect((await sheet.click("撤销")).metadata.conditionalFormats).toEqual(initial.metadata.conditionalFormats);
  expect((await sheet.click("重做")).metadata.conditionalFormats).toEqual(changed.metadata.conditionalFormats);
  await menu(page);
  await panel(page).getByLabel("仅看当前选区").check();
  await expect(panel(page)).toContainText("当前选区没有条件格式规则");
  await panel(page).getByLabel("仅看当前选区").uncheck();
  await expect(entries(page)).toHaveCount(3);
});

test("规则编辑校验地址，复制到选区，窄屏显示和跨账号旧版本保护", async ({ page, sheet, request, browser }, info) => {
  await sheet.write("2");
  await sheet.write("8", 0, 2);
  await sheet.cell().click();
  await sheet.commit(() => threshold(page, 1));
  await close(page);
  await sheet.cell(0, 2).click();
  await menu(page);
  await choose(page, 0, "编辑");
  await panel(page).getByLabel("规则应用范围").fill("XX90000");
  await expect(action(page, "保存规则")).toBeDisabled();
  await action(page, "使用当前选区").click();
  await expect(panel(page).getByLabel("规则应用范围")).toHaveValue("C1");
  await panel(page).getByLabel("比较值", { exact: true }).fill("4");
  const copy = await sheet.commit(() => action(page, "另存为新规则").click());
  expect(copy.metadata.conditionalFormats.map(r => r.range.startColumn)).toEqual([2, 0]);
  await expect(sheet.cell(0, 2)).toHaveCSS("background-color", red);
  await choose(page, 0, "编辑");
  await page.setViewportSize({ width: 390, height: 720 });
  await expect(action(page, "保存规则")).toBeInViewport();
  expect(await panel(page).evaluate(el => el.scrollWidth <= el.clientWidth + 1)).toBe(true);
  await page.screenshot({ path: info.outputPath("conditional-mobile.png") });
  await page.setViewportSize({ width: 1280, height: 720 });
  expect((await request.put(base + sheet.id + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBe(true);
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc=" + sheet.id);
    await menu(peer);
    await choose(peer, 0, "编辑");
    await panel(peer).getByLabel("比较值", { exact: true }).fill("9");
    await action(peer, "保存规则").click();
    await expect(entries(peer).first()).toContainText("大于 9");
    await expect(panel(page).getByRole("alert")).toContainText("已更新");
    await expect(action(page, "保存规则")).toBeDisabled();
    await action(page, "返回列表").click();
    await expect(entries(page).first()).toContainText("大于 9");
    await expect(sheet.cell(0, 2)).not.toHaveCSS("background-color", red);
  } finally { await peer.close(); }
});

test("色阶使用视口外公式极值，滚动和刷新后保持颜色，顺序决定覆盖", async ({ sheet, page }) => {
  const jump = async (address: string) => {
    await page.getByRole("button", { name: "名称框", exact: true }).click();
    const field = page.getByRole("textbox", { name: "名称框" });
    await field.fill(address);
    await field.press("Enter");
  };
  await sheet.write("0");
  await sheet.write("5", 1);
  await jump("A900");
  await sheet.write("=A2*2", 899);
  await jump("A1");
  await page.locator(".ss-grid__colhead-cell[data-col='0']").click();
  await sheet.commit(async () => {
    await menu(page, "色阶 ›");
    await action(page, "红 — 绿色阶").click();
  });
  const middle = "rgb(219, 220, 171)";
  await expect(sheet.cell(1)).toHaveCSS("background-color", middle);
  await close(page);
  await jump("A900");
  await expect(sheet.cell(899)).toHaveCSS("background-color", "rgb(183, 235, 143)");
  await page.reload();
  await expect(sheet.cell(1)).toHaveCSS("background-color", middle);
  await sheet.select(0, 0, 1, 0);
  await sheet.button("打印").click();
  const print = page.getByRole("dialog", { name: "打印预览" });
  await print.getByLabel("打印范围").selectOption("selection");
  await expect(print.locator('[data-address="A2"]')).toHaveCSS("background-color", middle);
  await page.keyboard.press("Escape");
  await sheet.cell(1).click();
  await sheet.commit(() => threshold(page, 1));
  await expect(sheet.cell(1)).toHaveCSS("background-color", red);
  await menu(page);
  await sheet.commit(() => choose(page, 1, "上移"));
  await expect(sheet.cell(1)).toHaveCSS("background-color", middle);
});

test("前后排名包含并列值，按百分比和标准差修改，原生 XLSX 往返", async ({ sheet, page, request }, info) => {
  for (const [row, value] of ["1", "2", "2", "=A2+1", "标题", "100"].entries()) await sheet.write(value, row);
  await sheet.select(0, 0, 6, 0);
  const check = async (matched: number[], color = red) => {
    for (let r = 0; r <= 6; r++) {
      if (matched.includes(r)) await expect(sheet.cell(r)).toHaveCSS("background-color", color);
      else await expect(sheet.cell(r)).not.toHaveCSS("background-color", color);
    }
  };
  await sheet.commit(async () => {
    await menu(page, "前后排名 ›");
    await panel(page).getByLabel("排名数值").fill("3");
    await action(page, "应用").click();
  });
  await check([1, 2, 3, 5]);
  await menu(page);
  await choose(page, 0, "编辑");
  await panel(page).getByLabel("排名方向").selectOption("bottom");
  await panel(page).getByLabel("排名单位").selectOption("percent");
  await panel(page).getByLabel("排名数值").fill("101");
  await expect(action(page, "保存规则")).toBeDisabled();
  await panel(page).getByLabel("排名数值").fill("40");
  await sheet.commit(() => action(page, "保存规则").click());
  await check([0, 1, 2]);
  const result = await sheet.commit(async () => {
    await menu(page, "平均值 ›");
    await panel(page).getByLabel("标准差倍数").selectOption("1");
    await panel(page).getByLabel("包含等于临界值的数字").check();
    await action(page, "浅蓝").click();
    await action(page, "应用").click();
  });
  await check([5], blue);
  await menu(page);
  await expect(entries(page).first()).toContainText("标准差");
  await expect(entries(page).nth(1)).toContainText("后 40%");
  await page.screenshot({ path: info.outputPath("conditional-rank.png") });
  const response = await request.get(base + sheet.id + "/export/xlsx");
  expect(response.ok(), response.statusText()).toBe(true);
  const [copy] = await readXlsxSheets(request, await response.body());
  const rules = copy.metadata.conditionalFormats.map(r => r.predicate);
  expect(rules).toEqual(result.metadata.conditionalFormats.map(r => r.predicate));
  expect(rules).toEqual([
    { type: "aboveAverage", value: { above: true, equal: true, deviations: 1 } },
    { type: "top10", value: { bottom: true, percent: true, rank: 40 } },
  ]);
});

test("快捷条件包含上下限、字面文本和错误值，跨区分别匹配", async ({ page, sheet, request }) => {
  for (const [row, value] of ["1", "2", "3", "4", 'North "A"*', "NORTH ABC", "=1/0"].entries()) await sheet.write(value, row);
  await sheet.select(0, 0, 3, 0);
  await sheet.commit(async () => {
    await menu(page, "区间、文本与错误值 ›");
    await panel(page).getByLabel("下限").fill("2");
    await panel(page).getByLabel("上限").fill("1");
    await expect(action(page, "应用")).toBeDisabled();
    await panel(page).getByLabel("上限").fill("3");
    await action(page, "应用").click();
  });
  for (const i of [1, 2]) await expect(sheet.cell(i)).toHaveCSS("background-color", red);
  for (const i of [0, 3]) await expect(sheet.cell(i)).not.toHaveCSS("background-color", red);
  await close(page);
  await sheet.cell(4).click();
  await sheet.cell(5).click({ modifiers: ["ControlOrMeta"] });
  await sheet.commit(async () => {
    await menu(page, "区间、文本与错误值 ›");
    await panel(page).getByLabel("快捷条件").selectOption("contains");
    await panel(page).getByLabel("匹配文本").fill('th "a"*');
    await action(page, "浅蓝").click();
    await action(page, "应用").click();
  });
  await expect(sheet.cell(4)).toHaveCSS("background-color", blue);
  await expect(sheet.cell(5)).not.toHaveCSS("background-color", blue);
  await close(page);
  await sheet.select(5, 0, 7, 0);
  const saved = await sheet.commit(async () => {
    await menu(page, "区间、文本与错误值 ›");
    await panel(page).getByLabel("快捷条件").selectOption("error");
    await action(page, "应用").click();
  });
  await expect(sheet.cell(6)).toHaveCSS("background-color", red);
  await expect(sheet.cell(7)).not.toHaveCSS("background-color", red);
  const response = await request.get(base + sheet.id + "/export/xlsx");
  expect(response.ok()).toBe(true);
  const [copy] = await readXlsxSheets(request, await response.body());
  expect(copy.metadata.conditionalFormats.map(r => r.predicate)).toEqual(saved.metadata.conditionalFormats.map(r => r.predicate));
});

test("文本开头、结尾、排除、非空和区间外的条件逐格验证", async ({ page, sheet }) => {
  for (const [i, text] of ["alpha中", "中AlPha", "北京", "1", "2", "3"].entries()) await sheet.write(text, i);
  await sheet.select(0, 0, 6, 0);
  for (const [kind, rows] of [
    ["begins", [0]], ["ends", [1]], ["excludes", [2]], ["notBlank", [0, 1, 2, 3, 4, 5]], ["outside", [3, 5]],
  ] as const) {
    await sheet.commit(async () => {
      await menu(page, "区间、文本与错误值 ›");
      await panel(page).getByLabel("快捷条件").selectOption(kind);
      if (kind === "outside") {
        await panel(page).getByLabel("下限").fill("2");
        await panel(page).getByLabel("上限").fill("2");
      } else if (kind !== "notBlank") {
        await panel(page).getByLabel("匹配文本").fill("ALPHA");
      }
      await action(page, "应用").click();
    });
    await close(page);
    for (let i = 0; i < 7; i++) {
      if (rows.some(r => i === r)) await expect(sheet.cell(i)).toHaveCSS("background-color", red);
      else await expect(sheet.cell(i)).not.toHaveCSS("background-color", red);
    }
    await sheet.click("撤销");
  }
});

test("工作表局部只读时协作者不能改动全表规则，所有者仍可调整优先级", async ({ page, sheet, browser, request }) => {
  test.skip(!process.env.SHEET_TEST_KEY, "Requires distinct editor sessions");
  const url = base + sheet.id;
  await sheet.write("9");
  await sheet.commit(() => threshold(page, 2));
  await sheet.commit(() => threshold(page, 7, "浅蓝"));
  await close(page);
  const before = await sheet.read();
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBe(true);
  const rule = { sheetId: "sheet-1", range: { startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 }, defaultAccess: "view", members: {} };
  expect((await request.put(url + "/spreadsheet-protections", {
    data: { expectedRevision: before.revision, expectedVersion: 0, rules: [rule] },
  })).ok()).toBe(true);
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc=" + sheet.id + "&shared=1");
    await expect(peer.locator('[data-cell="0:0"]')).toHaveAttribute("data-access", "view");
    await peer.locator('[data-cell="0:1"]').click();
    await expect(peer.locator(".ssr__homebar").getByRole("button", { name: "条件格式", exact: true })).toBeDisabled();
    expect(await sheet.read()).toEqual(before);
    await menu(page);
    await sheet.commit(() => choose(page, 0, "下移"));
    await expect(peer.locator('[data-cell="0:0"]')).toHaveCSS("background-color", red);
  } finally { await peer.close(); }
});

test("三色色阶、数据条和图标集同时生效，打印与原生 XLSX 保留各自参数", async ({sheet,page,request},info)=>{
  for (const [r,n] of ["0","5","10","20","100","说明"].entries()) await sheet.write(n,r);
  await sheet.select(0,0,5,0);
  const add=(label:string,preset:string)=>sheet.commit(async()=>{
    await menu(page,label+" ›");
    await action(page,preset).click();
  });
  await add("色阶","红黄绿三色色阶");
  await expect(sheet.cell(2)).toHaveCSS("background-color","rgb(255, 235, 132)");
  await expect(sheet.cell(4)).toHaveCSS("background-color","rgb(99, 190, 123)");
  await add("数据条","蓝色数据条");
  await expect(sheet.cell(2)).toHaveCSS("background-size",/^18%/);
  await expect(sheet.cell(4)).toHaveCSS("background-size",/^90%/);
  await add("图标集","三向箭头");
  await expect(sheet.cell(2).locator("svg[data-cf-icon]")).toHaveAttribute("data-cf-icon","3Arrows-0");
  await expect(sheet.cell(5).locator("svg[data-cf-icon]")).toHaveCount(0);
  await expect(sheet.cell(5)).toHaveCSS("background-image","none");
  await menu(page);
  await choose(page,0,"编辑");
  await panel(page).getByLabel("反转图标顺序").check();
  await panel(page).getByLabel("仅显示图标").check();
  await panel(page).getByLabel("第2级类型").selectOption("percentile");
  await panel(page).getByLabel("第2级阈值").fill("50");
  await panel(page).getByLabel("第2级比较").selectOption("gt");
  await panel(page).getByLabel("第3级类型").selectOption("percentile");
  await panel(page).getByLabel("第3级阈值").fill("45");
  await expect(action(page,"保存规则")).toBeDisabled();
  await panel(page).getByLabel("第3级阈值").fill("80");
  await page.screenshot({path:info.outputPath("icons-edit.png")});
  const saved=await sheet.commit(()=>action(page,"保存规则").click());
  await close(page);
  await page.reload();
  await expect(sheet.cell(2).locator("svg[data-cf-icon]")).toHaveAttribute("data-cf-icon","3Arrows-2");
  await expect(sheet.cell(3).locator("svg[data-cf-icon]")).toHaveAttribute("data-cf-icon","3Arrows-1");
  await expect(sheet.cell(4).locator("svg[data-cf-icon]")).toHaveAttribute("data-cf-icon","3Arrows-0");
  await expect(sheet.cell(2)).toHaveText("");
  await expect(sheet.cell(5)).toHaveText("说明");
  await sheet.select(0,0,3,0);
  await sheet.button("打印").click();
  const print=page.getByRole("dialog",{name:"打印预览"});
  await print.getByLabel("打印范围").selectOption("selection");
  const a3=print.locator('[data-address="A3"]');
  await expect(a3).toHaveCSS("background-color","rgb(255, 235, 132)");
  await expect(a3).toHaveCSS("background-size",/^18%/);
  await expect(a3.locator("svg[data-cf-icon]")).toHaveAttribute("data-cf-icon","3Arrows-2");
  await expect(a3).toHaveText("");
  await page.keyboard.press("Escape");
  const response=await request.get(base+sheet.id+"/export/xlsx");
  expect(response.ok(),response.statusText()).toBe(true);
  const bytes=await response.body();
  await (await import("node:fs/promises")).writeFile(info.outputPath("visual.xlsx"),bytes);
  const [copy]=await readXlsxSheets(request,bytes);
  expect(copy.metadata.conditionalFormats.map(r=>r.predicate)).toEqual(saved.metadata.conditionalFormats.map(r=>r.predicate));
  expect(copy.cells.map(c=>c.value)).toEqual([0,5,10,20,100,"说明"]);
});

test("自定义数据条和三色阈值裁剪，隐藏数值不妨碍编辑，撤销和重做不残留样式",async({sheet,page},info)=>{
  for (const [r,n] of ["-5","10","20","60","125"].entries()) await sheet.write(n,r);
  await sheet.select(0,0,4,0);
  await menu(page,"数据条 ›");
  await action(page,"自定义规则").click();
  for (const [name,value] of [["最低值","0"],["最高值","100"]]) {
    await panel(page).getByLabel(name+"类型").selectOption("num");
    await panel(page).getByLabel(name+"阈值").fill(value);
  }
  await panel(page).getByLabel(/最短/).fill("0");
  await panel(page).getByLabel(/最长/).fill("101");
  await expect(action(page,"应用")).toBeDisabled();
  await panel(page).getByLabel(/最长/).fill("100");
  await panel(page).getByLabel("仅显示数据条").check();
  await sheet.commit(()=>action(page,"应用").click());
  await close(page);
  await expect(sheet.cell()).toHaveCSS("background-size",/^0%/);
  await expect(sheet.cell(2)).toHaveCSS("background-size",/^20%/);
  await expect(sheet.cell(4)).toHaveCSS("background-size",/^100%/);
  await expect(sheet.cell(2)).toHaveText("");
  await sheet.click("撤销");
  await expect(sheet.cell(2)).toHaveText("20");
  await expect(sheet.cell(2)).toHaveCSS("background-image","none");
  await sheet.click("重做");
  await expect(sheet.cell(2)).toHaveText("");
  await sheet.cell(2).dblclick();
  await expect(page.locator("input.ss-grid__editor")).toHaveValue("20");
  await page.keyboard.press("Escape");
  await sheet.select(0,0,4,0);
  await menu(page,"色阶 ›");
  await action(page,"自定义规则").click();
  await panel(page).getByLabel("三色色阶").check();
  await panel(page).getByLabel("中间值类型").selectOption("num");
  await panel(page).getByLabel("中间值阈值").fill("60");
  await page.screenshot({path:info.outputPath("three-scale.png")});
  await sheet.commit(()=>action(page,"应用").click());
  await expect(sheet.cell(3)).toHaveCSS("background-color","rgb(255, 235, 132)");
  await expect(sheet.cell(2)).toHaveCSS("background-size",/^20%/);
});


test("存在隐藏行时不下发全表规则，授权和收回同步清理数据条与图标", async ({sheet,page,browser,request})=>{
  test.skip(!process.env.SHEET_TEST_KEY,"Requires distinct editor sessions");
  for(const [r,n] of ["0","50","100","1000"].entries()) await sheet.write(n,r);
  await sheet.select(0,0,3,0);
  for(const [gallery,label] of [["图标集","五级圆饼"],["数据条","绿色数据条"]]) {
    await sheet.commit(async()=>{
      await menu(page,gallery+" ›");
      await action(page,label).click();
    });
  }
  await close(page);
  await expect(sheet.cell(1)).toHaveCSS("background-size",/^14%/);
  const url=base+sheet.id;
  const {revision}=await sheet.read();
  expect((await request.put(url+"/collaborators/writer",{data:{ role:"editor" }})).ok()).toBe(true);
  const range={startRow:3,endRow:3,startColumn:0,endColumn:0};
  const rule={sheetId:"sheet-1",range,defaultAccess:"hidden",members:{}};
  const response=await request.put(url+"/spreadsheet-protections",{data:{expectedVersion:0,expectedRevision:revision,rules:[rule]}});
  expect(response.ok(),await response.text()).toBe(true);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id+"&shared=1");
    const cell=(r:number)=>peer.locator('[data-cell="'+r+':0"]');
    await expect(cell(3)).toHaveAttribute("data-access","hidden");
    await expect(cell(3)).toHaveText("");
    const masked=async()=>{
      // The hidden cell uses a fixed hatch pattern. No data-dependent inline styles survive.
      await expect(cell(3)).toHaveAttribute("data-access","hidden");
      await expect(cell(3)).toHaveText("");
      await expect(cell(3)).toHaveCSS("background-image",/^repeating-linear-gradient/);
      await expect(cell(3)).not.toHaveAttribute("style",/background-size/);
      await expect(peer.locator("[data-cell] svg[data-cf-icon]")).toHaveCount(0);
      await expect(cell(1)).toHaveText("50");
      await expect(cell(1)).toHaveCSS("background-image","none");
      await expect(sheet.cell(1)).toHaveCSS("background-size",/^14%/);
    };
    const access=async(expectedVersion:number,defaultAccess:string)=>{
      const res=await request.put(url+"/spreadsheet-protections",{data:{expectedVersion,expectedRevision:revision,rules:[{...rule,defaultAccess}]}});
      expect(res.ok(),await res.text()).toBe(true);
    };
    await masked();
    await access(1,"view");
    await expect(cell(3)).toHaveAttribute("data-access","view");
    await expect(cell(1)).toHaveCSS("background-size",/^14%/);
    await expect(cell(3).locator("svg[data-cf-icon]")).toHaveAttribute("data-cf-icon","5Quarters-4");
    await access(2,"hidden");
    await masked();
  } finally {await peer.close();}
});

test("图标集的预设、五级阈值与窄屏编辑，重叠规则遵守优先级",async({sheet,page},info)=>{
  await sheet.write("0");
  await sheet.write("50",1);
  await sheet.write("100",2);
  await sheet.select(0,0,2,0);
  const icon=sheet.cell(1).locator("svg[data-cf-icon]");
  await menu(page,"图标集 ›");
  await expect(panel(page).locator(".ssr__cf-scale-btn")).toHaveCount(17);
  await sheet.commit(()=>action(page,"三色信号灯").click());
  await expect(icon).toHaveAttribute("data-cf-icon","3TrafficLights1-1");
  await menu(page,"图标集 ›");
  await action(page,"自定义规则").click();
  await panel(page).getByLabel("图标样式").selectOption("5Rating");
  await panel(page).getByLabel("第2级类型").selectOption("num");
  await panel(page).getByLabel("第2级阈值").fill("-1");
  await page.setViewportSize({width:390,height:720});
  await expect(action(page,"应用")).toBeInViewport();
  expect(await panel(page).evaluate(el=>el.scrollWidth<=el.clientWidth+1)).toBe(true);
  await page.screenshot({path:info.outputPath("icon-mobile.png")});
  await sheet.commit(()=>action(page,"应用").click());
  await expect(icon).toHaveAttribute("data-cf-icon","5Rating-2");
  await expect(sheet.cell().locator("svg[data-cf-icon]")).toHaveAttribute("data-cf-icon","5Rating-1");
  await page.setViewportSize({width:1280,height:720});
  await menu(page);
  await sheet.commit(()=>choose(page,0,"下移"));
  await expect(icon).toHaveAttribute("data-cf-icon","3TrafficLights1-1");
  await close(page);
  await sheet.click("撤销");
  await expect(icon).toHaveAttribute("data-cf-icon","5Rating-2");
});

