import { sheetSession } from "../support/sheetIdentity.js";
import { expect, test, type Page } from "@playwright/test";
import { book, cell, create, root, save, select, sheetId, value } from "./range-fixture.js";
const handle = (p: Page) => p.locator(".ss-grid__fill-handle");
async function drag(p: Page, r: number, c: number, copy = false) {
  const box = await cell(p, r, c).boundingBox();
  if (!box) throw Error("Fill target not visible");
  if (copy) await p.keyboard.down("Control");
  await handle(p).hover();
  await p.mouse.down();
  await p.mouse.move(box.x + box.width / 2, box.y + box.height / 2, { steps: 6 });
  await p.mouse.up();
  if (copy) await p.keyboard.up("Control");
}
test("拖动延续多列序列及相对公式，撤销和重做不改变来源", async ({ page, request }) => {
  const at = await book(page, request, [
    value(0,0,2), value(1,0,5), value(0,1,"编号008"), value(1,1,"编号009"),
    { ...value(0,2,null), formula:"=A1+$A$1" }, { ...value(1,2,null), formula:"=A2+$A$1" },
  ]);
  await select(page, 0, 0, 1, 2);
  await drag(page, 4, 2);
  const filled = await at(3);
  expect([filled(4,0), filled(4,1), filled(4,2)]).toEqual([14,"编号012","=A5+$A$1"]);
  await expect(cell(page,4,2)).toHaveText("16");
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  const original = await at(4);
  expect([original(1,0), original(1,1), original(2,0)]).toEqual([5,"编号009",undefined]);
  await page.keyboard.press("Control+Shift+z");
  expect((await at(5))(4,2)).toBe("=A5+$A$1");
  await page.reload();
  await expect(cell(page,4,2)).toHaveText("16");
});

test("反向拖动不足一个周期，保持原始种子；按住 Ctrl 只复制", async ({ page, request }) => {
  const at = await book(page, request, [value(3,2,10), value(4,2,15), value(3,3,30)]);
  await select(page, 3,2,4,2);
  await drag(page, 0,2);
  const up = await at(3);
  expect([0,1,2,3,4].map(r => up(r,2))).toEqual([-5,0,5,10,15]);
  await select(page, 3,2,3,3);
  await drag(page, 3,1,true);
  const left = await at(4);
  expect([1,2,3].map(c => left(3,c))).toEqual([30,10,30]);
});

test("双击沿邻列向下填充，遇到已有值或空行即停", async ({ page, request }) => {
  const at = await book(page, request, [
    value(0,1,"任务01"), value(3,1,"保留"), ...[0,1,2,3,4,6].map(r => value(r,0,r)),
  ]);
  await cell(page,0,1).click();
  await handle(page).dblclick();
  const result = await at(3);
  expect([1,2,3,4].map(r => result(r,1))).toEqual(["任务02","任务03","保留",undefined]);
  await cell(page,3,1).click();
  await handle(page).dblclick();
  const second = await at(4);
  expect([4,5,6].map(r => second(r,1))).toEqual(["保留",undefined,undefined]);
});

test("单元格键入等号、鼠标选区、Ctrl+Enter 按选区换算引用，普通回车只写首格", async ({ page, request }) => {
  const at = await book(page,request,[value(0,0,10),value(1,0,20),value(2,0,30),value(3,0,40)]);
  await select(page,0,1,2,1);
  await page.keyboard.type("=SUM(");
  await cell(page,0,0).dragTo(cell(page,1,0));
  const grid = page.locator(".ss-grid__editor");
  await expect(grid).toHaveValue("=SUM(A1:A2");
  await grid.press("Control+Enter");
  const filled = await at(3);
  expect([0,1,2].map(r => filled(r,1))).toEqual(["=SUM(A1:A2)","=SUM(A2:A3)","=SUM(A3:A4)"]);
  await expect(cell(page,2,1)).toHaveText("70");
  await select(page,0,2,2,2);
  await page.keyboard.type("9");
  await grid.press("Enter");
  const single = await at(4);
  expect([single(0,2), single(1,2)]).toEqual([9, undefined]);
});

test("公式栏反向选择与多块选区统一输入，按一次撤销整批恢复", async ({ page, request }) => {
  const at = await book(page,request,[value(0,0,10),value(1,0,20),value(2,0,30)]);
  await select(page,2,1,0,1);
  await cell(page,2,3).click({ modifiers:["Control"] });
  const bar = page.getByRole("textbox",{name:"公式栏"});
  await bar.fill("=$A3+$A$1");
  await bar.press("Control+Enter");
  const filled = await at(3);
  expect([filled(2,3), filled(0,1), filled(1,1), filled(2,1), filled(2,2)])
    .toEqual(["=$A3+$A$1","=$A1+$A$1","=$A2+$A$1","=$A3+$A$1",undefined]);
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  const restored = await at(4);
  expect([restored(0,1), restored(2,3)]).toEqual([undefined,undefined]);
});

test("快捷键向下和向右，效率工具向上、向左，边界不越界", async ({ page, request }) => {
  const at = await book(page,request,[value(0,0,10),value(3,3,42)]);
  await page.keyboard.press("Control+d");
  await expect(page.getByText(/已到工作表边界/)).toBeVisible();
  await select(page,0,0,2,0);
  await page.keyboard.press("Control+d");
  expect((await at(3))(2,0)).toBe(10);
  await cell(page,2,1).click();
  await page.keyboard.press("Control+r");
  expect((await at(4))(2,1)).toBe(10);
  await page.getByRole("tab",{name:"效率工具"}).click();
  for (const [row, col, dir, revision] of [[1,3,"向上填充",5],[3,1,"向左填充",6]] as const) {
    await select(page,row,col,3,3);
    await page.getByRole("button",{name:"填充",exact:true}).click();
    await page.getByRole("menuitem",{name:dir}).click();
    expect((await at(revision))(row,col)).toBe(42);
  }
});

test("跨只读目标时整批拒绝，离开输入框不隐式提交来源", async ({ browser, request }) => {
  const id = await create(request,"按行保护与批量输入");
  await save(request,id,1,[value(0,0,11), value(2,0,33)]);
  const url = root(id);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const range = {startRow:2,endRow:2,startColumn:0,endColumn:1};
  const rules = [{ sheetId, range, defaultAccess:"view", members:{} }];
  expect((await request.put(url+"/spreadsheet-protections", { data: {expectedRevision:2,expectedVersion:0,rules} })).ok()).toBeTruthy();
  const p = await browser.newPage(sheetSession("writer"));
  try {
    await p.goto("/?doc="+id);
    await select(p,0,0,2,0);
    await p.keyboard.type("5");
    const input = p.locator(".ss-grid__editor");
    await input.press("Control+Enter");
    await expect(p.getByText(/目标区域包含只读/)).toBeVisible();
    await expect(input).toHaveValue("5");
    await cell(p,0,2).click();
    await expect(cell(p,0,0)).toHaveText("11");
    await expect(cell(p,2,0)).toHaveText("33");
    await p.reload();
    await expect(cell(p,2,0)).toHaveText("33");
    expect((await (await request.get(url+"/snapshot")).json()).artifact.revision).toBe(2);
  } finally { await p.close(); }
});

test("名单模式中本行也不能作为填充来源，其他行内容持续隐藏", async ({ browser, request }) => {
  const id = await create(request,"名单与公式填充隔离");
  await save(request,id,1,[value(0,0,"本行"),value(1,0,"他人行")]);
  const url = root(id);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assignments = [{ row:0,userId:"writer" }];
  expect((await request.patch(url+"/spreadsheet-protections", {data:{
    sheetId, column:0, enabled:true, wholeRow:true, expectedVersion:0, expectedRevision:2, assignments,
  }})).ok()).toBeTruthy();
  const p = await browser.newPage(sheetSession("writer"));
  try {
    await p.goto("/?doc="+id);
    await expect(cell(p,0,0)).toHaveText("本行");
    await cell(p,0,1).click();
    await p.keyboard.press("Control+r");
    await expect(p.getByText(/隐私填写区域仅支持逐格输入/)).toBeVisible();
    await expect(cell(p,0,1)).toHaveText("");
    await expect(cell(p,1,0)).toHaveAttribute("data-access","hidden");
    await expect(cell(p,1,0)).toHaveText("");
    expect((await (await request.get(url+"/snapshot")).json()).artifact.revision).toBe(2);
  } finally { await p.close(); }
});

test("批量输入期间协作者改写目标，保留远端值及本地草稿", async ({ page, request }) => {
  const id = await create(request, "填充时远端更新");
  await save(request, id, 1, [value(0,0,11)]);
  await page.goto("/?doc=" + id);
  await select(page,0,0,2,0);
  await page.keyboard.type("99");
  const input = page.locator(".ss-grid__editor");
  await expect(input).toHaveValue("99");
  await save(request,id,2,[value(2,0,42)]);
  await expect(cell(page,2,0)).toHaveText("42", {timeout:15000});
  await input.press("Control+Enter");
  await expect(page.getByText(/编辑期间工作表已变化/)).toBeVisible();
  await expect(input).toHaveValue("99");
  await input.press("Escape");
  await expect(cell(page,0,0)).toHaveText("11");
  await expect(cell(page,2,0)).toHaveText("42");
  expect((await (await request.get(root(id)+"/snapshot")).json()).artifact.revision).toBe(3);
});
