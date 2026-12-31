import { expect, type Page } from "@playwright/test";
import { sheetHeaders, sheetSession } from "../support/sheetIdentity.js";
import { test } from "./ribbon-fixture.js";

const root = "http://127.0.0.1:8788/api/artifacts/";
const privacy = (page: Page) => page.getByRole("toolbar", {name:"协作"}).getByRole("button", {name:"隐私填写", exact:true});
const cell = (page: Page, row: number, column: number) => page.locator('[data-cell="'+ row + ':' + column +'"]');

test("先锁后分享，按账号列核对分配，未匹配、只读账号与公式不授权，填写进度定位空白", async ({sheet,page,request,browser}, info) => {
  const url = root + sheet.id;
  const dialog = page.getByRole("dialog",{name:"隐私填写"});
  const confirm = dialog.getByLabel(/已核对名单/);
  const policy = async () => (await (await request.get(url+"/spreadsheet-protections")).json()).privateColumns[0];
  for (const [i,value] of ["writer","writer","second","writer","reader","未知账号",'="writer"',"123"].entries()) await sheet.write(value,i);
  await sheet.write("0",1,1);
  await sheet.write("10",3,1);
  await sheet.write("11",3,2);
  await sheet.write("其他部门的内容",2,3);
  const revision = (await sheet.read()).revision;
  await page.getByRole("tab",{name:"协作"}).click();
  await privacy(page).click();
  await dialog.getByLabel("按名单分配整行").check();
  await dialog.getByLabel("首行是公开表头，协作者只读").check();
  await dialog.getByLabel("仅允许填写指定列").check();
  await dialog.getByLabel("可填写列",{exact:true}).fill("B:C");
  await confirm.check();
  await dialog.getByText("开启隐私填写").click();
  await expect(dialog).toBeHidden();
  for (const who of ["writer","second","reader"]) {
    expect((await request.put(url+"/collaborators/"+who,{data:{role:who==="reader"?"viewer":"editor"}})).status()).toBe(204);
  }
  const writer = await browser.newPage(sheetSession("writer"));
  try {
    await writer.goto("/?doc="+sheet.id);
    await expect(writer.getByText("尚未分配填写行")).toBeVisible();
    await privacy(page).click();
    await confirm.check();
    await dialog.getByText("从账号列分配").click();
    const source = dialog.getByLabel("账号列或范围",{exact:true});
    await source.fill("A1:B3");
    await expect(dialog.getByRole("alert")).toContainText("连续单列");
    await source.fill("A");
    await source.press("Enter");
    await expect(dialog.getByText("保存名单")).toBeDisabled();
    const panel = dialog.getByRole("region",{name:"从账号列分配"});
    await expect(panel).toContainText("可添加 3 行，跳过 4 行");
    await expect(panel).toContainText("A5 · 未匹配");
    await expect(panel).toContainText("A7 · 公式");
    await expect(panel).toContainText("A8 · 非文本");
    await expect(panel).not.toContainText("未知账号");
    await panel.getByLabel(/选择全部匹配行/).check();
    await panel.getByLabel(/A3.*second/).uncheck();
    await panel.getByText("加入名单（2）").click();
    await expect(dialog.getByLabel("分配名单")).toHaveValue("2\twriter\n4\twriter");
    await expect(confirm).not.toBeChecked();
    expect((await policy()).assignments).toEqual([]);
    await dialog.getByText("从账号列分配").click();
    await source.fill("A2:A4");
    await expect(panel).toContainText("可添加 1 行，跳过 2 行");
    await panel.getByLabel(/A3.*second/).check();
    await panel.getByText("加入名单（1）").click();
    await expect(dialog).toContainText("新增 3 行，改派 0 行，收回 0 行");
    await confirm.check();
    await dialog.getByText("保存名单").click();
    await expect(dialog).toBeHidden();
    expect((await policy()).assignments).toEqual([{row:1,userId:"writer"},{row:2,userId:"second"},{row:3,userId:"writer"}]);
    await expect(cell(writer,1,0)).toHaveAttribute("data-access","view",{timeout:15000});
    await expect(cell(writer,1,1)).toHaveAttribute("data-access","edit");
    await expect(cell(writer,2,3)).toHaveAttribute("data-access","hidden");
    const snapshot=await request.get(url+"/snapshot",{headers:sheetHeaders("writer")});
    expect(snapshot.ok()).toBeTruthy();
    expect(await snapshot.text()).not.toContain("其他部门的内容");
    const next = writer.getByRole("button", {name:"下一处空白"});
    await next.click();
    await expect(cell(writer,1,2)).toHaveClass(/is-active/);
    await cell(writer,3,2).click();
    await next.click();
    await expect(cell(writer,1,2)).toHaveClass(/is-active/);
    await privacy(page).click();
    await dialog.getByText("查看填写进度").click();
    const progress = dialog.getByRole("region",{name:"填写进度"});
    await expect(progress.getByText("未填 1",{exact:true})).toBeVisible();
    await expect(progress.getByText("部分已填 1",{exact:true})).toBeVisible();
    await expect(progress.getByText("已填满 1",{exact:true})).toBeVisible();
    await expect(progress).not.toContainText("其他部门的内容");
    await progress.getByText("未填 1",{exact:true}).click();
    await expect(progress.getByText("定位 B3")).toBeVisible();
    await expect(progress.getByText("定位 C2")).toHaveCount(0);
    await progress.getByText("全部",{exact:true}).click();
    await progress.getByLabel("按账号筛选进度").fill("wri");
    await expect(progress.getByText("定位 B3")).toHaveCount(0);
    await dialog.screenshot({path:info.outputPath("progress.png")});
    await progress.getByRole("button",{name:"定位空白 C2"}).click();
    await expect(dialog).toBeHidden();
    await expect(sheet.cell(1,2)).toHaveClass(/is-active/);
    expect((await sheet.read()).revision).toBe(revision);
    await cell(writer,1,2).dblclick();
    const input = writer.locator(".ss-grid__editor");
    await input.fill("75");
    await expect(next).toBeDisabled();
    await input.press("Enter");
    await expect(sheet.cell(1,2)).toHaveText("75",{timeout:15000});
    await next.click();
    await expect(writer.getByText("本人当前可见的填写行中没有可填空白格。")).toBeVisible();
    await privacy(page).click();
    await dialog.getByText("查看填写进度").click();
    await expect(progress.getByText("已填满 2",{exact:true})).toBeVisible();
  } finally { await writer.close(); }
});

test("窄屏核对账号列，已分配行不可被覆盖，工作表变化后旧预览不再可用",async({sheet, page, request, browser},info)=>{
  const url = root + sheet.id;
  await sheet.write("second",1);
  await sheet.write("writer",2);
  const { revision } = await sheet.read();
  for (const user of ["second","writer"]) {
    expect((await request.put(url+"/collaborators/"+user,{data:{role:"editor"}})).status()).toBe(204);
  }
  const assignments=[{row:1,userId:"writer"}];
  expect((await request.patch(url+"/spreadsheet-protections",{data:{enabled:true,wholeRow:true,sheetId:"sheet-1",
    column:0,assignments,expectedVersion:0,expectedRevision:revision}})).ok()).toBeTruthy();
  await page.getByRole("tab",{name:"协作"}).click();
  await privacy(page).click();
  await page.setViewportSize({width:390,height:720});
  const dialog=page.getByRole("dialog",{name:"隐私填写"});
  await dialog.getByLabel("分配名单").fill("2\tsecond");
  await expect(dialog).toContainText("改派 1 行");
  await dialog.getByLabel("分配名单").fill("");
  await expect(dialog).toContainText("收回 1 行");
  await dialog.getByText("从账号列分配").click();
  await dialog.getByLabel("账号列或范围",{exact:true}).fill("a");
  await expect(dialog).toContainText("A2 · 已分配");
  await expect(dialog).toContainText("可添加 1 行，跳过 1 行");
  await dialog.getByLabel(/选择全部匹配行/).check();
  expect(await dialog.evaluate(el=>el.scrollWidth <= el.clientWidth+1)).toBe(true);
  await dialog.screenshot({path:info.outputPath("narrow-preview.png")});
  const peer = await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await cell(peer,1,1).dblclick();
    const input=peer.locator(".ss-grid__editor");
    await input.fill("25");
    await input.press("Enter");
    await expect(dialog.getByRole("alert")).toContainText("工作表已更新",{timeout:15000});
    await expect(dialog.getByText("加入名单（1）")).toHaveCount(0);
    await expect(dialog.getByText("保存名单")).toBeDisabled();
    expect((await (await request.get(url+"/spreadsheet-protections")).json()).privateColumns[0].assignments).toEqual(assignments);
  } finally { await peer.close(); }
});
