import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const manager=(page:Page)=>page.getByRole("dialog",{name:"名称管理器",exact:true});
const launch=(page:Page)=>page.getByRole("button",{name:"打开名称管理器",exact:true}).click();
const box=(page:Page)=>page.getByRole("textbox",{name:"名称框"});
async function enter(page:Page,text:string) {
  await page.getByRole("button",{name:"名称框",exact:true}).click();
  await box(page).fill(text);
  await box(page).press("Enter");
}

test("名称框定义区域，公式跟随源数据和定义更改，跨表定位，撤销删除并严格回读 Excel", async ({page,sheet,request},info)=>{
  await sheet.write("7");
  await sheet.write("8",1);
  await sheet.select(0,0,1,0);
  await sheet.commit(()=>enter(page,"销售额"));
  await expect(page.locator(".ss__formula-cell")).toHaveText("销售额");
  await sheet.write("=SUM(销售额)",0,1);
  await expect(sheet.cell(0,1)).toHaveText("15");
  await sheet.write("11",1);
  await expect(sheet.cell(0,1)).toHaveText("18");
  await sheet.commit(()=>page.getByTitle("新建工作表").click());
  await sheet.write("=SUM(销售额)");
  await expect(sheet.cell()).toHaveText("18");
  await page.getByRole("tab",{name:"公式",exact:true}).click();
  await page.getByRole("toolbar",{name:"公式",exact:true}).getByRole("button",{name:"名称管理器",exact:true}).click();
  const panel=manager(page);
  const row=panel.getByRole("article",{name:"销售额 · 工作簿"});
  await expect(row).toContainText("Sheet 1!A1:A2");
  await panel.screenshot({path:info.outputPath("manager.png")});
  await row.getByRole("button",{name:"编辑"}).click();
  await panel.getByRole("textbox",{name:"名称",exact:true}).fill("合计金额");
  await panel.getByLabel("引用区域").fill("$A$2");
  await sheet.commit(()=>panel.getByRole("button",{name:"保存"}).click());
  await expect(sheet.cell()).toHaveText("11");
  await expect(page.getByRole("textbox",{name:"公式栏"})).toHaveValue("=SUM(合计金额)");
  await enter(page,"合计金额");
  await expect(page.locator(".ss__formula-cell")).toHaveText("合计金额");
  await expect(sheet.cell(0,1)).toHaveText("11");
  await launch(page);
  await panel.getByRole("button",{name:"删除",exact:true}).click();
  await sheet.commit(()=>panel.getByRole("button",{name:"确认删除"}).click());
  await expect(sheet.cell(0,1)).toHaveText("#REF!");
  await expect(sheet.cell(1)).toHaveText("11");
  await page.getByRole("tab",{name:"开始",exact:true}).click();
  await sheet.click("撤销");
  await expect(sheet.cell(0,1)).toHaveText("11");
  const download=await request.get(api+sheet.id+"/export/xlsx");
  expect(download.ok()).toBeTruthy();
  const result=await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"命名区域.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer:await download.body()
  }}});
  expect(result.ok(),await result.text()).toBeTruthy();
  const {id}=await result.json();
  try {
    await page.goto("/?doc="+id);
    await expect(sheet.cell(0,1)).toHaveText("11");
    await launch(page);
    await expect(panel.getByRole("article",{name:"合计金额 · 工作簿"})).toContainText("Sheet 1!A2");
  } finally {await request.delete(api+id);}
});

test("局部名称优先，重复与非法名称不写入，名称框定位地址和管理器窄屏搜索",async({page,sheet},info)=>{
  await sheet.write("2");
  await sheet.write("13",1);
  await sheet.cell().click();
  await sheet.commit(()=>enter(page,"Revenue"));
  await sheet.cell(1).click();
  await launch(page);
  const panel=manager(page);
  await panel.getByText("新建名称",{exact:true}).click();
  const save=panel.getByRole("button",{name:"保存"});
  const name=panel.getByRole("textbox",{name:"名称",exact:true});
  await name.fill("B2");
  await save.click();
  await expect(panel.getByRole("alert")).toContainText("地址");
  await name.fill("revenue");
  await save.click();
  await expect(panel.getByRole("alert")).toContainText("同名");
  expect((await sheet.read()).revision).toBe(4);
  await panel.getByLabel("作用域").selectOption("sheet-1");
  await sheet.commit(()=>save.click());
  await sheet.write("=REVENUE+1",0,1);
  await expect(sheet.cell(0,1)).toHaveText("14");
  await page.reload();
  await enter(page,"B1");
  await expect(page.getByRole("textbox",{name:"公式栏"})).toHaveValue("=REVENUE+1");
  await enter(page,"Revenue");
  await expect(page.getByRole("textbox",{name:"公式栏"})).toHaveValue("13");
  await launch(page);
  await page.setViewportSize({width:390,height:700});
  await expect(panel.getByRole("article")).toHaveCount(2);
  await panel.screenshot({path:info.outputPath("mobile.png")});
  expect(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth)).toBeTruthy();
  await panel.getByRole("searchbox").fill("A1");
  await expect(panel.getByRole("article")).toHaveCount(1);
  await panel.getByRole("button",{name:"定位"}).click();
  await expect(page.getByRole("textbox",{name:"公式栏"})).toHaveValue("2");
});

test("另一位编辑者先改定义，旧编辑窗口失效，隐私填写隐藏名称",async({sheet,page,request,browser})=>{
  test.skip(!process.env.SHEET_TEST_KEY,"需要独立测试账号");
  await sheet.commit(()=>enter(page,"合同金额"));
  expect((await request.put(api+sheet.id+"/collaborators/writer",{data:{role:"editor"}})).status()).toBe(204);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await launch(peer);
    await manager(peer).getByText("编辑",{exact:true}).click();
    await manager(peer).getByLabel("引用区域").fill("C3");
    await launch(page);
    await manager(page).getByText("编辑",{exact:true}).click();
    await manager(page).getByLabel("引用区域").fill("B2");
    await sheet.commit(()=>manager(page).getByRole("button",{name:"保存"}).click());
    await expect(manager(peer)).toBeHidden({timeout:15000});
    await launch(peer);
    await expect(manager(peer)).toContainText("Sheet 1!B2");
    expect((await request.patch(api+sheet.id+"/spreadsheet-protections",{data:{
      expectedRevision:3,expectedVersion:0,sheetId:"sheet-1",column:1,enabled:true
    }})).status()).toBe(200);
    await expect(manager(peer)).toBeHidden({timeout:15000});
    await expect(peer.getByRole("button",{name:"打开名称管理器"})).toHaveCount(0);
    await expect(peer.getByText("合同金额")).toHaveCount(0);
  } finally {await peer.close();}
});

test("公式栏和格内补全命名区域不加括号，插入行后保留名称并扩展求和", async({page,sheet},info)=>{
  await sheet.write("3");
  await sheet.write("5",1);
  await sheet.select(0,0,1,0);
  await sheet.commit(()=>enter(page,"销售数据"));
  await sheet.cell(0,1).click();
  await page.keyboard.press("=");
  const editor=page.locator("input.ss-grid__editor");
  await editor.fill("=SUM(销");
  const option=page.getByRole("option",{name:/销售数据/});
  await expect(option).toContainText("Sheet 1!A1:A2");
  await editor.press("Tab");
  await expect(editor).toHaveValue("=SUM(销售数据");
  await page.keyboard.type(")");
  await sheet.commit(()=>editor.press("Enter"));
  await expect(sheet.cell(0,1)).toHaveText("8");
  await sheet.cell(0,2).click();
  const bar=page.getByRole("textbox",{name:"公式栏"});
  await bar.fill("=AVERAGE(销售");
  await option.click();
  await expect(bar).toHaveValue("=AVERAGE(销售数据");
  await page.keyboard.type(")");
  await sheet.commit(()=>bar.press("Enter"));
  await expect(sheet.cell(0,2)).toHaveText("4");
  await sheet.cell(1).click({button:"right"});
  await sheet.commit(()=>page.getByRole("menuitem",{name:"在上方插入行",exact:true}).click());
  await sheet.write("10",1);
  await expect(sheet.cell(0,1)).toHaveText("18");
  await expect(sheet.cell(0,2)).toHaveText("6");
  await page.getByRole("button",{name:"名称框",exact:true}).click();
  const menu=page.locator(".ss-name-box__menu");
  await expect(menu).toContainText("A1:A3");
  await page.screenshot({path:info.outputPath("name-box.png")});
  await menu.getByRole("button",{name:/销售数据/}).click();
  await expect(page.locator(".ss__formula-cell")).toHaveText("销售数据");
});

test("复制工作表后局部名称指向副本，两个工作表能独立计算",async({page,sheet})=>{
  await sheet.write("21");
  await launch(page);
  const panel=manager(page);
  await panel.getByRole("button",{name:"新建名称"}).click();
  await panel.getByRole("textbox",{name:"名称",exact:true}).fill("单价");
  await panel.getByLabel("作用域").selectOption("sheet-1");
  await sheet.commit(()=>panel.getByRole("button",{name:"保存"}).click());
  await sheet.write("=单价*2",0,1);
  await expect(sheet.cell(0,1)).toHaveText("42");
  await sheet.cell(0,1).click();
  await page.keyboard.press("Control+k");
  const dialog=page.locator(".ss-link-dialog");
  await dialog.getByText("单元格 / 工作表",{exact:true}).click();
  await dialog.getByLabel("命名区域",{exact:true}).selectOption("0");
  await sheet.commit(()=>dialog.getByRole("button",{name:"插入",exact:true}).click());
  const tabs=page.locator(".ss__sheet-tab");
  await tabs.first().click({button:"right"});
  await sheet.commit(()=>page.getByRole("menuitem",{name:"复制工作表",exact:true}).click());
  await expect(tabs.last()).toHaveClass(/is-active/);
  await sheet.write("99");
  await expect(sheet.cell(0,1)).toHaveText("198");
  const jump=page.getByRole("button",{name:"跳转表内链接 B1"});
  await expect(jump).toHaveAttribute("title",/单价 · .*副本!A1/);
  await jump.click();
  await expect(tabs.last()).toHaveClass(/is-active/);
  await tabs.first().click();
  await expect(jump).toHaveAttribute("title",/单价 · Sheet 1!A1/);
  await expect(sheet.cell(0,1)).toHaveText("42");
  await launch(page);
  await expect(panel.getByRole("article")).toHaveCount(2);
  await expect(panel.getByRole("article",{name:/单价.*副本/})).toContainText("副本!A1");
});
