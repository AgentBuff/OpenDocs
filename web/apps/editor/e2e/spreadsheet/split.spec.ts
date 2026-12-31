import { expect, type Page } from "@playwright/test";
import { sheetSession } from "../support/sheetIdentity.js";
import { test } from "./ribbon-fixture.js";

const dialog = (page: Page) => page.getByRole("dialog",{name:"分列",exact:true});
const apply = (page: Page) => dialog(page).getByRole("button",{name:"执行分列"});
const dest = (page: Page) => dialog(page).getByLabel("输出起始单元格");
const approve = (page: Page) => dialog(page).getByRole("checkbox",{name:/确认覆盖/});
const root = "http://127.0.0.1:8788/api/artifacts/";
async function open(page: Page) {
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  await page.getByRole("toolbar",{name:"数据",exact:true}).getByRole("button",{name:"分列",exact:true}).click();
  await expect(dialog(page)).toBeVisible();
}

test("预览保留引号内逗号和员工编号，二次确认后整批覆盖，短行右侧不清空，一次撤销",async({sheet,page},info)=>{
  await sheet.write('001，"上海,浦东"，300');
  await sheet.write('002,北京',1);
  await sheet.write('=10+1',0,1);
  await sheet.write('保留',1,2);
  const before=await sheet.read();
  await sheet.select(0,0,1,0);
  await open(page);
  const panel=dialog(page);
  await expect(panel).toContainText("已识别逗号");
  await expect(panel.getByRole("cell",{name:"上海,浦东"})).toHaveAttribute("data-overwrite","true");
  await expect(panel).toContainText("确认覆盖 1 个已有内容的单元格（B1）");
  await expect(apply(page)).toBeDisabled();
  await approve(page).check();
  await panel.getByLabel("第 3 项格式").selectOption("text");
  await expect(approve(page)).not.toBeChecked();
  await panel.screenshot({path:info.outputPath("split-preview.png")});
  await approve(page).check();
  await page.keyboard.press("Escape");
  await expect(panel).toHaveCount(0);
  expect((await sheet.read()).revision).toBe(before.revision);
  await open(page);
  await approve(page).check();
  const after=await sheet.commit(()=>apply(page).click());
  expect(after.cells.map(c=>c.value)).toEqual(["001","上海,浦东",300,"002","北京","保留"]);
  await page.getByRole("tab",{name:"开始",exact:true}).click();
  expect(await sheet.click("撤销")).toEqual(before.sheet);
  expect(await sheet.click("重做")).toEqual(after);
  await page.reload();
  await expect(sheet.cell(0)).toHaveText("001");
  await expect(sheet.cell(1,2)).toHaveText("保留");
});

test("多列选择来源，手动多字符分隔、跳过一项、按文本写到新位置，矮窗口可提交",async({sheet,page},info)=>{
  await sheet.write("保留");
  await sheet.write("012::忽略::52",0,1);
  await sheet.write("013::忽略::11",1,1);
  await sheet.select(0,0,1,1);
  await open(page);
  await page.setViewportSize({width:540,height:510});
  const panel=dialog(page);
  await panel.getByLabel("来源列").selectOption("1");
  await panel.getByText("指定分隔符").click();
  await panel.getByLabel("逗号",{exact:true}).uncheck();
  await panel.getByLabel("自定义").fill("::");
  await dest(page).fill("D3");
  await panel.getByLabel("第 2 项格式").selectOption("skip");
  await panel.getByLabel("第 3 项格式").selectOption("text");
  await expect(panel).toContainText("D3:E4");
  await expect(apply(page)).toBeInViewport({ratio:1});
  await panel.screenshot({path:info.outputPath("narrow-preview.png")});
  const saved=await sheet.commit(()=>apply(page).click());
  expect(saved.cells.filter(c=>c.row>=2).map(c=>c.value)).toEqual(["012","52","013","11"]);
  expect(saved.cells.find(c=>c.row===0 && c.column===1)?.value).toBe("012::忽略::52");
});

test("按字符位置拆分公式结果，确认原公式覆盖，目标超限时不允许执行",async({sheet,page})=>{
  await sheet.write('="沪A001"');
  await open(page);
  await dialog(page).getByText("固定位置").click();
  await dialog(page).getByLabel("在第几个字符后断开").fill("2");
  await expect(approve(page)).toBeVisible();
  await dest(page).fill("XFD1");
  await expect(dialog(page).getByRole("alert")).toContainText("超出");
  await expect(apply(page)).toBeDisabled();
  await dest(page).fill("Z1");
  await expect(approve(page)).toHaveCount(0);
  const saved=await sheet.commit(()=>apply(page).click());
  expect(saved.cells.map(c=>c.formula ?? c.value)).toEqual(['="沪A001"',"沪A","001"]);
  await page.reload();
  await expect(sheet.cell(0)).toHaveText("沪A001");
});

test("远端更改目标时旧预览与确认失效，不覆盖新值",async({browser,page,sheet,request})=>{
  await sheet.write("项目;金额");
  await sheet.write("原有值",0,1);
  expect((await request.put(root+sheet.id+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBe(true);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await sheet.cell(0).click();
    await open(page);
    await approve(page).check();
    await peer.locator('[data-cell="0:1"]').dblclick();
    await peer.locator(".ss-grid__editor").fill("协作修改");
    await peer.keyboard.press("Enter");
    await expect(dialog(page)).toHaveCount(0);
    await expect(sheet.cell(0,1)).toHaveText("协作修改");
    await open(page);
    await expect(approve(page)).not.toBeChecked();
    await expect(apply(page)).toBeDisabled();
    expect((await sheet.read()).sheet.cells.map(c=>c.value)).toEqual(["项目;金额","协作修改"]);
  } finally { await peer.close(); }
});

test("受限编辑者不能用分列覆盖隐藏内容，换到可编辑区域能保存",async({sheet,browser,request})=>{
  await sheet.write("A|B");
  await sheet.write("隐藏内容",0,1);
  const url=root+sheet.id;
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBe(true);
  const rules=[{sheetId:"sheet-1",range:{startRow:0,endRow:0,startColumn:1,endColumn:1},defaultAccess:"hidden",members:{}}];
  expect((await request.put(url+"/spreadsheet-protections",{data:{expectedRevision:3,expectedVersion:0,rules}})).ok()).toBe(true);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await peer.locator('[data-cell="0:0"]').click();
    await open(peer);
    await expect(dialog(peer).getByRole("alert")).toContainText("不可见");
    await expect(dialog(peer)).not.toContainText("隐藏内容");
    await expect(apply(peer)).toBeDisabled();
    await dest(peer).fill("C1");
    await apply(peer).click();
    await expect(dialog(peer)).toHaveCount(0);
    await expect(sheet.cell(0,3)).toHaveText("B");
    expect((await sheet.read()).sheet.cells.map(c=>c.value)).toEqual(["A|B","隐藏内容","A","B"]);
  } finally { await peer.close(); }
});

test("分列不能把隐私列写进公开列，整行名单填写也不能转移到另一行",async({page,sheet,request,browser})=>{
  const url=root+sheet.id;
  await sheet.write("员工甲,001");
  expect((await request.patch(url+"/spreadsheet-protections",{data:{
    sheetId:"sheet-1",column:0,expectedRevision:2,expectedVersion:0,enabled:true,
  }})).ok()).toBe(true);
  await page.reload();
  await expect(page.locator('.ss-grid__colhead-cell[data-col="0"]')).toHaveAttribute("data-private","true");
  await sheet.cell(0).click();
  await open(page);
  await expect(dialog(page).getByRole("alert")).toContainText("隐私范围");
  await expect(apply(page)).toBeDisabled();
  await page.keyboard.press("Escape");
  expect((await request.patch(url+"/spreadsheet-protections",{data:{
    sheetId:"sheet-1",column:0,expectedRevision:2,expectedVersion:1,enabled:false,
  }})).ok()).toBe(true);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBe(true);
  expect((await request.patch(url+"/spreadsheet-protections",{data:{
    sheetId:"sheet-1",column:0,expectedRevision:2,expectedVersion:2,enabled:true,wholeRow:true,
    assignments:[{row:0,userId:"writer"},{row:1,userId:"writer"}],
  }})).ok()).toBe(true);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await peer.locator('[data-cell="0:0"]').click();
    await open(peer);
    await dest(peer).fill("A2");
    await expect(dialog(peer).getByRole("alert")).toContainText("原行");
    await expect(apply(peer)).toBeDisabled();
    await dest(peer).fill("A1");
    await apply(peer).click();
    await expect(dialog(peer)).toHaveCount(0);
    expect((await sheet.read()).sheet.cells.map(c=>[c.row,c.value])).toEqual([[0,"员工甲"],[0,"001"]]);
  } finally { await peer.close(); }
});

test("预览后页标出覆盖位置，最后一行违反验证时整批拒绝",async({page,sheet})=>{
  for (let i=0;i<7;i++) await sheet.write("员工"+i+",待定",i);
  await sheet.write("原内容",6,1);
  await sheet.cell(6,1).click({button:"right"});
  await page.getByRole("menuitem",{name:"数据验证",exact:true}).click();
  const validation=page.getByRole("dialog",{name:"数据验证",exact:true});
  await validation.getByRole("textbox", { name: "下拉选项", exact: true }).fill("通过\n原内容");
  await sheet.commit(()=>validation.getByText("应用验证").click());
  const before=await sheet.read();
  await sheet.select(0,0,6,0);
  await open(page);
  const panel=dialog(page);
  await expect(panel).toContainText("B7");
  await panel.getByText("下一页").click();
  await expect(panel.locator('[data-overwrite="true"]')).toHaveText("待定");
  await approve(page).check();
  await apply(page).click();
  await expect(panel.getByRole("alert")).toContainText("未完成分列");
  expect(await sheet.read()).toEqual(before);
  await dest(page).fill("D1");
  await sheet.commit(()=>apply(page).click());
  await expect(sheet.cell(6,4)).toHaveText("待定");
  await expect(sheet.cell(6,1)).toHaveText("原内容");
});

test("提交瞬间变为隐私列，仅权限版本变化也不向公开列写入",async({sheet,page,request})=>{
  await sheet.write("员工,001");
  await open(page);
  await expect(apply(page)).toBeEnabled();
  let changed=false, submitted=false;
  page.on("request",req=>{ if (req.url().endsWith("/transactions") && req.method()==="POST") submitted=true; });
  await page.route("**/"+sheet.id+"/spreadsheet-protections",async route=>{
    const response=await request.patch(root+sheet.id+"/spreadsheet-protections",{data:{
      sheetId:"sheet-1",column:0,expectedRevision:2,expectedVersion:0,enabled:true,
    }});
    changed=response.ok();
    await route.continue();
  },{times:1});
  await apply(page).click();
  await expect(dialog(page)).toHaveCount(0);
  await expect(page.locator('.ss-grid__colhead-cell[data-col="0"]')).toHaveAttribute("data-private","true");
  expect(changed).toBe(true);
  expect(submitted).toBe(false);
  const saved=await sheet.read();
  expect(saved.revision).toBe(2);
  expect(saved.sheet.cells.map(c=>c.value)).toEqual(["员工,001"]);
});
