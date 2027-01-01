import { expect, type Page, type APIRequestContext } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

function collaborator(user:string,baseURL:string|undefined) {
  const session=sheetSession(user);
  if (baseURL) session.storageState.origins[0].origin=new URL(baseURL).origin;
  return session;
}
const root = "http://127.0.0.1:8788/api/artifacts/";
const panel = (page:Page) => page.getByRole("dialog",{name:"查找替换"});
const address=(page:Page)=>panel(page).getByLabel("引用位置",{exact:true});
const status = (page:Page) => panel(page).getByRole("status");
const button = (page:Page,name:string) => panel(page).getByRole("button",{name,exact:true});
const cell = (page:Page,row:number,column=0) => page.locator('[data-cell="'+row+':'+column+'"]');
const choose = async (page:Page,label:string,name:string)=>{
  await page.getByRole("combobox",{name:label,exact:true}).click();
  await page.getByRole("option",{name,exact:true}).click();
};
const set = (row:number,column:number,value:unknown,sheetId="sheet-1")=>({type:"setCell",row,column,value,sheetId});
async function seed(request:APIRequestContext,page:Page,id:string,commands:Record<string,unknown>[]) {
  const transactionId=crypto.randomUUID();
  const response=await request.post(root+id+"/transactions",{
    headers:{"if-match":'"1"',"x-transaction-id":transactionId},
    data:{protocolVersion:1,transactionId,intentId:crypto.randomUUID(),artifactId:id,actorId:"test",origin:"local",baseRevision:1,
      commands:commands.map(payload=>({commandId:crypto.randomUUID(),typeId:"spreadsheet."+payload.type,payload:{sheetId:"sheet-1",...payload}}))},
  });
  expect(response.ok(),await response.text()).toBeTruthy();
  await page.reload();
  await expect(page.locator(".ss__status")).toContainText("revision 2");
  await cell(page,0).click();
}
async function snapshot(request:APIRequestContext,id:string) {
  return (await (await request.get(root+id+"/snapshot")).json()).artifact;
}

const open=async(page:Page,shortcut="Control+g")=>{
  await page.keyboard.press(shortcut);
  await expect(address(page)).toBeFocused();
};
const select=async(page:Page)=>{
  await button(page,"选中全部").click();
  await expect(panel(page)).toHaveCount(0);
};
const jump=async(page:Page,ref:string)=>{
  await open(page);
  await address(page).fill(ref);
  await address(page).press("Enter");
  await expect(panel(page)).toHaveCount(0);
};
const active=(page:Page)=>page.locator(".ss-grid__cell.is-active");
const selected=(page:Page)=>page.locator(".ss-grid__cell.is-selected");
const multi=(page:Page)=>page.getByRole("group",{name:"多区域选区"}).locator("strong");

test("选中空值批量填空并统一撤销，不碰零、空格、公式空串及展开结果",async({request,page,sheet},info)=>{
  await page.setViewportSize({width:1280,height:840});
  const formula=(row:number,column:number,formula:string)=>({type:"setCell",row,column,formula});
  await seed(request,page,sheet.id,[
    set(0,0,"区域"),set(0,1,"本月"),set(0,2,"上月"),set(0,3,"目标"),set(0,4,"备注"),
    set(1,0,"华东"),set(2,0,"华南"),set(3,0,"华北"),set(4,0,"西部"),
    set(1,1,0),set(1,2,960),set(2,2,780),set(3,1,1200),set(4,1,850),
    formula(1,3,"=SEQUENCE(4,1,900,100)"),formula(1,4,'=IF(1=1,"","有值")'),
    set(2,4," "),set(3,4,"已核对"),set(4,4,"待复核"),
    {type:"formatRange",range:{startRow:2,endRow:2,startColumn:1,endColumn:1},style:{font:{bold:true}}},
  ]);
  await sheet.select(1,1,4,4);
  await sheet.button("查找").click();
  await panel(page).getByRole("tab",{name:"定位条件"}).click();
  await button(page,"空值").click();
  await expect(status(page)).toContainText("3 个单元格 · 2 个区域");
  await expect(status(page)).toContainText("B3、C4:C5");
  await expect(page.locator('[data-search="match"]')).toHaveCount(3);
  await page.screenshot({path:info.outputPath("locate-blanks.png"),animations:"disabled"});
  await select(page);
  await expect(multi(page)).toHaveAttribute("title","B3、C4:C5");
  await expect(active(page)).toHaveAttribute("data-cell","2:1");
  await expect(selected(page)).toHaveCount(3);
  await page.keyboard.type("50");
  await page.locator(".ss-grid__editor").press("Control+Enter");
  await expect(page.locator(".ss__status")).toContainText("revision 3");
  for (const [r,c] of [[2,1],[3,2],[4,2]]) await expect(cell(page,r,c)).toHaveText("50");
  await expect(cell(page,2,1)).toHaveCSS("font-weight","700");
  await expect(cell(page,1,1)).toHaveText("0");
  await expect(cell(page,4,3)).toHaveText("1200");
  await expect(cell(page,1,4)).toHaveText("");
  await sheet.button("撤销").click();
  await expect(cell(page,2,1)).toHaveText("");
  await expect(cell(page,4,2)).toHaveText("");
});

test("定位公式按计算类型筛选，引用和从属按本表地址，支持远端和快捷定位",async({page,request,sheet})=>{
  const fx=(row:number,column:number,formula:string)=>({type:"setCell",row,column,formula});
  await seed(request,page,sheet.id,[set(0,0,41),set(1,0,false),set(2,0,"42"),fx(0,1,"=A1+1"),
    fx(1,1,"=1/0"),fx(2,1,'="A1"'),fx(3,1,"=A1>0"),fx(1234,3,"=SUM(A1:A2)")]);
  await open(page,"F5");
  await button(page,"公式").click();
  await expect(status(page)).toContainText("5 个单元格");
  for(const name of ["文本","数字","逻辑值"]) await panel(page).getByLabel(name,{exact:true}).uncheck();
  await expect(status(page)).toContainText("1 个单元格");
  await select(page);
  await expect(active(page)).toHaveAttribute("data-cell","1:1");
  await jump(page,"A1");
  await open(page);
  await button(page,"从属单元格").click();
  await expect(status(page)).toContainText("B1、B4、D1235");
  await select(page);
  await expect(multi(page)).toContainText("3 个区域");
  await jump(page,"$D$1235");
  await expect(cell(page,1234,3)).toBeInViewport();
  await open(page);
  await button(page,"引用单元格").click();
  await expect(status(page)).toContainText("A1:A2");
  await select(page);
  await expect(cell(page,0)).toBeInViewport();
  await expect(selected(page)).toHaveCount(2);
  await open(page);
  await button(page,"常量").click();
  await choose(page,"定位范围","已用区域");
  await expect(status(page)).toContainText("3 个单元格");
  await panel(page).getByLabel("文本",{exact:true}).uncheck();
  await expect(status(page)).toContainText("2 个单元格");
});

test("Alt+分号排除隐藏行列，跨间隙复制粘贴仍保持二维关系",async({page,sheet,request,baseURL,context})=>{
  await context.grantPermissions(["clipboard-read","clipboard-write"],{origin:baseURL});
  await seed(request,page,sheet.id,[set(0,0,"甲"),set(0,1,"跳过列"),set(0,2,"乙"),set(1,0,"跳过行"),set(2,0,"丙"),set(2,2,"丁"),
    {type:"setRowLayout",startRow:1,endRow:1,hidden:true},{type:"setColumnLayout",columns:[{column:1,hidden:true}]}]);
  await sheet.select(0,0,2,2);
  await page.keyboard.press("Alt+Semicolon");
  await expect(multi(page)).toHaveAttribute("title","A1、C1、A3、C3");
  await page.keyboard.press("Control+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("甲\t乙\n丙\t丁");
  await cell(page,4,3).click();
  await page.keyboard.press("Control+v");
  await expect(cell(page,4,3)).toHaveText("甲");
  await expect(cell(page,4,4)).toHaveText("乙");
  await expect(cell(page,5,3)).toHaveText("丙");
  await expect(cell(page,5,4)).toHaveText("丁");
});

test("名单只显示本人区域，撤权会清除预览和匹配数量",async({browser,request,sheet,baseURL})=>{
  const url=root+sheet.id;
  await sheet.write("本人");
  await sheet.write("另一人",1);
  await sheet.write("敏感",1,1);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign=(enable:boolean)=>request.patch(url+"/spreadsheet-protections",{data:{
    expectedVersion:enable?0:1,expectedRevision:4,sheetId:"sheet-1",column:0,enabled:true,wholeRow:true,
    assignments:enable?[{row:0,userId:"writer"}]:[],
  }});
  expect((await assign(true)).ok()).toBeTruthy();
  const page=await browser.newPage(collaborator("writer",baseURL));
  try {
    await page.goto("./?doc="+sheet.id);
    await expect(cell(page,1)).toHaveAttribute("data-access","hidden");
    await cell(page,0).click();
    await open(page);
    await address(page).fill("A1:B2");
    await expect(status(page)).toContainText("A1:B1");
    await expect(page.locator("[data-search]")).toHaveCount(2);
    await button(page,"常量").click();
    await expect(status(page)).toContainText("1 个单元格");
    await expect(page.locator("[data-search]")).toHaveCount(1);
    expect((await assign(false)).ok()).toBeTruthy();
    await expect(cell(page,0)).toHaveAttribute("data-access","hidden");
    await expect(page.locator("[data-search]")).toHaveCount(0);
    await expect(page.locator(".ss-locate__summary strong")).toHaveCount(0);
    await expect(page.locator("body")).not.toContainText("敏感");
  } finally { await page.close(); }
});

test("部分只读与隐藏权限分开处理，勾选可编辑后仅修改可写区域",async({browser,request,sheet,baseURL})=>{
  const url=root+sheet.id;
  for (let i=0;i<4;i++) await sheet.write("原值",i);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const rules=["view","hidden"].map((defaultAccess,i)=>({sheetId:"sheet-1",defaultAccess,members:{},
    range:{startRow:i+1,endRow:i+1,startColumn:0,endColumn:0}}));
  expect((await request.put(url+"/spreadsheet-protections",{data:{expectedRevision:5,expectedVersion:0,rules}})).ok()).toBeTruthy();
  const page=await browser.newPage(collaborator("writer",baseURL));
  try {
    await page.goto("./?doc="+sheet.id);
    await expect(cell(page,2)).toHaveAttribute("data-access","hidden");
    await cell(page,0).click();
    await open(page);
    await button(page,"常量").click();
    await expect(status(page)).toContainText("3 个单元格");
    await panel(page).getByLabel("仅选可编辑单元格").check();
    await expect(status(page)).toContainText("A1、A4");
    await select(page);
    await expect(selected(page)).toHaveCount(2);
    await page.keyboard.type("9");
    await page.locator(".ss-grid__editor").press("Control+Enter");
    await expect.poll(async()=> (await sheet.read()).sheet.cells.map(c=>c.value)).toEqual([9,"原值","原值",9]);
  } finally {await page.close();}
});

test("只读查看者按个人筛选定位，不包含被过滤行，窄屏可操作",async({browser,request,sheet,baseURL})=>{
  const url=root+sheet.id;
  await sheet.write("部门");
  await sheet.write("人事",1);
  await sheet.write("研发",2);
  expect((await request.put(url+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const page=await browser.newPage(collaborator("reader",baseURL));
  try {
    await page.goto("./?doc="+sheet.id);
    await expect(cell(page,2)).toHaveText("研发");
    await page.getByRole("button",{name:"个人筛选",exact:true}).click();
    await page.getByRole("button",{name:"筛选 A 列"}).click();
    const filter=page.getByRole("dialog",{name:"筛选 A 列"});
    await filter.getByLabel("人事").uncheck();
    await filter.getByText("确定").click();
    await expect(cell(page,1)).toHaveCount(0);
    await page.setViewportSize({width:390,height:660});
    await cell(page,0).click();
    await page.keyboard.press("Control+g");
    const dialog=page.getByRole("dialog",{name:"查找",exact:true});
    await dialog.getByRole("button",{name:"常量",exact:true}).click();
    await expect(dialog.getByRole("status")).toContainText("A1、A3");
    await expect(dialog.getByLabel("仅选可编辑单元格")).toHaveCount(0);
    expect(await dialog.evaluate(el=>el.scrollWidth<=el.clientWidth+1)).toBeTruthy();
    await dialog.getByRole("button",{name:"选中全部"}).click();
    await expect(selected(page)).toHaveCount(2);
    await expect(page.locator("[data-search]")).toHaveCount(0);
  } finally {await page.close();}
});

test("当前数组可从展开格定位，行列差异和错误定位不覆盖输入草稿",async({page,request,sheet})=>{
  await seed(request,page,sheet.id,[set(0,0,1),set(0,1,1),set(1,0,2),set(1,1,1),
    {type:"setCell",row:0,column:3,formula:"=SEQUENCE(3,2)"},{type:"setCell",row:3,column:1,formula:"=1/0"}]);
  await expect(cell(page,2,4)).toHaveText("6");
  await cell(page,2,4).click();
  await open(page);
  await button(page,"当前数组").click();
  await expect(status(page)).toContainText("D1:E3");
  await select(page);
  await expect(selected(page)).toHaveCount(6);
  await sheet.select(0,0,1,1);
  await open(page);
  await button(page,"行内容差异").click();
  await expect(status(page)).toContainText("B2");
  await button(page,"列内容差异").click();
  await expect(status(page)).toContainText("A2");
  await button(page,"错误值").click();
  await choose(page,"定位范围","已用区域");
  await expect(status(page)).toContainText("B4");
  await select(page);
  await expect(active(page)).toHaveAttribute("data-cell","3:1");
  await page.keyboard.type("123");
  await page.keyboard.press("Control+g");
  await expect(panel(page)).toHaveCount(0);
  await expect(page.locator(".ss-grid__editor")).toHaveValue("123");
  await page.keyboard.press("Escape");
  expect((await snapshot(request,sheet.id)).revision).toBe(2);
});

test("定位多个区域后 Tab、Enter 逐格移动，支持反向和首尾循环",async({page,sheet})=>{
  await sheet.select(0,0,0,0);
  await jump(page,"A1:A2,C2,C4:D4");
  for (const [key,ref] of [["Enter","1:0"],["Enter","1:2"],["Tab","3:2"],["Tab","3:3"],["Enter","0:0"],
    ["Shift+Tab","3:3"],["Shift+Enter","3:2"],["Shift+Enter","1:2"],["Shift+Tab","1:0"]]) {
    await page.keyboard.press(key);
    await expect(active(page)).toHaveAttribute("data-cell",ref);
    await expect(selected(page)).toHaveCount(5);
  }
  await page.keyboard.press("Escape");
  await expect(selected(page)).toHaveCount(2);
});

async function nameBox(page:Page,text:string) {
  await page.getByRole("button",{name:"名称框",exact:true}).click();
  const input=page.getByRole("textbox",{name:"名称框"});
  await input.fill(text);
  await input.press("Enter");
}

test("跨表地址按目标尺寸定位，名称框支持整列、整行和多区域，越界不扩表",async({page,sheet,request})=>{
  await seed(request,page,sheet.id,[
    set(0,0,"原表"),{type:"createSheet",id:"other",name:"O'Brien 分部"},set(1200,26,"账款","other")
  ]);
  await nameBox(page,"'O''Brien 分部'!$AA$1201");
  await expect(active(page)).toHaveText("账款");
  await expect(active(page)).toBeInViewport();
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await nameBox(page,"'Sheet 1'!AA1201");
  await expect(page.getByRole("alert")).toContainText("超出现有工作表");
  await page.keyboard.press("Escape");
  await nameBox(page,"Sheet 1!B2:B3,D2");
  await expect(selected(page)).toHaveCount(3);
  await page.keyboard.press("Shift+Tab");
  await expect(active(page)).toHaveAttribute("data-cell","1:3");
  await nameBox(page,"$C:$B");
  await expect(active(page)).toHaveAttribute("data-cell","0:1");
  await expect(cell(page,3,2)).toHaveClass(/is-selected/);
  await nameBox(page,"4:3");
  await expect(active(page)).toHaveAttribute("data-cell","2:0");
  await expect(cell(page,3,2)).toHaveClass(/is-selected/);
  await expect(cell(page,4,2)).not.toHaveClass(/is-selected/);
  expect((await sheet.read()).revision).toBe(2);
});

test("跨表地址预览不切表，混合目标不可提交，确认后在目标表循环选区",async({page,sheet,request})=>{
  await seed(request,page,sheet.id,[
    set(0,0,"原表"),{type:"createSheet",id:"other",name:"销售明细"},set(0,0,"目标","other"),
    set(1200,26,42,"other"),{type:"setCell",sheetId:"other",row:0,column:4,formula:"=SEQUENCE(3,2)"}
  ]);
  await open(page);
  await address(page).fill("销售明细!AA:AA");
  await expect(status(page)).toContainText("1,201 个单元格");
  await expect(status(page)).toContainText("销售明细");
  await expect(cell(page,0)).toHaveText("原表");
  await address(page).fill("销售明细!B2,Sheet 1!C3");
  await expect(status(page)).toContainText("同一张工作表");
  await expect(button(page,"选中全部")).toBeDisabled();
  await address(page).fill("销售明细!E1:F3");
  await expect(status(page)).toContainText("6 个单元格");
  await panel(page).getByLabel("仅选可编辑单元格").check();
  await expect(status(page)).toContainText("1 个单元格");
  await expect(status(page)).toContainText("E1");
  await address(page).fill("销售明细!A1,C2,C4:D4");
  await address(page).press("Enter");
  await expect(active(page)).toHaveText("目标");
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await expect(selected(page)).toHaveCount(4);
  await page.keyboard.press("Tab");
  await expect(active(page)).toHaveAttribute("data-cell","1:2");
  await jump(page,"'Sheet 1'!A1");
  await expect(active(page)).toHaveText("原表");
  await expect(selected(page)).toHaveCount(1);
  expect((await sheet.read()).revision).toBe(2);
});

test("跨表地址只显示名单本人行，确认前撤权会清空预览",async({page,browser,request,sheet,baseURL})=>{
  await seed(request,page,sheet.id,[
    set(0,0,"原表"),{type:"createSheet",id:"detail",name:"填报"},
    set(1,0,"本人","detail"),set(2,0,"另一人敏感内容","detail")
  ]);
  const url=root+sheet.id;
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign=(enable:boolean)=>request.patch(url+"/spreadsheet-protections",{data:{
    expectedVersion:enable?0:1,expectedRevision:2,sheetId:"detail",column:0,enabled:true,wholeRow:true,
    assignments:enable?[{row:1,userId:"writer"}]:[],
  }});
  expect((await assign(true)).ok()).toBeTruthy();
  const peer=await browser.newPage(collaborator("writer",baseURL));
  try {
    await peer.goto("./?doc="+sheet.id);
    await expect(cell(peer,0)).toHaveText("原表");
    await cell(peer,0).click();
    await open(peer);
    await address(peer).fill("填报!A2:B3");
    await expect(status(peer)).toContainText("A2:B2");
    await expect(status(peer)).toContainText("2 个单元格");
    await expect(peer.locator("[data-search]")).toHaveCount(0);
    await expect(peer.getByRole("button",{name:"名称框",exact:true})).toHaveCount(0);
    expect((await assign(false)).ok()).toBeTruthy();
    await expect(peer.locator(".ss-locate__summary strong")).toHaveCount(0);
    await expect(peer.locator(".ss__sheet-tab.is-active")).toContainText("Sheet 1");
    await expect(peer.locator("body")).not.toContainText("另一人敏感内容");
    if (await panel(peer).isVisible()) await expect(button(peer,"选中全部")).toBeDisabled();
  } finally {await peer.close();}
});

test("只读跨表定位沿用目标表个人筛选，保留不连续区域",async({page,browser,sheet,request,baseURL})=>{
  await seed(request,page,sheet.id,[
    set(0,0,"部门"),set(1,0,"人事"),set(2,0,"研发"),
    {type:"createSheet",id:"other",name:"汇总"},set(0,0,"汇总页","other")
  ]);
  expect((await request.put(root+sheet.id+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(collaborator("reader",baseURL));
  try {
    await peer.goto("./?doc="+sheet.id);
    await expect(cell(peer,2)).toHaveText("研发");
    await peer.getByRole("button",{name:"个人筛选",exact:true}).click();
    await peer.getByRole("button",{name:"筛选 A 列"}).click();
    const filter=peer.getByRole("dialog",{name:"筛选 A 列"});
    await filter.getByLabel("人事").uncheck();
    await filter.getByText("确定").click();
    await expect(cell(peer,1)).toHaveCount(0);
    await peer.locator(".ss__sheet-tab").filter({hasText:"汇总"}).click();
    await expect(cell(peer,0)).toHaveText("汇总页");
    await cell(peer,0).click();
    await peer.keyboard.press("Control+g");
    const dialog=peer.getByRole("dialog",{name:"查找",exact:true});
    await dialog.getByLabel("引用位置").fill("'Sheet 1'!A1:A3");
    await expect(dialog.getByRole("status")).toContainText("A1、A3");
    await dialog.getByRole("button",{name:"选中全部"}).click();
    await expect(cell(peer,0)).toHaveText("部门");
    await expect(cell(peer,1)).toHaveCount(0);
    await expect(selected(peer)).toHaveCount(2);
    expect((await sheet.read()).revision).toBe(2);
  } finally {await peer.close();}
});

test("从名称框跨表后直接输入等号拖选求和，回车只修改目标表，刷新可回读",async({page,sheet,request})=>{
  await seed(request,page,sheet.id,[
    set(1,1,"原表不变"),{type:"createSheet",id:"detail",name:"账单"},
    set(0,0,11,"detail"),set(1,0,14,"detail")
  ]);
  await nameBox(page,"账单!B2");
  await expect(active(page)).toHaveAttribute("data-cell","1:1");
  await expect(cell(page,1)).toHaveText("14");
  await page.keyboard.type("=SUM(");
  const editor=page.locator("input.ss-grid__editor");
  await expect(editor).toHaveValue("=SUM(");
  await cell(page,0).dragTo(cell(page,1));
  await expect(editor).toHaveValue("=SUM(A1:A2");
  await editor.press("Enter");
  await expect(cell(page,1,1)).toHaveText("25");
  await expect.poll(async()=>(await sheet.read()).revision).toBe(3);
  await page.reload();
  await expect(cell(page,1,1)).toHaveText("原表不变");
  await cell(page,0).click();
  await jump(page,"账单!B2");
  await expect(active(page)).toHaveText("25");
  await expect(page.getByRole("textbox",{name:"公式栏"})).toHaveValue("=SUM(A1:A2)");
  expect((await sheet.read()).revision).toBe(3);
});
