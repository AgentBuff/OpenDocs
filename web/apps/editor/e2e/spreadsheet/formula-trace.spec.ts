import { expect, type Page, type APIRequestContext } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { sheetSession } from "../support/sheetIdentity.js";

const root = "http://127.0.0.1:8788/api/artifacts/";
const cell = (page:Page,row:number,column=0) => page.locator('[data-cell="'+row+':'+column+'"]');
const set = (row:number,column:number,value:unknown,sheetId="sheet-1")=>({type:"setCell",row,column,value,sheetId});
async function seed(request:APIRequestContext,page:Page,id:string,commands:Record<string,unknown>[]) {
  const transactionId=crypto.randomUUID();
  const response=await request.post(root+id+"/transactions",{
    headers:{"if-match":'"1"',"x-transaction-id":transactionId},
    data:{protocolVersion:1,transactionId,intentId:crypto.randomUUID(),artifactId:id,actorId:"test",origin:"local",baseRevision:1,
      commands:commands.map(payload=>({commandId:crypto.randomUUID(),typeId:"spreadsheet."+payload.type,payload}))},
  });
  expect(response.ok(),await response.text()).toBeTruthy();
  await page.reload();
  await expect(page.locator(".ss__status")).toContainText("revision 2");
  await cell(page,0).click();
}

const fx=(row:number,column:number,formula:string,sheetId="sheet-1")=>({type:"setCell",row,column,formula,sheetId});
const panel=(page:Page)=>page.getByRole("complementary",{name:"公式追踪"});
const button=(page:Page,name:string)=>panel(page).getByRole("button",{name,exact:true});
const tab=(page:Page)=>page.getByRole("tab",{name:"公式",exact:true});
const trace=(page:Page,name:string)=>page.locator(".ssr__formula-bar").getByRole("button",{name,exact:true});
const lines=(page:Page)=>page.locator("[data-trace-line]");
const status=(page:Page)=>panel(page).getByRole("status");

test("从区域合计逐级查到明细，箭头方向正确，收起、单独查看和移除不写入",async({request,page,sheet},info)=>{
  await page.setViewportSize({width:1320,height:840});
  await seed(request,page,sheet.id,[
    set(0,0,"产品"),set(0,1,"数量"),set(0,2,"单价"),set(0,3,"销售额"),set(0,5,"含税合计"),
    set(1,0,"铅笔"),set(2,0,"笔记本"),set(3,0,"文件夹"),
    set(1,1,20),set(2,1,15),set(3,1,10),set(1,2,2),set(2,2,12),set(3,2,8),
    fx(1,3,"=B2*C2"),fx(2,3,"=B3*C3"),fx(3,3,"=B4*C4"),fx(5,3,"=SUM(D2:D4)"),
    set(5,0,"销售额合计"),set(7,0,"税率"),set(7,1,0.06),fx(1,5,"=D6*(1+B8)"),
    {type:"setFreezePane",sheetId:"sheet-1",rows:1,columns:2},
  ]);
  await cell(page,1,5).click();
  await tab(page).click();
  await trace(page,"追踪引用").click();
  await expect(status(page)).toContainText("2 条引用关系");
  await expect(lines(page)).toHaveCount(2);
  await trace(page,"追踪引用").click();
  await expect(status(page)).toContainText("3 条引用关系");
  await expect(lines(page)).toHaveCount(3);
  await page.mouse.move(0,0);
  await page.screenshot({path:info.outputPath("formula-trace.png")});
  await button(page,"展开一级").click();
  await expect(status(page)).toContainText("9 条引用关系");
  await expect(button(page,"展开一级")).toBeDisabled();
  await button(page,"=B2*C2").first().click();
  await expect(lines(page)).toHaveCount(1);
  const path=lines(page).first();
  const stops=await path.evaluate((e:SVGPathElement)=>{
    const pt=(n:number)=>e.getPointAtLength(n).matrixTransform(e.getScreenCTM()!);
    return [pt(0),pt(e.getTotalLength())].map(({x,y})=>({x,y}));
  });
  for (const [i,col] of [1,3].entries()) {
    const b=(await cell(page,1,col).boundingBox())!;
    expect(stops[i].x).toBeGreaterThan(b.x);
    expect(stops[i].x).toBeLessThan(b.x+b.width);
    expect(stops[i].y).toBeGreaterThan(b.y);
    expect(stops[i].y).toBeLessThan(b.y+b.height);
  }
  await button(page,"显示全部箭头").click();
  await expect(lines(page)).toHaveCount(9);
  await button(page,"收起一级").click();
  await expect(lines(page)).toHaveCount(3);
  await trace(page,"移去箭头").click();
  await expect(panel(page)).toHaveCount(0);
  await expect(lines(page)).toHaveCount(0);
  expect((await sheet.read()).revision).toBe(2);
  for (const label of ["追踪引用","移去箭头"]) checkedControl("表格","公式",label);
});

test("工作簿名称、跨表及空行反向追踪跳到实际单元格",async({request,page,sheet})=>{
  await seed(request,page,sheet.id,[
    {type:"createSheet",id:"detail",name:"销售 明细"},set(1200,2,18,"detail"),set(1201,2,24,"detail"),
    {type:"editNamedRange",before:null,after:{name:"Sales",sheetId:"detail",scopeSheetId:null,
      range:{startRow:1200,startColumn:2,endRow:1201,endColumn:2}}},
    fx(0,0,"=SUM(Sales)"),fx(2,1,"=A1*2"),fx(4,1,"=SUM(D:D)"),
  ]);
  await page.keyboard.press("Control+[");
  await expect(lines(page)).toHaveAttribute("data-trace-line","external");
  await button(page,"销售 明细!C1201:C1202").click();
  await expect(cell(page,1200,2)).toHaveText("18");
  await expect(cell(page,1201,2)).toHaveClass(/is-selected/);
  await button(page,"从 销售 明细!C1201 重新追踪").click();
  await button(page,"从属单元格").click();
  await expect(status(page)).toContainText("1 条从属关系");
  await button(page,"展开一级").click();
  await button(page,"Sheet 1!B3").click();
  await expect(cell(page,2,1)).toHaveText("84");
  await cell(page,7,3).click();
  await tab(page).click();
  await trace(page,"追踪从属").click();
  await expect(button(page,"Sheet 1!B5")).toBeVisible();
  checkedControl("表格","公式","追踪从属");
  await cell(page,7,3).click();
  await page.keyboard.press("Escape");
  await expect(panel(page)).toHaveCount(0);
  expect((await sheet.read()).revision).toBe(2);
});

test("动态引用随输入变化，循环引用有限展开并提示",async({request,page,sheet})=>{
  await seed(request,page,sheet.id,[set(0,0,"B2"),set(1,1,7),set(2,1,8),fx(0,2,"=INDIRECT(A1)"),fx(1,3,"=E2"),fx(1,4,"=D2")]);
  await cell(page,0,2).click();
  await page.keyboard.press("Control+[");
  await expect(button(page,"Sheet 1!B2")).toBeVisible();
  await cell(page,0,0).dblclick();
  await page.locator(".ss-grid__editor").fill("B3");
  await page.keyboard.press("Enter");
  await expect(button(page,"Sheet 1!B3")).toBeVisible();
  await expect(button(page,"Sheet 1!B2")).toHaveCount(0);
  await cell(page,1,3).click();
  await page.keyboard.press("Control+[");
  await button(page,"展开一级").click();
  await expect(panel(page)).toContainText("循环引用");
  await expect(button(page,"展开一级")).toBeDisabled();
  await expect(page.locator('[data-trace-line="error"]')).toHaveCount(2);
});

test("改成按名单分配整行后立即移除旧箭头、公式与追踪权限",async({request,browser,page,sheet})=>{
  const url=root+sheet.id;
  await seed(request,page,sheet.id,[set(0,0,1),set(1,0,2),fx(1,1,"=A2+87654")]);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await cell(peer,1,1).click();
    await tab(peer).click();
    await trace(peer,"追踪引用").click();
    await expect(panel(peer)).toContainText("87654");
    const result=await request.patch(url+"/spreadsheet-protections",{data:{expectedVersion:0,expectedRevision:2,
      sheetId:"sheet-1",column:0,wholeRow:true,enabled:true,assignments:[{row:0,userId:"writer"}]}});
    expect(result.ok(),await result.text()).toBeTruthy();
    await expect(cell(peer,1,1)).toHaveAttribute("data-access","hidden");
    await expect(panel(peer)).toHaveCount(0);
    await expect(lines(peer)).toHaveCount(0);
    await expect(peer.locator("body")).not.toContainText("87654");
    await tab(peer).click();
    await expect(trace(peer,"追踪引用")).toBeDisabled();
    checkedGuard("表格","公式","追踪引用");
  } finally {await peer.close();}
});

test("直接双击箭头可以跳转，单击和拖选仍交给网格",async({request,page,sheet})=>{
  await seed(request,page,sheet.id,[set(0,0,9),fx(0,4,"=A1+1")]);
  await cell(page,0,4).click();
  await page.keyboard.press("Control+[");
  await expect(lines(page)).toHaveCount(1);
  const pt=await lines(page).evaluate((p:SVGPathElement)=>{
    const {x,y}=p.getPointAtLength(p.getTotalLength()/2).matrixTransform(p.getScreenCTM()!);
    return {x,y};
  });
  await page.mouse.dblclick(pt.x,pt.y);
  await expect(cell(page,0)).toHaveClass(/is-active/);
  await expect(page.locator(".ss-grid__editor")).toHaveCount(0);
  await sheet.select(0,1,1,3);
  await expect(page.locator(".ss-grid__cell.is-selected")).toHaveCount(6);
});

test("定位条件沿命名区域和中间公式找出多级引用与反向从属",async({request,page,sheet})=>{
  await seed(request,page,sheet.id,[set(0,0,3),set(1,0,5),
    {type:"editNamedRange",before:null,after:{name:"Sales",sheetId:"sheet-1",scopeSheetId:null,
      range:{startRow:0,startColumn:0,endRow:1,endColumn:0}}},fx(0,2,"=SUM(Sales)"),fx(0,4,"=C1+1")]);
  for (const [col,name,direct,all] of [[4,"引用单元格","C1","A1:A2、C1"],[0,"从属单元格","C1","C1、E1"]] as const) {
    await cell(page,0,col).click();
    await page.keyboard.press("Control+g");
    const dialog=page.getByRole("dialog",{name:"查找替换"});
    await dialog.getByRole("button",{name,exact:true}).click();
    await expect(dialog.getByRole("status")).toContainText(direct);
    await dialog.getByLabel("包含间接引用",{exact:false}).check();
    await expect(dialog.getByRole("status")).toContainText(all);
    await dialog.getByRole("button",{name:"选中全部"}).click();
    await expect(page.locator(".ss-grid__cell.is-selected")).toHaveCount(col ? 3:2);
  }
});

test("只读成员在窄屏追踪公式，协作者修改后旧关系清除",async({request,page,sheet,browser},info)=>{
  await seed(request,page,sheet.id,[set(0,0,22),set(1,0,18),fx(0,2,"=A1+8")]);
  expect((await request.put(root+sheet.id+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const peer=await browser.newPage({...sheetSession("reader"),viewport:{width:390,height:844}});
  try {
    await peer.goto("/?doc="+sheet.id);
    await cell(peer,0,2).click();
    await peer.getByRole("button",{name:"公式追踪",exact:true}).click();
    await expect(button(peer,"Sheet 1!A1")).toBeVisible();
    await expect(cell(peer,0,2)).toBeInViewport();
    await peer.screenshot({path:info.outputPath("trace-reader.png")});
    await cell(page,0,2).dblclick();
    await page.locator(".ss-grid__editor").fill("=A2+7");
    await page.keyboard.press("Enter");
    await expect(button(peer,"Sheet 1!A2")).toBeVisible({timeout:10000});
    await expect(button(peer,"Sheet 1!A1")).toHaveCount(0);
    await button(peer,"Sheet 1!A2").click();
    await expect(cell(peer,1,0)).toHaveClass(/is-active/);
    await expect(peer.locator(".ss-grid__editor")).toHaveCount(0);
  } finally {await peer.close();}
});

test("超过 32 层时定位不截断；超多从属关系提示缩小范围，关闭不写入",async({page,sheet,request})=>{
  await seed(request,page,sheet.id,[set(0,0,1),set(0,2,7),
    ...Array.from({length:34},(_,r)=>fx(r+1,0,"=A"+(r+1)+"+1")),
    ...Array.from({length:2049},(_,r)=>fx(r,3,"=$C$1+1")),
  ]);
  await cell(page,0,0).click();
  await page.keyboard.press("Control+g");
  const dialog=page.getByRole("dialog",{name:"查找替换"});
  await dialog.getByRole("button",{name:"从属单元格",exact:true}).click();
  await expect(dialog.getByRole("status")).toContainText("A2");
  await dialog.getByLabel("包含间接引用",{exact:false}).check();
  await expect(dialog.getByRole("status")).toContainText("超过 32 层");
  await expect(dialog.getByRole("button",{name:"选中全部"})).toBeDisabled();
  await dialog.getByRole("button",{name:"取消",exact:true}).click();
  await expect(cell(page,0,0)).toHaveClass(/is-active/);
  await cell(page,0,2).click();
  await page.keyboard.press("Control+]");
  await expect(status(page)).toContainText("引用关系过多");
  await expect(lines(page)).toHaveCount(0);
  await button(page,"移去所有追踪箭头").click();
  expect((await sheet.read()).revision).toBe(2);
});
