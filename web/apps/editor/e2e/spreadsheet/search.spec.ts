import { expect, type Page, type APIRequestContext } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

const root = "http://127.0.0.1:8788/api/artifacts/";
const panel = (page:Page) => page.getByRole("dialog",{name:"查找替换"});
const query = (page:Page) => panel(page).getByLabel("查找内容",{exact:true});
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

test("跨表高亮与定位远端匹配，批量确认后统一撤销和重做，刷新保留链接",async({request,page,sheet})=>{
  await seed(request,page,sheet.id,[
    {...set(0,0,"North"),attrs:{hyperlink:"https://example.org/"}},set(2,1,"Northwind"),
    {type:"createSheet",id:"other",name:"销售明细"},set(3001,33,"North","other"),
  ]);
  await page.keyboard.press("ControlOrMeta+f");
  await query(page).fill("north");
  await expect(status(page)).toContainText("2 个匹配");
  await expect(page.locator('[data-search="match"]')).toHaveCount(2);
  await choose(page,"搜索范围","全部工作表");
  await expect(status(page)).toContainText("3 个匹配");
  await query(page).press("Shift+Enter");
  await expect(status(page)).toContainText("销售明细!AH3002");
  await expect(cell(page,3001,33)).toBeInViewport();
  await expect(cell(page,3001,33)).toHaveAttribute("data-search","current");
  await button(page,"查看全部结果").click();
  await panel(page).locator(".ss__find-hit").first().click();
  await expect(cell(page,0)).toHaveAttribute("data-search","current");
  await page.keyboard.press("Control+h");
  await panel(page).getByLabel("替换为",{exact:true}).fill("South");
  await button(page,"全部替换").click();
  await expect(panel(page)).toContainText("将替换 3 个单元格");
  await button(page,"取消").click();
  expect((await snapshot(request,sheet.id)).revision).toBe(2);
  await button(page,"全部替换").click();
  await button(page,"确认替换").click();
  await expect(status(page)).toContainText("已替换 3 个单元格");
  await expect(cell(page,0)).toHaveText("South");
  await expect(cell(page,2,1)).toHaveText("Southwind");
  await button(page,"关闭查找替换").click();
  await expect(page.locator("[data-search]")).toHaveCount(0);
  const remote=async()=> (await snapshot(request,sheet.id)).payload.data.sheets[1].cells[0].value;
  await expect.poll(remote).toBe("South");
  await sheet.button("撤销").click();
  await expect.poll(remote).toBe("North");
  await expect(cell(page,0)).toHaveText("North");
  await sheet.button("重做").click();
  await expect.poll(remote).toBe("South");
  await page.reload();
  await expect(cell(page,0)).toHaveText("South");
  await expect(cell(page,0).locator("a")).toHaveAttribute("href","https://example.org/");
  expect((await snapshot(request,sheet.id)).revision).toBe(5);
});

test("查找实际计算结果和公式原文，显示值不能覆盖公式，修改原文后重算",async({request,page,sheet})=>{
  await seed(request,page,sheet.id,[
    set(0,0,731),set(1,0,900),
    {type:"setCell",row:2031,column:2,formula:"=A1+7"},
    {type:"setCell",row:2032,column:2,formula:"=A1+7"},
    {type:"setRowLayout",startRow:2032,endRow:2032,hidden:true},
  ]);
  await page.keyboard.press("Control+h");
  await query(page).fill("738");
  await expect(status(page)).toContainText("1 个匹配");
  await query(page).press("Enter");
  await expect(cell(page,2031,2)).toHaveText("738");
  await panel(page).getByLabel("替换为",{exact:true}).fill("constant");
  await button(page,"替换").click();
  await expect(status(page)).toContainText("计算结果只读");
  expect((await sheet.read()).revision).toBe(2);
  await choose(page,"查找对象","公式");
  await query(page).fill("A1");
  await expect(status(page)).toContainText("1 个匹配");
  await panel(page).getByLabel("替换为",{exact:true}).fill("A2");
  await button(page,"替换").click();
  await expect(panel(page)).toContainText("=A1+7 → =A2+7");
  await button(page,"确认替换").click();
  await expect(cell(page,2031,2)).toHaveText("907");
  await expect.poll(async()=>(await sheet.read()).revision).toBe(3);
  const saved=(await sheet.read()).sheet.cells;
  expect(saved.map(c=>c.formula).filter(Boolean)).toEqual(["=A2+7","=A1+7"]);
});

test("多块选区和手输整列范围可查，反选和重叠地址去重，非法范围不替换",async({page,request,sheet})=>{
  await seed(request,page,sheet.id,[set(0,0,"A"),set(0,1,"A"),set(0,2,"A"),set(5,3,"A")]);
  await sheet.cell(0,2).click({modifiers:["ControlOrMeta"]});
  await sheet.button("查找").click();
  await query(page).fill("A");
  await choose(page,"搜索范围","选定区域");
  await expect(status(page)).toContainText("2 个匹配");
  await query(page).press("Enter");
  await query(page).press("Enter");
  await expect(status(page)).toContainText("C1");
  await choose(page,"搜索范围","指定范围");
  const area=panel(page).getByLabel("查找范围地址");
  await area.fill("B1:A1, B:B，D:D");
  await expect(status(page)).toContainText("3 个匹配");
  await expect(cell(page,0,2)).not.toHaveAttribute("data-search","match");
  await area.fill("A1:A0");
  await expect(status(page)).toContainText("请输入");
  await expect(button(page,"下一个")).toBeDisabled();
  await area.fill("XFE:XFE");
  await expect(status(page)).toContainText("上限");
  await query(page).press("Escape");
  await expect(panel(page)).toHaveCount(0);
});

test("名单员工仅可搜索替换本行，权限撤回时清理结果",async({browser,request,sheet})=>{
  const url=root+sheet.id;
  await sheet.write("Needle-Mine");
  await sheet.write("Needle-Other",1);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign = async (enable:boolean) => request.patch(url+"/spreadsheet-protections",{data:{
    expectedVersion:enable?0:1,expectedRevision:enable?3:4,sheetId:"sheet-1",column:0,enabled:true,wholeRow:true,
    assignments:enable?[{row:0,userId:"writer"}]:[],
  }});
  expect((await assign(true)).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(cell(peer,0)).toHaveText("Needle-Mine");
    await expect(cell(peer,1)).toHaveAttribute("data-access","hidden");
    await peer.keyboard.press("Control+h");
    await query(peer).fill("Needle");
    await expect(status(peer)).toContainText("1 个匹配");
    await button(peer,"查看全部结果").click();
    await expect(panel(peer)).not.toContainText("Other");
    await panel(peer).getByLabel("替换为",{exact:true}).fill("Done");
    await button(peer,"全部替换").click();
    await expect(status(peer)).toContainText("已替换 1 个单元格");
    await expect(cell(peer,0)).toHaveText("Done-Mine");
    expect((await sheet.read()).sheet.cells.map(c=>c.value)).toEqual(["Done-Mine","Needle-Other"]);
    await panel(peer).getByRole("button",{name:/^格式选项/}).click();
    await cell(peer,0).click();
    await button(peer,"取查找格式").click();
    await expect(button(peer,"移除查找格式")).toHaveCount(1);
    await query(peer).fill("Done");
    await expect(panel(peer)).toContainText("Done-Mine");
    expect((await assign(false)).ok()).toBeTruthy();
    await expect(cell(peer,0)).toHaveAttribute("data-access","hidden");
    await expect(peer.locator("[data-search]")).toHaveCount(0);
    await expect(peer.locator("body")).not.toContainText("Done-Mine");
    await expect(button(peer,"移除查找格式")).toHaveCount(0);
  } finally {await peer.close();}
});

test("只读成员只查个人筛选后的值，没有替换入口",async({browser,request,sheet})=>{
  await sheet.write("Team");
  await sheet.write("ID-Skip",1);
  await sheet.write("ID-Keep",2);
  expect((await request.put(root+sheet.id+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("reader"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(cell(peer,2)).toHaveText("ID-Keep");
    await peer.getByRole("button",{name:"个人筛选",exact:true}).click();
    await peer.getByRole("button",{name:"筛选 A 列"}).click();
    const filter=peer.getByRole("dialog",{name:"筛选 A 列"});
    await filter.getByLabel("ID-Skip").uncheck();
    await filter.getByText("确定").click();
    await expect(cell(peer,1)).toHaveCount(0);
    await peer.getByRole("button",{name:"查找",exact:true}).click();
    const dialog=peer.getByRole("dialog",{name:"查找",exact:true});
    await dialog.getByLabel("查找内容",{exact:true}).fill("ID-");
    await expect(dialog.getByRole("status")).toContainText("1 个匹配");
    await dialog.getByRole("button",{name:"查看全部结果"}).click();
    await expect(dialog).toContainText("ID-Keep");
    await expect(dialog).not.toContainText("ID-Skip");
    await expect(dialog.getByRole("tab",{name:"替换"})).toHaveCount(0);
  } finally {await peer.close();}
});

test("协作者修改后旧确认失效，即使命中数量相同也不覆盖",async({browser,page,request,sheet})=>{
  await sheet.write("item");
  await sheet.write("item",1);
  expect((await request.put(root+sheet.id+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(cell(peer,1)).toHaveText("item");
    await page.keyboard.press("Control+h");
    await query(page).fill("item");
    await panel(page).getByLabel("替换为",{exact:true}).fill("sold");
    await button(page,"全部替换").click();
    await expect(button(page,"确认替换")).toBeVisible();
    await cell(peer,1).dblclick();
    await peer.locator(".ss-grid__editor").fill("item-edited");
    await peer.keyboard.press("Enter");
    await expect(cell(page,1)).toHaveText("item-edited");
    await expect(button(page,"确认替换")).toHaveCount(0);
    await expect(status(page)).toContainText("重新核对");
    await expect(page.locator("[data-search]")).toHaveCount(2);
    expect((await sheet.read()).sheet.cells.map(c=>c.value)).toEqual(["item","item-edited"]);
  } finally {await peer.close();}
});

test("部分只读时整批拒绝，并允许单独替换可编辑项",async({browser,request,sheet})=>{
  const url=root+sheet.id;
  await sheet.write("Batch");
  await sheet.write("Batch",1);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const rules=[{sheetId:"sheet-1",range:{startRow:1,endRow:1,startColumn:0,endColumn:0},defaultAccess:"view",members:{}}];
  expect((await request.put(url+"/spreadsheet-protections",{data:{expectedRevision:3,expectedVersion:0,rules}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(cell(peer,1)).toHaveAttribute("data-access","view");
    await peer.keyboard.press("Control+h");
    await query(peer).fill("Batch");
    await panel(peer).getByLabel("替换为",{exact:true}).fill("Done");
    await expect(status(peer)).toContainText("2 个匹配");
    await button(peer,"全部替换").click();
    await expect(status(peer)).toContainText("A2 · 该单元格只读");
    await panel(peer).getByRole("button",{name:/^格式选项/}).click();
    await cell(peer,0).click();
    await button(peer,"取替换格式").click();
    await panel(peer).getByLabel("替换为",{exact:true}).fill("");
    await button(peer,"全部替换").click();
    await expect(status(peer)).toContainText("A2 · 该单元格只读");
    await button(peer,"移除替换格式").click();
    await panel(peer).getByLabel("替换为",{exact:true}).fill("Done");
    expect((await sheet.read()).revision).toBe(3);
    await query(peer).press("Enter");
    await button(peer,"替换").click();
    await expect(status(peer)).toContainText("已替换 1 个单元格");
    expect((await sheet.read()).sheet.cells.map(c=>c.value)).toEqual(["Done","Batch"]);
  } finally {await peer.close();}
});

test("前后跳转自动避开右上和左上角的查找结果",async({page,request,sheet})=>{
  await page.setViewportSize({width:1200,height:800});
  await seed(request,page,sheet.id,[set(2,0,"mark"),set(2,10,"mark")]);
  await page.keyboard.press("ControlOrMeta+f");
  await query(page).fill("mark");
  await expect(status(page)).toContainText("2 个匹配");
  for (const column of [10,0]) {
    await query(page).press("Shift+Enter");
    const target=cell(page,2,column);
    await expect(target).toHaveAttribute("data-search","current");
    await expect.poll(async()=>{
      const box=await panel(page).boundingBox(), dest=await target.boundingBox();
      return !!box && !!dest && (dest.x+dest.width<=box.x || dest.x>=box.x+box.width);
    }).toBe(true);
  }
});

test("名单成员替换同行公式先核对范围，跨行替换不提交，同一行确认后重算",async({browser,page,request,sheet})=>{
  await seed(request,page,sheet.id,[
    set(1,0,10),set(1,1,25),{type:"setCell",row:1,column:2,formula:"=A2*2"},
    set(2,0,17),{type:"setCell",row:2,column:2,formula:"=A3*2"},
  ]);
  const url=root+sheet.id;
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const granted=await request.patch(url+"/spreadsheet-protections",{data:{
    expectedVersion:0,expectedRevision:2,sheetId:"sheet-1",column:0,enabled:true,wholeRow:true,
    assignments:[{row:1,userId:"writer"}],
  }});
  expect(granted.status(),await granted.text()).toBe(200);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    await expect(cell(peer,1,2)).toHaveText("20");
    await expect(cell(peer,2,2)).toHaveAttribute("data-access","hidden");
    await peer.keyboard.press("Control+h");
    await choose(peer,"查找对象","公式");
    await query(peer).fill("A2");
    await expect(status(peer)).toContainText("1 个匹配");
    await panel(peer).getByLabel("替换为",{exact:true}).fill("A3");
    await button(peer,"替换").click();
    await expect(status(peer)).toContainText("整行隐私只支持本行公式");
    await expect(button(peer,"确认替换")).toHaveCount(0);
    expect((await sheet.read()).revision).toBe(2);
    await panel(peer).getByLabel("替换为",{exact:true}).fill("B2");
    await button(peer,"替换").click();
    await expect(panel(peer)).toContainText("=A2*2 → =B2*2");
    await button(peer,"确认替换").click();
    await expect(cell(peer,1,2)).toHaveText("50");
    await expect.poll(async()=>(await sheet.read()).revision).toBe(3);
    expect((await sheet.read()).sheet.cells.map(c=>c.formula).filter(Boolean)).toEqual(["=B2*2","=A3*2"]);
  } finally {await peer.close();}
});

test("按列定位、通配符与字面转义，替换前预览并保留美元符号",async({page,request,sheet},info)=>{
  await page.setViewportSize({width:1360,height:920});
  await seed(request,page,sheet.id,[
    {type:"setColumnLayout",columns:[{column:1,width:200},{column:2,width:200}]},
    set(0,0,"地区"),set(0,1,"上月"),set(0,2,"本月"),set(1,0,"华东"),set(1,1,"订单 AB-42 已签收"),
    set(1,2,"订单 AB-36 已签收"),set(2,0,"华南"),set(2,1,"订单 AB-73 待发货"),
    set(2,2,"订单 AB-09 已签收"),set(3,0,"华北"),set(3,1,"订单 AB-** 待确认"),set(3,2,"待确认"),
    {type:"setRowLayout",startRow:4,endRow:4,hidden:true},set(4,1,"订单 AB-00"),
  ]);
  await page.keyboard.press("Control+h");
  await query(page).fill("AB-??");
  await expect(status(page)).toContainText("没有找到");
  await panel(page).getByLabel("使用通配符").check();
  await expect(status(page)).toContainText("5 个匹配");
  await query(page).press("Enter");
  await query(page).press("Enter");
  await expect(status(page)).toContainText("!C2");
  await panel(page).getByLabel("按列查找").check();
  await query(page).press("Enter");
  await query(page).press("Enter");
  await expect(status(page)).toContainText("!B3");
  await button(page,"查看全部结果").click();
  await expect(panel(page).locator("mark")).toHaveCount(5);
  await page.screenshot({path:info.outputPath("search-options.png"),animations:"disabled"});
  await query(page).fill("~*~*");
  await expect(status(page)).toContainText("1 个匹配");
  await panel(page).getByLabel("替换为",{exact:true}).fill("$1");
  await button(page,"替换").click();
  await expect(panel(page)).toContainText("将替换 1 个单元格");
  await expect(panel(page)).toContainText("AB-$1");
  await button(page,"确认替换").click();
  await expect(cell(page,3,1)).toHaveText("订单 AB-$1 待确认");
});

const styled=(row:number,column:number,color:string)=>({type:"formatRange",
  range:{startRow:row,endRow:row,startColumn:column,endColumn:column},
  style:{fill:{background:color},font:{bold:true},alignment:{horizontal:"center"}}});
test("按填充颜色替换，保留空白、原值、公式和字体，整批撤销",async({page,request,sheet},info)=>{
  await page.setViewportSize({width:1360,height:960});
  await seed(request,page,sheet.id,[
    set(0,0,"部门"),set(0,1,"本月预算"),set(0,2,"下月预算"),
    set(1,0,"研发部"),set(1,1,8300),{type:"setCell",row:1,column:2,formula:"=B2+500"},
    set(2,0,"设计部"),set(2,1,5200),set(3,0,"运营部"),set(3,1,6800),set(3,2,7500),
    styled(1,1,"#fee2a5"),styled(1,2,"#fee2a5"),styled(2,2,"#fee2a5"),styled(3,2,"#a8dfcf"),
  ]);
  await cell(page,1,1).click();
  await page.keyboard.press("Control+h");
  await panel(page).getByRole("button",{name:/^格式选项/}).click();
  await button(page,"取查找格式").click();
  await expect(status(page)).toContainText("3 个匹配");
  await expect(button(page,"全部替换")).toBeDisabled();
  await cell(page,3,2).click();
  await button(page,"取替换格式").click();
  await button(page,"全部替换").click();
  await expect(panel(page)).toContainText("将替换 3 个单元格");
  await expect(panel(page)).toContainText("保留内容");
  await expect(panel(page)).toContainText("!C4");
  await page.screenshot({path:info.outputPath("search-format.png"),animations:"disabled"});
  await button(page,"取消").click();
  expect((await snapshot(request,sheet.id)).revision).toBe(2);
  await button(page,"全部替换").click();
  await button(page,"确认替换").click();
  await expect(status(page)).toContainText("已替换 3 个单元格");
  const cells=async()=> (await snapshot(request,sheet.id)).payload.data.sheets[0].cells;
  const highlight=async(color:string)=>(await cells()).filter((c:{style?:{fill?:{background:string}}})=>c.style?.fill?.background===color);
  await expect.poll(async()=> (await highlight("#a8dfcf")).length).toBe(4);
  const results=await highlight("#a8dfcf");
  expect(results).toHaveLength(4);
  expect(results[0]).toMatchObject({value:8300,style:{font:{bold:true},alignment:{horizontal:"center"}}});
  expect(results[1].formula).toBe("=B2+500");
  expect(results[2].value??null).toBeNull();
  await button(page,"关闭查找替换").click();
  await sheet.button("撤销").click();
  await expect.poll(async()=> (await highlight("#fee2a5")).length).toBe(3);
});

test("同时修改文字和格式按单元格计数，跨表提交后统一撤销",async({page,request,sheet})=>{
  await seed(request,page,sheet.id,[
    set(0,0,"待处理"),set(0,1,"参考"),styled(0,1,"#11ee99"),
    {type:"createSheet",id:"other",name:"分店"},set(2,1,"待处理","other"),
  ]);
  await page.keyboard.press("Control+h");
  await choose(page,"搜索范围","全部工作表");
  await query(page).fill("待处理");
  await panel(page).getByLabel("替换为",{exact:true}).fill("已收货");
  await panel(page).getByRole("button",{name:/^格式选项/}).click();
  await choose(page,"格式属性","字体");
  await cell(page,0,1).click();
  await button(page,"取替换格式").click();
  await button(page,"全部替换").click();
  await expect(panel(page)).toContainText("将替换 2 个单元格");
  await button(page,"确认替换").click();
  await expect(status(page)).toContainText("已替换 2 个单元格");
  const remote=async()=> (await snapshot(request,sheet.id)).payload.data.sheets[1].cells[0];
  await expect.poll(async()=> (await remote()).value).toBe("已收货");
  expect(await remote()).toMatchObject({value:"已收货",style:{font:{bold:true}}});
  expect((await remote()).style.fill?.background).toBeFalsy();
  await button(page,"关闭查找替换").click();
  await sheet.button("撤销").click();
  await expect.poll(async()=> (await remote()).value).toBe("待处理");
  expect((await remote()).style?.font?.bold).toBeFalsy();
});

test("整格长文本查找不会使面板崩溃，切换短查询仍可定位",async({page,request,sheet})=>{
  await seed(request,page,sheet.id,[set(0,0,"稳定"),set(1,0,"🌱".repeat(129)+"OK")]);
  await page.keyboard.press("ControlOrMeta+f");
  await query(page).fill("a".repeat(32767));
  await expect(status(page)).toContainText("没有找到");
  await query(page).fill("a".repeat(32768));
  await expect(status(page)).toContainText("32767");
  await panel(page).getByLabel("使用通配符").check();
  await query(page).fill("?".repeat(129)+"OK");
  await expect(status(page)).toContainText("1 个匹配");
  await query(page).press("Enter");
  await expect(status(page)).toContainText("!A2");
  await query(page).fill("稳定");
  await query(page).press("Enter");
  await expect(status(page)).toContainText("!A1");
});
