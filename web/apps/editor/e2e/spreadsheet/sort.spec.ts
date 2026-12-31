import { expect, test, type Page, type APIRequestContext } from "@playwright/test";
import { sheetSession } from "../support/sheetIdentity.js";
import { book, cell, create, root, save, select, sheetId, value } from "./range-fixture.js";

const data = [
  value(0,0,"部门"),value(0,1,"姓名"),value(0,2,"数量"),value(0,3,"合计"),
  ...[["B","王",7],["A","李",2],["A","陈",9],["A","赵",9]].flatMap(([dept,name,n],i)=>[
    value(i+1,0,dept),value(i+1,1,name),value(i+1,2,n),
    {...value(i+1,3,null),formula:"=C"+(i+2)+"*$F$1"},
  ]),
  value(0,5,10),value(1,5,"旁表"),value(3,5,"固定"),value(6,0,"第二张表"),value(7,0,"A"),
];
const dialog = (p:Page)=>p.getByRole("dialog",{name:"自定义排序"});
async function home(p:Page,action:string) {
  await p.locator(".ssr__homebar").getByRole("button",{name:"排序",exact:true}).click();
  await p.getByRole("menuitem",{name:action,exact:true}).click();
}
async function setup(p:Page,r:APIRequestContext,rows:Record<string,unknown>[]=data) {
  return book(p,r,rows,"部门与销售记录");
}
const confirm = (p:Page)=>dialog(p).getByRole("button",{name:"确定排序"});

test("单格多级排序保留标题，按公式值降序，同值稳定并支持撤销和刷新",async ({page,request})=>{
  const at = await setup(page,request);
  await home(page,"自定义排序");
  const panel = dialog(page);
  await expect(panel.getByText("排序范围 A2:D5")).toBeVisible();
  await expect(panel.getByLabel("首行是标题")).toBeChecked();
  await panel.getByText("＋ 添加条件").click();
  await panel.getByLabel("次要关键字 1",{exact:true}).selectOption("3");
  await panel.getByLabel("第2级顺序").selectOption("descending");
  await panel.getByLabel("上移次要关键字 1").click();
  await expect(panel.getByLabel("主要关键字",{exact:true})).toHaveValue("3");
  await panel.getByLabel("下移主要关键字").click();
  await expect(panel.getByLabel("主要关键字",{exact:true})).toHaveValue("0");
  await confirm(page).click();
  const sorted = await at(3);
  expect([0,1,2,3,4].map(r=>sorted(r,1))).toEqual(["姓名","陈","赵","李","王"]);
  expect([sorted(1,3),sorted(4,3),sorted(1,5),sorted(6,0)]).toEqual(["=C2*$F$1","=C5*$F$1","旁表","第二张表"]);
  await expect(cell(page,1,3)).toHaveText("90");
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  expect((await at(4))(1,1)).toBe("王");
  await page.keyboard.press("Control+Shift+z");
  expect((await at(5))(1,1)).toBe("陈");
  await page.reload();
  await expect(cell(page,4,3)).toHaveText("70");
});

test("单列排序先确认相邻列，两种范围分别生效，取消不写入",async({page,request})=>{
  const at = await setup(page,request);
  await select(page,1,2,4,2);
  await home(page,"降序");
  const panel = dialog(page);
  await expect(panel.getByLabel(/扩展到相邻列 A2:D5/)).toBeChecked();
  await page.keyboard.press("Escape");
  await expect(panel).toHaveCount(0);
  await at(2);
  await home(page,"降序");
  await confirm(page).click();
  expect((await at(3))(1,1)).toBe("陈");
  await select(page,1,2,4,2);
  await home(page,"升序");
  await panel.getByLabel(/仅排序选区 C2:C5/).check();
  await expect(panel.getByText(/其他列不移动/)).toBeVisible();
  await confirm(page).click();
  const result = await at(4);
  expect([result(1,1),result(1,2)]).toEqual(["陈",2]);
  await expect(cell(page,1,3)).toHaveText("20");
});

test("数据选项卡在窄屏可增删条件，全文本表可以指定标题", async({page,request})=>{
  const at = await setup(page,request,[value(0,0,"标题"),value(0,1,"地区"),value(1,0,"B"),value(2,0,"A")]);
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  await page.getByRole("toolbar",{name:"数据",exact:true}).getByRole("button",{name:"排序",exact:true}).click();
  await page.getByRole("menuitem",{name:"自定义排序…",exact:true}).click();
  await page.setViewportSize({width:360,height:510});
  const panel=dialog(page);
  await panel.getByLabel("首行是标题").check();
  await panel.getByText("＋ 添加条件").click();
  expect(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth && el.querySelector("fieldset")!.scrollWidth<=el.querySelector("fieldset")!.clientWidth)).toBe(true);
  await panel.getByLabel("删除次要关键字 1").click();
  await confirm(page).click();
  const result=await at(3);
  expect([result(0,0),result(1,0),result(2,0)]).toEqual(["标题","A","B"]);
});

test("启用共享筛选后锁定表头，对筛掉的行需明确确认",async({page,request})=>{
  const at = await setup(page,request,[...data,
    {type:"setAutoFilter",sheetId,range:{startRow:0,endRow:4,startColumn:0,endColumn:3}},
    {type:"upsertFilterColumn",sheetId,column:0,predicate:{type:"equals",value:"A"}},
  ]);
  await expect(cell(page,1,0)).toHaveCount(0);
  await cell(page,2,2).click();
  await home(page,"降序");
  await expect(dialog(page).getByLabel("首行是标题")).toBeDisabled();
  await expect(confirm(page)).toBeDisabled();
  await dialog(page).getByLabel(/将筛选隐藏的行一起排序/).check();
  await confirm(page).click();
  const result=await at(3);
  expect([result(0,1),result(1,1),result(3,1)]).toEqual(["姓名","陈","王"]);
  await expect(cell(page,3,1)).toHaveCount(0);
});

test("协作者在排序前更改数据，过时的面板关闭且原选区不被写入",async({page,request})=>{
  const id=await create(request,"排序版本");
  await save(request,id,1,data);
  await page.goto("/?doc="+id);
  await cell(page,0,0).click();
  await home(page,"自定义排序");
  await expect(dialog(page)).toBeVisible();
  await save(request,id,2,[value(1,2,99)]);
  await expect(dialog(page)).toHaveCount(0,{timeout:16000});
  await expect(cell(page,1,2)).toHaveText("99");
  await expect(cell(page,1,1)).toHaveText("王");
  expect((await (await request.get(root(id)+"/snapshot")).json()).artifact.revision).toBe(3);
});

test("排序不能跨越只读记录，允许在只读标题下移动完整数据行",async({browser,request})=>{
  const id=await create(request,"按部门排序");
  await save(request,id,1,data);
  const url=root(id);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const protect=async(expectedVersion:number,endRow:number)=>{
    const rules=[{sheetId,defaultAccess:"view",members:{},range:{startRow:0,endRow,startColumn:0,endColumn:3}}];
    expect((await request.put(url+"/spreadsheet-protections",{data:{expectedVersion,expectedRevision:2,rules}})).ok()).toBeTruthy();
  };
  await protect(0,1);
  const page=await browser.newPage(sheetSession("writer"));
  try {
    await page.goto("/?doc="+id);
    await cell(page,2,2).click();
    await home(page,"自定义排序");
    await expect(dialog(page).getByRole("alert")).toContainText("只读");
    await expect(confirm(page)).toBeDisabled();
    await protect(1,0);
    await expect(dialog(page)).toHaveCount(0,{timeout:16000});
    await cell(page,2,2).click();
    await home(page,"升序");
    await expect(cell(page,1,1)).toHaveText("李");
    await expect(cell(page,0,1)).toHaveText("姓名");
    await page.reload();
    await expect(cell(page,1,1)).toHaveText("李");
  } finally { await page.close(); }
});

test("列头排序保留部门标题和批注关联，单次撤销恢复原地址",async({page,request})=>{
  const id=await create(request,"排序批注");
  await save(request,id,1,data);
  const url=root(id)+"/reviews";
  const anchor={version:1,revision:2,sheetId,row:1,column:1};
  const add=await request.post(url,{data:{anchor,threadId:crypto.randomUUID(),messageId:crypto.randomUUID(),mentions:[],body:"王的记录"}});
  expect(add.status(),await add.text()).toBe(201);
  const row=async()=> (await (await request.get(url)).json()).threads[0].anchor.row;
  await page.goto("/?doc="+id);
  await page.locator(".ss-grid__colhead-cell[data-col='2']").click({button:"right"});
  await page.getByRole("menuitem",{name:"按此列升序排序"}).click();
  await expect(dialog(page).getByText("排序范围 A2:D5")).toBeVisible();
  await confirm(page).click();
  await expect.poll(row).toBe(2);
  await expect(cell(page,2,1)).toHaveText("王");
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  await expect.poll(row).toBe(1);
  await expect(cell(page,1,1)).toHaveText("王");
});

test("包含合并格或不连续选区时不排序",async({page,request})=>{
  const at=await setup(page,request,[...data,{type:"mergeCells",sheetId,range:{startRow:1,endRow:2,startColumn:1,endColumn:1}}]);
  await select(page,0,0,4,3);
  await home(page,"自定义排序");
  await expect(dialog(page).getByRole("alert")).toContainText("合并");
  await expect(confirm(page)).toBeDisabled();
  await page.keyboard.press("Escape");
  await cell(page,0,0).click();
  await cell(page,2,2).click({modifiers:["ControlOrMeta"]});
  await expect(page.locator(".ss__statusbar").getByRole("group",{name:"多区域选区"})).toBeVisible();
  await home(page,"升序");
  await expect(page.getByText("请选择一个连续区域进行排序。")).toBeVisible();
  await at(2);
});

test("名单填写期间所有者和填写者均不能排序",async({browser,page,request})=>{
  const id=await create(request,"受保护名单");
  await save(request,id,1,[value(0,0,"部门"),value(1,0,"研发"),value(2,0,"市场")]);
  const url=root(id);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const policy=await request.patch(url+"/spreadsheet-protections",{data:{
    sheetId,column:0,enabled:true,wholeRow:true,publicHeader:true,expectedVersion:0,expectedRevision:2,
    assignments:[{row:1,userId:"writer"}],
  }});
  expect(policy.status(),await policy.text()).toBe(200);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    for (const p of [page,peer]) {
      await p.goto("/?doc="+id);
      await cell(p,1,0).click();
      await expect(p.locator(".ssr__homebar").getByRole("button",{name:"排序",exact:true})).toBeDisabled();
      await p.getByRole("tab",{name:"数据",exact:true}).click();
      await expect(p.getByRole("toolbar",{name:"数据",exact:true}).getByRole("button",{name:"排序",exact:true})).toBeDisabled();
    }
    await expect(cell(peer,2,0)).toHaveText("");
    expect((await (await request.get(url+"/snapshot")).json()).artifact.revision).toBe(2);
  } finally {await peer.close();}
});

test("中文拼音按读音排序，重开仍保留公式与同行字段",async({page,request})=>{
  const at=await setup(page,request);
  await home(page,"自定义排序");
  const panel=dialog(page);
  await panel.getByLabel("主要关键字",{exact:true}).selectOption("1");
  await panel.getByLabel("第1级排序依据").selectOption("pinyin");
  await confirm(page).click();
  const result=await at(3);
  expect([1,2,3,4].map(r=>result(r,1))).toEqual(["陈","李","王","赵"]);
  await page.reload();
  await expect(cell(page,3,1)).toHaveText("王");
  await expect(cell(page,3,3)).toHaveText("70");
});

test("自定义序列与次级条件一起移动，重复项不提交，未列出项置后",async({page,request})=>{
  const at=await setup(page,request);
  await home(page,"自定义排序");
  const panel=dialog(page);
  await panel.getByText("＋ 添加条件").click();
  await panel.getByLabel("第2级排序依据").selectOption("custom");
  await panel.getByRole("button",{name:"星期",exact:true}).click();
  const input=panel.getByLabel("第2级自定义序列");
  await expect(input).toHaveValue(/^星期一\n星期二/);
  await input.fill("赵\n 王\n赵 ");
  await expect(panel.getByRole("alert")).toContainText("重复项");
  await expect(confirm(page)).toBeDisabled();
  await input.fill("赵\n 王\n\n");
  await panel.getByLabel("上移次要关键字 1").click();
  await expect(panel.getByLabel("第1级自定义序列")).toHaveValue("赵\n 王\n\n");
  await page.setViewportSize({width:360,height:510});
  expect(await panel.evaluate(el=>el.scrollWidth<=el.clientWidth && el.querySelector("fieldset")!.scrollWidth<=el.querySelector("fieldset")!.clientWidth)).toBe(true);
  await confirm(page).click();
  const result=await at(3);
  expect([1,2,3,4].map(r=>result(r,1))).toEqual(["赵","王","李","陈"]);
});

test("填充色置顶和字体色置底只读取数据区样式，排序后可撤销",async({page,request})=>{
  const style=(row:number,column:number,style:object)=>({type:"formatRange",sheetId,
    range:{startRow:row,endRow:row,startColumn:column,endColumn:column},style});
  const at=await book(page,request,[...data,
    style(0,0,{fill:{background:"#222222"}}),
    style(1,0,{fill:{background:"#EEEEEE"}}),
    style(2,0,{fill:{background:"#FF3300"}}),
    style(4,0,{fill:{background:"#ff3300"}}),
    style(2,1,{font:{color:"#0066CC"}}),
  ]);
  await home(page,"自定义排序");
  const panel=dialog(page);
  await panel.getByLabel("第1级排序依据").selectOption("fontColor");
  await expect(confirm(page)).toBeDisabled();
  await panel.getByLabel("第1级排序依据").selectOption("fillColor");
  await expect(panel.getByLabel("第1级颜色").locator("option")).toHaveCount(3);
  await panel.getByLabel("第1级选择 #ff3300").click();
  await panel.getByText("＋ 添加条件").click();
  await panel.getByLabel("第2级排序依据").selectOption("fontColor");
  await expect(panel.getByLabel("第2级颜色")).toHaveValue("#0066cc");
  await panel.getByLabel("第2级顺序").selectOption({label:"置底"});
  await confirm(page).click();
  const result=await at(3);
  expect([1,2,3,4].map(r=>result(r,1))).toEqual(["赵","李","王","陈"]);
  await expect(cell(page,1,0)).toHaveCSS("background-color","rgb(255, 51, 0)");
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  expect((await at(4))(1,1)).toBe("王");
});

test("无保护表格离线按颜色、序列和拼音组合排序，联网后只同步一次且顺序相同",async({page,context,request})=>{
  const at=await book(page,request,[...data,...[1,3,4].map(row=>({type:"formatRange",sheetId,
    range:{startRow:row,endRow:row,startColumn:0,endColumn:0},style:{fill:{background:"#0055aa"}}}))]);
  const names=()=>[1,2,3,4].map(row=>cell(page,row,1).innerText());
  const expected=["赵","陈","王","李"];
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell","ready",{timeout:25000});
  await context.setOffline(true);
  try {
    await page.reload();
    await cell(page,0,0).click();
    await home(page,"自定义排序");
    const panel=dialog(page);
    await panel.getByLabel("第1级排序依据").selectOption("fillColor");
    await panel.getByText("＋ 添加条件").click();
    await panel.getByLabel("次要关键字 1",{exact:true}).selectOption("2");
    await panel.getByLabel("第2级排序依据").selectOption("custom");
    await panel.getByLabel("第2级自定义序列").fill("9\n7");
    await panel.getByText("＋ 添加条件").click();
    await panel.getByLabel("第3级排序依据").selectOption("pinyin");
    await panel.getByLabel("第3级顺序").selectOption("descending");
    await confirm(page).click();
    await expect(panel).toBeHidden();
    await expect.poll(()=>Promise.all(names())).toEqual(expected);
    expect((await at(2))(1,1)).toBe("王");
    await page.reload();
    await expect.poll(()=>Promise.all(names())).toEqual(expected);
  } finally { await context.setOffline(false); }
  const result=await at(3);
  expect([1,2,3,4].map(r=>result(r,1))).toEqual(expected);
  await expect(page.getByLabel("离线同步")).toHaveCount(0);
  await page.reload();
  await expect(cell(page,1,1)).toHaveText("赵");
  await at(3);
});

test("条件格式与手动色按同列多级排序，重复色拦截，撤销后重新显示原色",async({page,request},info)=>{
  const range={startRow:1,endRow:5,startColumn:0,endColumn:0};
  const format=(id:string,expr:string,color:string)=>({type:"upsertConditionalFormat",sheetId,
    rule:{id,range,predicate:{type:"formula",value:expr},style:{fill:{background:color}}}});
  const at=await book(page,request,[
    value(0,0,"分数"),value(0,1,"成员"),
    ...[50,70,99,20,90].flatMap((v,i)=>[value(i+1,0,v),value(i+1,1,"成员"+(i+1))]),
    {type:"formatRange",sheetId,range:{...range,startRow:3,endRow:3},style:{fill:{background:"#009900"}}},
    {type:"formatRange",sheetId,range:{...range,startRow:1,endRow:1},style:{fill:{background:"#00ccff"}}},
    format("high","=A2>=90","#FF3300"),format("medium","=A2>=60","#ffcc00"),
  ]);
  await expect(cell(page,3,0)).toHaveCSS("background-color","rgb(255, 51, 0)");
  await home(page,"自定义排序");
  const panel=dialog(page);
  await panel.getByLabel("第1级排序依据").selectOption("fillColor");
  await expect(panel.getByLabel("第1级颜色").locator("option")).toHaveCount(4);
  await expect(panel.getByLabel("第1级选择 #009900")).toHaveCount(0);
  await panel.getByLabel("第1级选择 #ff3300").click();
  await panel.getByLabel("第1级追加同列颜色").click();
  await panel.getByLabel("第2级选择 #ff3300").click();
  await expect(confirm(page)).toBeDisabled();
  await expect(panel.getByRole("alert")).toContainText("相同的排序条件");
  await panel.getByLabel("第2级选择 #ffcc00").click();
  await panel.getByText("＋ 添加条件").click();
  await panel.getByLabel("次要关键字 2",{exact:true}).selectOption("0");
  await expect(confirm(page)).toBeEnabled();
  await page.screenshot({path:info.outputPath("sort-priorities.png")});
  await confirm(page).click();
  const result=await at(3);
  expect([1,2,3,4,5].map(r=>result(r,0))).toEqual([90,99,70,20,50]);
  expect([1,2,3,4,5].map(r=>result(r,1))).toEqual(["成员5","成员3","成员2","成员4","成员1"]);
  await expect(cell(page,3,0)).toHaveCSS("background-color","rgb(255, 204, 0)");
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  expect((await at(4))(1,0)).toBe(50);
  await expect(cell(page,1,0)).toHaveCSS("background-color","rgb(0, 204, 255)");
});

test("色阶按完整区域包含屏幕外公式的颜色排序，不会用数据条或自动对比色作为排序键",async({page,request})=>{
  const range={startRow:1,endRow:1099,startColumn:0,endColumn:0};
  const at=await book(page,request,[
    value(0,0,"上一季度"),value(1,0,0),value(2,0,50),value(3,0,10),
    {...value(1099,0,null),formula:"=50*2"},
    {type:"upsertConditionalFormat",sheetId,rule:{id:"scale",range,predicate:{type:"colorScale",value:{min:"#000000",max:"#FFFFFF"}}}},
    {type:"upsertConditionalFormat",sheetId,rule:{id:"bar",range,predicate:{type:"dataBar",
      value:{low:{type:"min"},high:{type:"max"},minLength:10,maxLength:90,color:"#0066cc",showValue:true}}}},
  ]);
  await expect(cell(page,2,0)).toHaveCSS("background-color","rgb(128, 128, 128)");
  await home(page,"自定义排序");
  const panel=dialog(page);
  await panel.getByLabel("第1级排序依据").selectOption("fontColor");
  await expect(panel.getByRole("alert")).toContainText("没有可用的字体色");
  await panel.getByLabel("第1级排序依据").selectOption("fillColor");
  await expect(panel.getByLabel("第1级颜色").locator("option")).toHaveCount(4);
  await panel.getByLabel("第1级选择 #808080").click();
  await confirm(page).click();
  const result=await at(3);
  expect([1,2,3,1099].map(r=>result(r,0))).toEqual([50,0,10,"=50*2"]);
});


test("条件格式同列多色离线排序，重连按同一结果提交一次",async({page,request,context})=>{
  const range={startRow:1,endRow:4,startColumn:0,endColumn:0};
  const color=(id:string,formula:string,bg:string)=>({type:"upsertConditionalFormat",sheetId,rule:{
    id,range,predicate:{type:"formula",value:formula},style:{fill:{background:bg}}
  }});
  const at=await book(page,request,[value(0,0,"订单"),value(0,1,"金额"),
    ...[16,70,20,90].flatMap((n,i)=>[value(i+1,0,"订单"+(i+1)),value(i+1,1,n)]),
    color("red","=$B2>=90","#f00"),color("blue","=$B2>=60","#0099cc")]);
  const rows=()=>Promise.all([1,2,3,4].map(r=>cell(page,r,0).innerText()));
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell","ready",{timeout:25000});
  const expected=["订单4","订单2","订单1","订单3"];
  await context.setOffline(true);
  try {
    await page.reload();
    await cell(page,0,0).click();
    await home(page,"自定义排序");
    const panel=dialog(page);
    await panel.getByLabel("第1级排序依据").selectOption("fillColor");
    await panel.getByLabel("第1级选择 #ff0000").click();
    await panel.getByLabel("第1级追加同列颜色").click();
    await panel.getByLabel("第2级选择 #0099cc").click();
    await confirm(page).click();
    await expect.poll(rows).toEqual(expected);
    expect((await at(2))(1,0)).toBe("订单1");
    await page.reload();
    await expect.poll(rows).toEqual(expected);
  } finally {await context.setOffline(false);}
  const result=await at(3);
  expect([1,2,3,4].map(r=>result(r,0))).toEqual(expected);
  await expect(page.getByLabel("离线同步")).toHaveCount(0);
  await page.reload();
  await expect.poll(rows).toEqual(expected);
  await at(3);
});


test("同列图标按反转后的箭头置顶和置底，撤销重做保留记录",async({page,request},info)=>{
  const range={startRow:1,endRow:5,startColumn:0,endColumn:0};
  const at=await book(page,request,[value(0,0,"得分"),value(0,1,"组别"),
    ...[90,50,10,80,"缺考"].flatMap((n,i)=>[value(i+1,0,n),value(i+1,1,"组"+(i+1))]),
    {type:"upsertConditionalFormat",sheetId,rule:{id:"arrows",range,predicate:{type:"iconSet",value:{
      icons:"3Arrows",reverse:true,showValue:true,thresholds:[0,40,80].map(value=>({threshold:{type:"num",value},exclusive:false}))}}}}]);
  await expect(cell(page,3,0).locator('[data-cf-icon="3Arrows-2"]')).toBeVisible();
  await home(page,"自定义排序");
  const panel=dialog(page);
  await panel.getByLabel("第1级排序依据").selectOption("icon");
  await panel.getByLabel("第1级选择 三向箭头 · 向上").click();
  await panel.getByLabel("第1级追加同列图标").click();
  await panel.getByLabel("第2级选择 三向箭头 · 向上").click();
  await expect(confirm(page)).toBeDisabled();
  await panel.getByLabel("第2级选择 三向箭头 · 向下").click();
  await panel.getByLabel("第2级顺序").selectOption("descending");
  await page.screenshot({path:info.outputPath("icon-sort.png")});
  await confirm(page).click();
  const sorted=await at(3);
  expect([1,2,3,4,5].map(r=>sorted(r,1))).toEqual(["组3","组2","组5","组1","组4"]);
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  expect((await at(4))(1,0)).toBe(90);
  await page.keyboard.press("Control+Shift+z");
  expect((await at(5))(1,0)).toBe(10);
  await page.reload();
  await expect(cell(page,1,0).locator('[data-cf-icon="3Arrows-2"]')).toBeVisible();
});

test("离线图标排序读取千行以外的图标，刷新后重连只提交一次",async({page,request,context})=>{
  const range={startRow:1,endRow:1099,startColumn:0,endColumn:0};
  const at=await book(page,request,[value(0,0,"得分"),value(0,1,"组别"),
    ...[10,60,30].flatMap((n,i)=>[value(i+1,0,n),value(i+1,1,"组"+(i+1))]),
    value(1099,0,100),value(1099,1,"远端记录"),
    {type:"setAutoFilter",sheetId,range:{...range,startRow:0,endColumn:1}},
    {type:"upsertConditionalFormat",sheetId,rule:{id:"icons",range,predicate:{type:"iconSet",value:{
      icons:"3Flags",reverse:false,showValue:true,thresholds:[0,40,80].map(value=>({threshold:{type:"num",value},exclusive:false}))}}}}]);
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell","ready",{timeout:25000});
  await context.setOffline(true);
  try {
    await page.reload();
    await cell(page,0,0).click();
    await home(page,"自定义排序");
    const panel=dialog(page);
    await panel.getByLabel("第1级排序依据").selectOption("icon");
    await panel.getByLabel("第1级选择 三色旗帜 · 第 3 级").click();
    await confirm(page).click();
    await expect(cell(page,1,1)).toHaveText("远端记录");
    expect((await at(2))(1,1)).toBe("组1");
    await page.reload();
    await expect(cell(page,1,1)).toHaveText("远端记录");
  } finally {await context.setOffline(false);}
  const result=await at(3);
  expect([1,2,3,1099].map(r=>result(r,1))).toEqual(["远端记录","组1","组2","组3"]);
  await expect(page.getByLabel("离线同步")).toHaveCount(0);
  await page.reload();
  await expect(cell(page,1,1)).toHaveText("远端记录");
  await at(3);
});
