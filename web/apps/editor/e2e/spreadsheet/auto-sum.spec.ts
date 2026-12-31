import {expect,test,type Page} from "@playwright/test";
import {strFromU8,unzipSync} from "fflate";
import {sheetSession} from "../support/sheetIdentity.js";
import {book,cell,create,root,save,select,sheetId,value} from "./range-fixture.js";

const sum=(page:Page)=>page.locator(".ssr__homebar").getByRole("button",{name:"求和",exact:true});
const options=(page:Page)=>page.getByRole("button",{name:"自动汇总选项",exact:true});
const pick=(page:Page,name:string)=>page.getByRole("menuitem",{name,exact:true});
const formula=(r:number,c:number,text:string)=>({...value(r,c,null),formula:text});
const data=[value(0,0,3),value(0,1,7),value(1,0,9),value(1,1,1)];

test("横向求和使用右侧空格，选中数字和公式时原值均保留，快捷键向左推断",async({page,request})=>{
  const at=await book(page,request,[value(0,0,10),formula(0,1,"=A1*3"),value(0,2,2),
    value(2,0,8),formula(2,1,"=A3+1")]);
  await select(page,0,0,0,2);
  await sum(page).click();
  await expect(cell(page,0,3)).toHaveText("42");
  const first=await at(3);
  expect([0,1,2,3].map(c=>first(0,c))).toEqual([10,"=A1*3",2,"=SUM(A1:C1)"]);
  await cell(page,2,2).click();
  await page.keyboard.press("Alt+Equal");
  const edit=page.locator(".ss-grid__editor");
  await expect(edit).toHaveValue("=SUM(A3:B3)");
  await at(3);
  await edit.press("Enter");
  await expect(cell(page,2,2)).toHaveText("17");
  expect((await at(4))(2,2)).toBe("=SUM(A3:B3)");
  await page.reload();
  await expect(cell(page,0,3)).toHaveText("42");
  await expect(cell(page,2,2)).toHaveText("17");
});

test("矩形右侧和底部同时留白时一次写入行列合计和总计，整批撤销重做",async({page,request},info)=>{
  const at=await book(page,request,data,"部门汇总");
  await select(page,0,0,2,2);
  await sum(page).click();
  await expect(cell(page,2,2)).toHaveText("20");
  const result=await at(3);
  expect([result(0,2),result(1,2),result(2,0),result(2,1),result(2,2)])
    .toEqual(["=SUM(A1:B1)","=SUM(A2:B2)","=SUM(A1:A2)","=SUM(B1:B2)","=SUM(A1:B2)"]);
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  expect((await at(4))(2,2)).toBeUndefined();
  await expect(cell(page,0,2)).toHaveText("");
  await page.keyboard.press("Control+Shift+z");
  await at(5);
  await expect(cell(page,2,0)).toHaveText("12");
  await expect(cell(page,2,1)).toHaveText("8");
  await page.getByRole("tab",{name:"公式",exact:true}).click();
  await options(page).click();
  await expect(pick(page,"按列求和")).toBeVisible();
  await page.screenshot({path:info.outputPath("auto-sum.png"),animations:"disabled"});
});

test("开始栏可选逐行汇总，公式栏选空白结果行后按列算平均数",async({page,request})=>{
  const at=await book(page,request,data);
  await select(page,0,0,1,1);
  await options(page).click();
  await pick(page,"按行求和").click();
  expect((await at(3))(1,2)).toBe("=SUM(A2:B2)");
  await select(page,2,0,2,1);
  await page.getByRole("tab",{name:"公式",exact:true}).click();
  await options(page).click();
  await pick(page,"平均值").click();
  const result=await at(4);
  expect([result(2,0),result(2,1)]).toEqual(["=AVERAGE(A1:A2)","=AVERAGE(B1:B2)"]);
  await expect(cell(page,2,0)).toHaveText("6");
  await expect(cell(page,2,1)).toHaveText("4");
});

test("共享筛选中包含空白与被筛行，自动小计排除表头，清除筛选后重算及 Excel 往返",async({page,request},info)=>{
  const at=await book(page,request,[value(0,0,"部门"),value(0,1,"金额"),
    ...["甲","乙","甲","乙"].flatMap((v,i)=>[value(i+1,0,v),value(i+1,1,(i+1)*10)]),
    value(5,0,"甲"),{type:"setAutoFilter",sheetId,range:{startRow:0,endRow:5,startColumn:0,endColumn:1}},
    {type:"upsertFilterColumn",sheetId,column:0,predicate:{type:"equals",value:"甲"}}]);
  await expect(cell(page,2,0)).toHaveCount(0);
  await cell(page,6,1).click();
  await sum(page).click();
  const edit=page.locator(".ss-grid__editor");
  await expect(edit).toHaveValue("=SUBTOTAL(109,B2:B6)");
  expect(await edit.evaluate((field:HTMLInputElement)=>field.value.substring(field.selectionStart!,field.selectionEnd!))).toBe("B2:B6");
  await edit.press("Enter");
  expect((await at(3))(6,1)).toBe("=SUBTOTAL(109,B2:B6)");
  await expect(cell(page,6,1)).toHaveText("40");
  const download=page.waitForEvent("download");
  await page.getByRole("button",{name:"导出",exact:true}).click();
  const path=info.outputPath("totals.xlsx");
  await (await download).saveAs(path);
  const buffer=await (await import("node:fs/promises")).readFile(path);
  const xml=strFromU8(unzipSync(buffer)["xl/worksheets/sheet1.xml"]);
  const exported=await page.evaluate(source=>{
    const doc=new DOMParser().parseFromString(source,"application/xml");
    return {
      hidden:Array.from(doc.querySelectorAll('row[hidden="1"]'),node=>node.getAttribute("r")),
      formula:doc.querySelector('c[r="B7"] f')?.textContent,
      cache:doc.querySelector('c[r="B7"] v')?.textContent,
      filter:doc.querySelector("autoFilter")?.getAttribute("ref"),
    };
  },xml);
  expect(exported).toEqual({hidden:["3","5"],formula:"SUBTOTAL(109,B2:B6)",cache:"40",filter:"A1:B6"});
  const imported=await request.post("/api/artifacts/import",{multipart:{mode:"strict",file:{
    name:"合计.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const {id,warnings}=await imported.json();
  const copy=await page.context().newPage();
  try {
    expect(warnings).toEqual([]);
    await copy.goto("/?doc="+id);
    await expect(cell(copy,6,1)).toHaveText("40");
    await cell(copy,6,1).click();
    await expect(copy.locator("input.ss__formula-input")).toHaveValue("=SUBTOTAL(109,B2:B6)");
    await expect(cell(copy,2,0)).toHaveCount(0);
    await copy.getByRole("button",{name:"筛选 A 列",exact:true}).click();
    await copy.getByRole("dialog",{name:"筛选 A 列"}).getByText("清除筛选",{exact:true}).click();
    await expect(cell(copy,2,0)).toHaveText("乙");
    await expect(cell(copy,6,1)).toHaveText("100");
  } finally {
    await copy.close();
    await request.delete(root(id));
  }
  await page.getByRole("button",{name:"筛选 A 列",exact:true}).click();
  await page.getByRole("dialog",{name:"筛选 A 列"}).getByText("清除筛选",{exact:true}).click();
  await expect(cell(page,6,1)).toHaveText("100");
  await page.reload();
  await expect(cell(page,6,1)).toHaveText("100");
});

test("共享筛选列是动态数组时，小计与网格都采用展开格中的数字",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"序号"),value(0,1,"金额"),formula(1,0,"=SEQUENCE(3,1)"),
    value(1,1,10),value(2,1,20),value(3,1,30),
    {type:"setAutoFilter",sheetId,range:{startRow:0,endRow:3,startColumn:0,endColumn:1}},
    {type:"upsertFilterColumn",sheetId,column:0,predicate:{type:"equals",value:2}}]);
  await expect(cell(page,1,0)).toHaveCount(0);
  await expect(cell(page,2,0)).toHaveText("2");
  await expect(cell(page,3,0)).toHaveCount(0);
  await cell(page,4,1).click();
  await sum(page).click();
  const edit=page.locator(".ss-grid__editor");
  await expect(edit).toHaveValue("=SUBTOTAL(109,B2:B4)");
  await edit.press("Enter");
  expect((await at(3))(4,1)).toBe("=SUBTOTAL(109,B2:B4)");
  await expect(cell(page,4,1)).toHaveText("20");
  await page.getByRole("button",{name:"筛选 A 列",exact:true}).click();
  const menu=page.getByRole("dialog",{name:"筛选 A 列"});
  await menu.getByRole("tab",{name:"按值筛选"}).click();
  await expect(menu.locator('span[title="2"]')).toBeVisible();
  await expect(menu.getByText("（空白）")).toHaveCount(0);
  await page.reload();
  await expect(cell(page,4,1)).toHaveText("20");
});

test("右侧已有公式返回空字符串时阻止整个批次，不覆盖现有数据",async({page,request})=>{
  const at=await book(page,request,[...data,formula(1,2,'=IF(A2>0,"","-")')]);
  await select(page,0,0,1,1);
  await options(page).click();
  await pick(page,"按行求和").click();
  await expect(page.getByText(/C2 已有内容/)).toBeVisible();
  const current=await at(2);
  expect(current(0,2)).toBeUndefined();
  expect(current(1,2)).toBe('=IF(A2>0,"","-")');
});

test("没有相邻数字时进入公式草稿，鼠标拖选后确认或取消",async({page,request})=>{
  const at=await book(page,request,data);
  await cell(page,4,3).click();
  await sum(page).click();
  const input=page.locator(".ss-grid__editor");
  await expect(input).toHaveValue("=SUM(");
  await page.keyboard.press("Escape");
  await at(2);
  await cell(page,4,3).click();
  await options(page).click();
  await pick(page,"最大值").click();
  await expect(input).toHaveValue("=MAX(");
  const a=(await cell(page,0,0).boundingBox())!,b=(await cell(page,1,1).boundingBox())!;
  await page.mouse.move(a.x+20,a.y+10);
  await page.mouse.down();
  await page.mouse.move(b.x+20,b.y+10,{steps:4});
  await page.mouse.up();
  await expect(input).toHaveValue("=MAX(A1:B2");
  await input.press("Enter");
  await expect(cell(page,4,3)).toHaveText("9");
  expect((await at(3))(4,3)).toBe("=MAX(A1:B2)");
});

test("名单填写者可对自己一行横向求和，不能将结果写入他人行",async({browser,request,page})=>{
  const id=await create(request,"部门差旅费用");
  await save(request,id,1,[value(0,0,"交通"),value(0,1,"住宿"),value(0,2,"合计"),
    value(1,0,21),value(1,1,35),value(2,0,1400),value(2,1,900)]);
  const url=root(id);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const policy=await request.patch(url+"/spreadsheet-protections",{data:{
    sheetId,column:0,enabled:true,wholeRow:true,publicHeader:true,expectedVersion:0,expectedRevision:2,
    assignments:[{row:1,userId:"writer"}],
  }});
  expect(policy.status(),await policy.text()).toBe(200);
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await Promise.all([page.goto("/?doc="+id),peer.goto("/?doc="+id)]);
    await expect(cell(peer,2,0)).toHaveAttribute("data-access","hidden");
    await cell(peer,1,2).click();
    await sum(peer).click();
    await expect(peer.locator(".ss-grid__editor")).toHaveValue("=SUM(A2:B2)");
    await peer.locator(".ss-grid__editor").press("Enter");
    await expect(cell(peer,1,2)).toHaveText("56");
    await expect(cell(page,1,2)).toHaveText("56");
    await expect(cell(peer,2,0)).toHaveText("");
    await select(peer,1,0,1,1);
    await options(peer).click();
    await pick(peer,"按列求和").click();
    await expect(peer.getByText(/目标区域包含只读或不可见/)).toBeVisible();
    const original=(await (await request.get(url+"/snapshot")).json()).artifact;
    expect(original.revision).toBe(3);
    expect(original.payload.data.sheets[0].cells).toContainEqual(expect.objectContaining({row:2,column:0,value:1400}));
  } finally {await peer.close();}
});

test("汇总一列可读数据时允许写入空白格，第二个目标被保护则全部不写",async({browser,request})=>{
  const id=await create(request,"汇总权限");
  await save(request,id,1,data);
  const url=root(id);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const rules=[{sheetId,defaultAccess:"view",members:{},range:{startRow:2,endRow:2,startColumn:1,endColumn:1}},
    {sheetId,defaultAccess:"view",members:{},range:{startRow:0,endRow:1,startColumn:0,endColumn:0}}];
  expect((await request.put(url+"/spreadsheet-protections",{data:{expectedVersion:0,expectedRevision:2,rules}})).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+id);
    await select(peer,0,0,1,1);
    await sum(peer).click();
    await expect(peer.getByText(/目标区域包含只读或不可见/)).toBeVisible();
    await expect(cell(peer,2,0)).toHaveText("");
    expect((await (await request.get(url+"/snapshot")).json()).artifact.revision).toBe(2);
    await select(peer,0,0,1,0);
    await sum(peer).click();
    await expect(cell(peer,2,0)).toHaveText("12");
    await expect(cell(peer,2,1)).toHaveText("");
  } finally {await peer.close();}
});

test("整列包含屏幕外的公式，末个使用行之后写入汇总，不动相邻列",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"数据"),value(0,1,"说明"),value(1,0,9),
    formula(1099,0,"=A2+1"),value(1100,1,"备注")]);
  await page.locator(".ss-grid__colhead-cell[data-col='0']").click();
  await sum(page).click();
  const result=await at(3);
  expect(result(1100,0)).toBe("=SUM(A1:A1100)");
  expect(result(1100,1)).toBe("备注");
  expect(result(1099,0)).toBe("=A2+1");
});

test("动态数组中的数字参与推断，不能覆盖展开结果",async({page,request})=>{
  const at=await book(page,request,[formula(0,0,"=SEQUENCE(3,2)")]);
  await expect(cell(page,2,1)).toHaveText("6");
  await select(page,0,0,1,1);
  await sum(page).click();
  await expect(page.getByText(/A3 已有内容/)).toBeVisible();
  await at(2);
  await cell(page,3,1).click();
  await sum(page).click();
  await expect(page.locator(".ss-grid__editor")).toHaveValue("=SUM(B1:B3)");
  await page.locator(".ss-grid__editor").press("Enter");
  expect((await at(3))(3,1)).toBe("=SUM(B1:B3)");
  await expect(cell(page,3,1)).toHaveText("12");
});

test("离线多个分散结果格同时向上汇总，重连后只提交一个版本",async({page,request,context})=>{
  const at=await book(page,request,[...data,value(0,3,90),value(1,3,10)]);
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell","ready",{timeout:25000});
  await context.setOffline(true);
  try {
    await page.reload();
    await cell(page,2,0).click();
    await cell(page,2,3).click({modifiers:["ControlOrMeta"]});
    await sum(page).click();
    await expect(cell(page,2,0)).toHaveText("12");
    await expect(cell(page,2,3)).toHaveText("100");
    await at(2);
    await page.reload();
    await expect(cell(page,2,3)).toHaveText("100");
  } finally {await context.setOffline(false);}
  const result=await at(3);
  expect([result(2,0),result(2,1),result(2,3)]).toEqual(["=SUM(A1:A2)",undefined,"=SUM(D1:D2)"]);
  await expect(page.getByLabel("离线同步")).toHaveCount(0);
});

test("选中单个空格时先预选公式参数，拖动替换后回车才提交，Esc 可取消",async({page,request},info)=>{
  const at=await book(page,request,[value(0,0,"一月"),value(0,1,"二月"),value(1,0,15),value(1,1,20),value(2,0,25),value(2,1,40)]);
  await cell(page,3,1).click();
  await sum(page).click();
  const edit=page.locator(".ss-grid__editor");
  await expect(edit).toHaveValue("=SUM(B2:B3)");
  await expect(page.locator(".ss-grid__reference").first()).toBeVisible();
  await at(2);
  await edit.press("Escape");
  await expect(edit).toHaveCount(0);
  await at(2);
  await cell(page,3,1).click();
  await page.keyboard.press("Alt+Equal");
  await expect(edit).toHaveValue("=SUM(B2:B3)");
  await cell(page,1,0).dragTo(cell(page,2,1));
  await expect(edit).toHaveValue("=SUM(A2:B3)");
  await page.screenshot({path:info.outputPath("sum-pick.png"),animations:"disabled"});
  await at(2);
  await edit.press("Enter");
  await expect(cell(page,3,1)).toHaveText("100");
  expect((await at(3))(3,1)).toBe("=SUM(A2:B3)");
});

test("个人筛选排除的行不会被误当作共享小计，退出后才允许写入",async({page,request})=>{
  const range={startRow:0,endRow:3,startColumn:0,endColumn:1};
  const at=await book(page,request,[value(0,0,"部门"),value(0,1,"金额"),
    ...["运营","研发","运营"].flatMap((s,i)=>[value(i+1,0,s),value(i+1,1,i+2)]),
    {type:"setAutoFilter",sheetId,range}]);
  await page.getByRole("button",{name:"筛选 A 列",exact:true}).click();
  const panel=page.getByRole("dialog",{name:"筛选 A 列"});
  await panel.getByLabel("筛选对所有人可见").uncheck();
  await panel.getByLabel("研发").uncheck();
  await panel.getByText("确定",{exact:true}).click();
  await expect(cell(page,2,1)).toHaveCount(0);
  await select(page,1,1,3,1);
  await sum(page).click();
  await expect(page.getByText(/个人筛选不会改变共享公式/)).toBeVisible();
  expect((await at(2))(4,1)).toBeUndefined();
  await page.getByRole("button",{name:"退出个人筛选",exact:true}).click();
  await expect(cell(page,2,1)).toHaveText("3");
  await select(page,1,1,3,1);
  await sum(page).click();
  await expect(cell(page,4,1)).toHaveText("9");
  expect((await at(3))(4,1)).toBe("=SUBTOTAL(109,B2:B4)");
});

test("窄屏汇总菜单支持数字计数和最小值，不把文本当数字",async({page,request},info)=>{
  await page.setViewportSize({width:390,height:780});
  const at=await book(page,request,[value(0,0,"工号"),value(1,0,"007"),value(2,0,9),value(3,0,-1),
    value(0,1,5),value(1,1,-6),value(2,1,0)]);
  await page.getByRole("tab",{name:"公式",exact:true}).click();
  await select(page,0,0,3,0);
  await options(page).click();
  await expect(pick(page,"计数（数字）")).toBeInViewport();
  await expect(pick(page,"其他函数…")).toBeInViewport();
  await page.screenshot({path:info.outputPath("sum-mobile.png"),animations:"disabled"});
  await pick(page,"计数（数字）").click();
  await expect(cell(page,4,0)).toHaveText("2");
  expect((await at(3))(4,0)).toBe("=COUNT(A1:A4)");
  await select(page,0,1,2,1);
  await options(page).click();
  await pick(page,"最小值").click();
  await expect(cell(page,3,1)).toHaveText("-6");
  expect((await at(4))(3,1)).toBe("=MIN(B1:B3)");
});
