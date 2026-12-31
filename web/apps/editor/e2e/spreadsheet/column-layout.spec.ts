import {expect,test,type Page} from "@playwright/test";
import {strFromU8,unzipSync} from "fflate";
import {sheetSession} from "../support/sheetIdentity.js";
import {book,cell,create,root,save,sheetId,value} from "./range-fixture.js";

const head=(page:Page,c:number)=>page.locator('.ss-grid__colhead-cell[data-col="'+c+'"]');
const item=(page:Page,name:string)=>page.getByRole("menuitem",{name,exact:true});
const unhide=(page:Page)=>page.getByRole("button",{name:/显示隐藏列/});
const grid=(page:Page)=>page.locator(".ss-grid__viewport");
const active=(page:Page)=>page.locator(".ss__formula-cell");
const width=(page:Page,c:number)=>head(page,c).evaluate(el=>el.getBoundingClientRect().width);
const layout=(...columns:{column:number;width?:number;hidden?:boolean}[])=>({type:"setColumnLayout",sheetId,columns});
const seed = [value(0,0,"部门"),value(0,1,"一月"),value(0,2,"二月"),value(0,3,"季度小计"),
  value(1,0,"研发"),value(1,1,41),value(1,2,32),{...value(1,3,null),formula:"=SUM(B2:C2)"}];
async function action(page:Page,c:number,name:string) {
  await head(page,c).click({button:"right"});
  await item(page,name).click();
}
async function size(page:Page,c:number,n:number) {
  await action(page,c,"设置列宽…");
  const dialog=page.getByRole("dialog",{name:"设置列宽"});
  await dialog.getByRole("spinbutton").fill(String(n));
  await dialog.getByRole("button",{name:"确定"}).click();
}

test("连续选列统一改宽、隐藏、一次撤销重做、刷新再显示，公式仍使用隐藏列", async({page,request},info)=>{
  const at=await book(page,request,seed,"研发预算");
  await head(page,1).click();
  await head(page,2).click({modifiers:["Shift"]});
  await size(page,2,157);
  await at(3);
  for (const c of [1,2]) await expect(head(page,c)).toHaveCSS("width","157px");
  await action(page,1,"隐藏列");
  await at(4);
  await expect(unhide(page)).toHaveAccessibleName("显示隐藏列 B 至 C");
  await expect(cell(page,1,3)).toHaveText("73");
  await expect(cell(page,1,1)).toHaveCount(0);
  await expect(head(page,2)).toHaveCount(0);
  await grid(page).focus();
  await page.keyboard.press("Control+z");
  await at(5);
  for (const c of [1,2]) await expect(head(page,c)).toHaveCSS("width","157px");
  await page.keyboard.press("Control+Shift+z");
  await at(6);
  await page.reload();
  await cell(page,1,0).click();
  await page.keyboard.press("ArrowRight");
  await expect(active(page)).toHaveText("D2");
  await expect(cell(page,1,3)).toHaveText("73");
  await page.screenshot({path:info.outputPath("hidden-columns.png"),animations:"disabled"});
  await unhide(page).click();
  await at(7);
  await expect(cell(page,1,1)).toHaveText("41");
  await expect(head(page,2)).toHaveCSS("width","157px");
  await action(page,1,"恢复默认列宽");
  await at(8);
  await expect(head(page,1)).toHaveCSS("width","100px");
  await expect(head(page,2)).toHaveCSS("width","157px");
});

test("拖选表头后调整一组列宽，双击分隔线分别匹配远端公式和中文文本",async({page,request},info)=>{
  const at=await book(page,request,[...seed,value(6012,1,"华东研发中心第二项目组"),
    {...value(6011,2,null),formula:'="华中与华南企业客户业务增长明细"'}]);
  await head(page,1).dragTo(head(page,2));
  await expect(head(page,1)).toHaveClass(/is-highlighted/);
  await expect(head(page,2)).toHaveClass(/is-highlighted/);
  const handle=head(page,1).locator(".ss-grid__col-resize");
  const rect=(await handle.boundingBox())!;
  await page.mouse.move(rect.x+2,rect.y+10);
  await page.mouse.down();
  await page.mouse.move(rect.x+62,rect.y+10,{steps:6});
  await page.mouse.up();
  await at(3);
  for (const c of [1,2]) await expect(head(page,c)).toHaveCSS("width","160px");
  await handle.dblclick();
  await at(4);
  await expect.poll(()=>width(page,1)).toBeGreaterThan(110);
  await expect.poll(()=>width(page,2)).toBeGreaterThan(await width(page,1));
  const actual=[await width(page,1),await width(page,2)];
  await page.reload();
  await expect.poll(()=>width(page,1)).toBe(actual[0]);
  await expect.poll(()=>width(page,2)).toBe(actual[1]);
  await page.screenshot({path:info.outputPath("fit-columns.png"),animations:"disabled"});
});

test("首列隐藏重开后输入落在首个可见格，末列也能恢复，禁止把全表藏空",async({page,request})=>{
  await page.setViewportSize({width:390,height:760});
  const id=await create(request,"首尾列");
  await save(request,id,1,[...seed,layout({column:0,hidden:true},{column:25,hidden:true})]);
  await page.goto("/?doc="+id);
  await expect(active(page)).toHaveText("B1");
  await grid(page).focus();
  await page.keyboard.type("budget");
  await page.keyboard.press("Enter");
  await expect(cell(page,0,1)).toHaveText("budget");
  await action(page,1,"取消隐藏列");
  await expect(cell(page,0,0)).toHaveText("部门");
  await cell(page,0,0).click();
  await page.keyboard.press("End");
  await expect(active(page)).toHaveText("Y1");
  await unhide(page).click();
  await expect(head(page,25)).toBeVisible();
  await head(page,25).click();
  await page.keyboard.press("Control+Shift+ArrowLeft");
  await expect(active(page)).toHaveText("Z1");
  await page.keyboard.press("Control+Shift+ArrowLeft");
  await page.keyboard.press("Control+Shift+ArrowLeft");
  await expect(page.getByRole("group",{name:"当前选区与统计"})).toContainText("选区 A1:Z1000");
  await action(page,0,"隐藏列");
  await expect(page.getByText("请至少保留一列可见。",{exact:true})).toBeVisible();
  await expect(head(page,0)).toBeVisible();
});

test("协作者同步隐藏、改宽和恢复，列前插入后仍与原数据对齐",async({page,browser,request})=>{
  const id=await create(request,"项目费用");
  await save(request,id,1,seed);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).status()).toBe(204);
  const editor=await browser.newPage(sheetSession("writer"));
  try {
    for (const p of [page,editor]) {
      await p.goto("/?doc="+id);
      await expect(cell(p,1,3)).toHaveText("73");
    }
    await size(editor,1,185);
    await expect(head(page,1)).toHaveCSS("width","185px");
    await action(page,1,"隐藏列");
    await expect(unhide(editor)).toBeVisible();
    await action(page,0,"在左侧插入列");
    await expect(unhide(editor)).toHaveAccessibleName("显示隐藏列 C");
    await expect(cell(editor,1,4)).toHaveText("73");
    await unhide(editor).click();
    await expect(cell(page,1,2)).toHaveText("41");
    await expect(head(page,2)).toHaveCSS("width","185px");
    await action(page,0,"删除所在列");
    await expect(head(editor,1)).toHaveCSS("width","185px");
    await expect(cell(editor,1,1)).toHaveText("41");
  } finally {await editor.close();}
});

test("Excel 导出包含原生列宽与隐藏标记，严格导入恢复原列及计算",async({page,request},info)=>{
  const id=await create(request,"季度预算");
  await save(request,id,1,[...seed,layout({column:0,width:144},{column:1,width:177,hidden:true},{column:2,width:177,hidden:true})]);
  const file=await request.get(root(id)+"/export/xlsx");
  expect(file.ok()).toBe(true);
  const buffer=await file.body();
  await (await import("node:fs/promises")).writeFile(info.outputPath("column-layout.xlsx"),buffer);
  const xml=strFromU8(unzipSync(buffer)["xl/worksheets/sheet1.xml"]);
  expect(xml).toContain('<col min="2" max="3" width="25.28515625" customWidth="1" hidden="1"');
  const imported=await request.post("/api/artifacts/import",{multipart:{mode:"strict",file:{
    name:"列宽.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",buffer
  }}});
  expect(imported.ok(),await imported.text()).toBeTruthy();
  const copy=await imported.json();
  try {
    expect(copy.warnings).toEqual([]);
    await page.goto("/?doc="+copy.id);
    await expect(head(page,0)).toHaveCSS("width","144px");
    await expect(cell(page,1,3)).toHaveText("73");
    await unhide(page).click();
    await expect(head(page,2)).toHaveCSS("width","177px");
    await expect(cell(page,1,1)).toHaveText("41");
  } finally {await request.delete(root(copy.id));}
});

test("隐藏列不参与可见查找和 PDF，保留引用该列的合计",async({page,request})=>{
  const at=await book(page,request,[...seed,value(2,1,"internal-92"),value(2,2,"internal-71"),layout({column:1,hidden:true},{column:2,width:166})]);
  await page.keyboard.press("ControlOrMeta+f");
  const search=page.getByRole("dialog",{name:"查找替换"});
  await search.getByLabel("查找内容",{exact:true}).fill("internal");
  await expect(search.getByRole("status")).toContainText("1 个匹配");
  await search.getByRole("button",{name:"关闭查找替换"}).click();
  await cell(page,0,0).click();
  await page.keyboard.press("ControlOrMeta+p");
  const dialog=page.getByRole("dialog",{name:"打印预览"});
  await expect(dialog.locator('[data-address="D2"]')).toHaveText("73");
  await expect(dialog.locator('[data-address="B3"]')).toHaveCount(0);
  await expect(dialog.locator('[data-address="C3"]')).toHaveText("internal-71");
  await page.evaluate(()=>{window.print=()=>{};});
  await dialog.getByRole("button",{name:"打印 / 另存 PDF"}).click();
  const pdf=await page.pdf({printBackground:true,preferCSSPageSize:true});
  await page.evaluate(()=>window.dispatchEvent(new Event("afterprint")));
  const {getDocument}=await import("pdfjs-dist/legacy/build/pdf.mjs");
  const load=getDocument({data:new Uint8Array(pdf),useSystemFonts:true});
  try {
    const doc=await load.promise;
    const text=(await (await doc.getPage(1)).getTextContent()).items.map(item=>"str" in item?item.str:"").join("").replace(/\s/g,"");
    expect(text).toContain("internal-71");
    expect(text).not.toContain("internal-92");
    expect(text).toContain("73");
  } finally {await load.destroy();}
  await at(2);
});

test("离线隐藏后本地仍能跳过该列，重新联网只提交一次并保留宽度",async({page,request,context})=>{
  const at=await book(page,request,[...seed,layout({column:1,width:129})]);
  await context.setOffline(true);
  try {
    await action(page,1,"隐藏列");
    await expect(unhide(page)).toBeVisible();
    await cell(page,0,0).click();
    await page.keyboard.press("ArrowRight");
    await expect(active(page)).toHaveText("C1");
    await at(2);
  } finally {await context.setOffline(false);}
  await at(3);
  await page.reload();
  await unhide(page).click();
  await at(4);
  await expect(head(page,1)).toHaveCSS("width","129px");
});

test("按名单分配整行后，填写者不能改变共享列布局，恢复隐藏后仍只能看到本人行",async({page,browser,request})=>{
  const id=await create(request,"分配录入");
  const url=root(id);
  await save(request,id,1,[...seed,value(2,1,999),layout({column:1,hidden:true,width:148})]);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).status()).toBe(204);
  const response=await request.patch(url+"/spreadsheet-protections",{data:{
    sheetId,column:0,enabled:true,wholeRow:true,publicHeader:true,expectedVersion:0,expectedRevision:2,
    assignments:[{row:1,userId:"writer"}],
  }});
  expect(response.status(),await response.text()).toBe(200);
  const editor=await browser.newPage(sheetSession("writer"));
  try {
    await editor.goto("/?doc="+id);
    // The private row projection omits sheet layout and all data from other employees.
    await expect(cell(editor,1,1)).toHaveText("41");
    await expect(head(editor,1)).toHaveCSS("width","100px");
    await expect(unhide(editor)).toHaveCount(0);
    await expect(cell(editor,2,1)).toHaveAttribute("data-access","hidden");
    await expect(cell(editor,2,1)).not.toContainText("999");
    await head(editor,2).click({button:"right"});
    for (const name of ["隐藏列","取消隐藏列","设置列宽…","自适应列宽"]) await expect(item(editor,name)).toBeDisabled();
    await editor.keyboard.press("Escape");
    await page.goto("/?doc="+id);
    await unhide(page).click();
    await expect(head(page,1)).toHaveCSS("width","148px");
    await expect(cell(page,2,1)).toHaveText("999");
    await expect(cell(editor,1,1)).toHaveText("41");
    await expect(cell(editor,2,1)).toHaveAttribute("data-access","hidden");
    await expect(cell(editor,2,1)).not.toContainText("999");
  } finally {await editor.close();}
});

test("非连续选列批量改宽和隐藏，夹在中间的列保持原样，单次撤销恢复两段",async({page,request},info)=>{
  const at=await book(page,request,[...seed,layout({column:2,width:155})],"季度明细");
  await head(page,1).click();
  await head(page,3).click({modifiers:["ControlOrMeta"]});
  await head(page,4).click({modifiers:["Shift"]});
  for (const c of [1,3,4]) await expect(head(page,c)).toHaveClass(/is-highlighted/);
  await expect(head(page,2)).not.toHaveClass(/is-highlighted/);
  await size(page,1,140);
  await at(3);
  for (const c of [1,3,4]) await expect(head(page,c)).toHaveCSS("width","140px");
  await head(page,3).click({button:"right"});
  await expect(page.getByText("第 B、D–E 列",{exact:true})).toBeVisible();
  const menu=page.getByRole("menu",{name:"列操作",exact:true});
  expect(await menu.evaluate(el=>el.scrollHeight<=el.clientHeight+1)).toBe(true);
  await page.screenshot({path:info.outputPath("column-menu.png"),animations:"disabled"});
  await item(page,"隐藏列").click();
  await at(4);
  await expect(unhide(page)).toHaveCount(2);
  await expect(head(page,2)).toHaveCSS("width","155px");
  for (const c of [1,3,4]) await expect(head(page,c)).toHaveCount(0);
  await grid(page).focus();
  await page.keyboard.press("Control+z");
  await at(5);
  for (const c of [1,3,4]) await expect(head(page,c)).toHaveCSS("width","140px");
  await expect(head(page,2)).toHaveCSS("width","155px");
});

test("编辑途中协作者隐藏该列，保留正在输入的内容，结束后两端一起隐藏",async({page,browser,request})=>{
  const id=await create(request,"协作填报");
  await save(request,id,1,seed);
  expect((await request.put(root(id)+"/collaborators/writer",{data:{role:"editor"}})).status()).toBe(204);
  const editor=await browser.newPage(sheetSession("writer"));
  try {
    await page.goto("/?doc="+id);
    await editor.goto("/?doc="+id);
    await cell(editor,1,1).click();
    await editor.keyboard.type("58");
    const draft=editor.locator(".ss-grid__editor");
    await expect(draft).toHaveValue("58");
    await action(page,1,"隐藏列");
    await expect(editor.locator(".ss__status")).toContainText("revision 3");
    await expect(draft).toHaveValue("58");
    await draft.press("Enter");
    await expect(unhide(editor)).toBeVisible();
    await expect(cell(page,1,3)).toHaveText("90");
    await unhide(page).click();
    await expect(cell(editor,1,1)).toHaveText("58");
  } finally {await editor.close();}
});

test("复制工作表后可独立恢复隐藏列，冻结窗口两侧都支持恢复",async({page,request})=>{
  const at=await book(page,request,[...seed,{type:"setFreezePane",sheetId,rows:1,columns:2},
    layout({column:1,width:147,hidden:true},{column:3,hidden:true})]);
  const tabs=page.locator(".ss__sheet-tab");
  await expect(unhide(page)).toHaveCount(2);
  await tabs.first().click({button:"right"});
  await item(page,"复制工作表").click();
  await at(3);
  await expect(tabs).toHaveCount(2);
  await tabs.last().click();
  await page.getByRole("button",{name:"显示隐藏列 B",exact:true}).click();
  await at(4);
  await expect(head(page,1)).toHaveCSS("width","147px");
  await page.getByRole("button",{name:"显示隐藏列 D",exact:true}).click();
  await at(5);
  await expect(cell(page,1,3)).toHaveText("73");
  await tabs.first().click();
  await expect(unhide(page)).toHaveCount(2);
  await expect(head(page,1)).toHaveCount(0);
});

test("复制折叠组后仍有原工作表尺寸，展开后手动隐藏继续生效",async({page,request})=>{
  const id=await create(request,"分组明细");
  await save(request,id,1,[...seed,{type:"setColumnDimensions",sheetId,columns:40},{type:"setRowDimensions",sheetId,rows:1200},
    layout({column:1,width:121,hidden:true},{column:2,width:168}),
    {type:"groupAxis",sheetId,axis:"column",start:1,end:2},
    {type:"setAxisGroupCollapsed",sheetId,axis:"column",start:1,end:2,collapsed:true}]);
  await page.goto("/?doc="+id);
  const expand=page.getByRole("button",{name:"展开第 B–C 列分组",exact:true});
  await expect(expand).toBeVisible();
  await expect(unhide(page)).toHaveCount(0);
  const tabs=page.locator(".ss__sheet-tab");
  await tabs.first().click({button:"right"});
  await item(page,"复制工作表").click();
  await expect(tabs).toHaveCount(2);
  await tabs.last().click();
  await expect(expand).toBeVisible();
  await expand.click();
  await expect(unhide(page)).toBeVisible();
  await expect(head(page,2)).toHaveCSS("width","168px");
  await expect(head(page,1)).toHaveCount(0);
  await unhide(page).click();
  await expect(head(page,1)).toHaveCSS("width","121px");
  const read=async()=> (await (await request.get(root(id)+"/snapshot")).json()).artifact;
  await expect.poll(async()=> (await read()).revision).toBe(5);
  const meta=(await read()).payload.data.sheets[1].metadata;
  expect(meta.columnCount).toBe(40);
  expect(meta.rowCount).toBe(1200);
  expect(meta.columnGroups).toEqual([{start:1,end:2}]); // Expanded groups omit the default collapsed flag.
  await tabs.first().click();
  await expect(expand).toBeVisible();
});
